// Read selected ZIP members without inflating unrelated images, embedded objects or macros.
async function readOfficeArchive(blob, {buffer, onlyMember} = {}) {
  const bytes=new Uint8Array(buffer ?? await blob.arrayBuffer());
  const view=new DataView(bytes.buffer),entries=new Map(),decode=new TextDecoder();
  for(let end=bytes.length-22;end>=Math.max(0,bytes.length-65557);end--){
    if(view.getUint32(end,true)!==0x06054b50 || end+22+view.getUint16(end+20,true)!==bytes.length)continue;
    let pos=view.getUint32(end+16,true);
    while(pos+46<=end && view.getUint32(pos,true)===0x02014b50){
      const nameSize=view.getUint16(pos+28,true),next=pos+46+nameSize+view.getUint16(pos+30,true)+view.getUint16(pos+32,true);
      if(next>end || entries.size>=12000)throw Error('This package is too large to preview.');
      const name=decode.decode(bytes.subarray(pos+46,pos+46+nameSize));
      if(!onlyMember || name===onlyMember)entries.set(name,pos);
      if(name===onlyMember)break;
      pos=next;
    }
    break;
  }
  let remaining=12*1024*1024;
  async function read(name,limit){
    const pos=entries.get(name);if(pos===undefined)return;
    const local=view.getUint32(pos+42,true),size=view.getUint32(pos+24,true),packed=view.getUint32(pos+20,true);
    if(size>Math.min(limit,remaining) || local+30>bytes.length || view.getUint32(local,true)!==0x04034b50)return;
    const start=local+30+view.getUint16(local+26,true)+view.getUint16(local+28,true);
    if(start+packed>bytes.length)return;
    remaining-=size;
    const member=blob.slice(start,start+packed),method=view.getUint16(pos+10,true);
    if(method===0 && packed===size)return member;
    if(method!==8)return;
    const reader=member.stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
    let length=0;const chunks=[];
    while(true){
      const {done,value}=await reader.read();if(done)break;
      length+=value.length;if(length>size){await reader.cancel();return;}
      chunks.push(value);
    }
    if(length===size)return new Blob(chunks);
  }
  return {names:[...entries.keys()],read};
}
// Calc can omit the XLSX workbook-structure lock on import. Keep the
// original protection attributes when serializing through that engine.
async function readWorkbookStructureLock(blob,buffer) {
  const archive=await readOfficeArchive(blob,{buffer,onlyMember:'xl/workbook.xml'});
  const member=await archive.read('xl/workbook.xml',4*1024*1024);
  if(!member)return;
  const xml=await member.text();
  if(!xml.includes('workbookProtection') || /<!DOCTYPE/i.test(xml))return;
  const book=new DOMParser().parseFromString(xml,'application/xml').documentElement;
  const lock=Array.from(book.children).find(node=>node.localName==='workbookProtection' && node.namespaceURI===book.namespaceURI);
  if(lock && ['1','true'].includes(lock.getAttribute('lockStructure')))return lock;
}

async function restoreWorkbookStructureLock(blob,lock) {
  const {CFB}=await chartLibrary('workbook');
  const archive=CFB.read(new Uint8Array(await blob.arrayBuffer()),{type:'array'});
  const member=CFB.find(archive,'/xl/workbook.xml');
  if(!member)throw Error('The saved workbook is missing its workbook settings.');
  const doc=new DOMParser().parseFromString(new TextDecoder().decode(member.content),'application/xml');
  const book=doc.documentElement,children=Array.from(book.children);
  const original=doc.importNode(lock,true);
  const current=children.find(node=>node.localName==='workbookProtection');
  if(current)current.replaceWith(original);
  else {
    const before=children.find(node=>!['fileVersion','fileSharing','workbookPr','workbookProtection'].includes(node.localName));
    book.insertBefore(original,before || null);
  }
  member.content=new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
  member.size=member.content.length;
  return new Blob([CFB.write(archive,{fileType:'zip',type:'array',compression:true})],{type:blob.type});
}

// Only used on freshly exported Calc workbooks. Resolve the drawing relationship
// because workbooks can have sheets without drawings.
async function restoreDrawingHighlights(blob,highlights) {
  const {CFB}=await chartLibrary('workbook');
  const archive=CFB.read(new Uint8Array(await blob.arrayBuffer()),{type:'array'});
  const drawingNS='http://schemas.openxmlformats.org/drawingml/2006/main';
  const xml=member=>new DOMParser().parseFromString(new TextDecoder().decode(member.content),'application/xml');
  function highlightRun(run,color){
    let props=run.getElementsByTagNameNS(drawingNS,'rPr')[0];
    if(!props){props=run.ownerDocument.createElementNS(drawingNS,'a:rPr');run.prepend(props);}
    const marker=run.ownerDocument.createElementNS(drawingNS,'a:highlight');
    const rgb=run.ownerDocument.createElementNS(drawingNS,'a:srgbClr');
    rgb.setAttribute('val',color);marker.append(rgb);
    const existing=props.getElementsByTagNameNS(drawingNS,'highlight')[0];
    if(existing){existing.replaceWith(marker);return;}
    // DrawingML puts highlighting after fills and effects, before underline and font properties.
    const next=Array.from(props.children).find(el=>/^(uLn|uFill|latin|ea$|cs$|sym$|hlink|rtl$|extLst$)/.test(el.localName));
    props.insertBefore(marker,next || null);
  }
  let changed=false;
  for(const sheet of new Set(highlights.map(item=>item.sheet))){
    const rels=CFB.find(archive,'/xl/worksheets/_rels/sheet'+sheet+'.xml.rels');
    if(!rels)continue;
    const rel=Array.from(xml(rels).documentElement.children).find(node=>node.getAttribute('Type')?.endsWith('/drawing'));
    if(!rel || rel.getAttribute('TargetMode')==='External')continue;
    const member=CFB.find(archive,new URL(rel.getAttribute('Target'),'https://package.invalid/xl/worksheets/').pathname);
    if(!member)continue;
    const doc=xml(member),byText=new Map();
    for(const body of doc.getElementsByTagNameNS('*','txBody')){
      const runs=Array.from(body.getElementsByTagNameNS(drawingNS,'t'));
      const value=runs.map(t=>t.textContent).join('');
      if(!byText.has(value))byText.set(value,[]);
      byText.get(value).push(runs);
    }
    let edited=false;
    for(const {text,occurrence,ranges} of highlights.filter(item=>item.sheet===sheet)){
      const runs=byText.get(text)?.[occurrence];
      if(!runs)continue;
      let offset=0,index=0;
      for(const t of runs){
        const run=t.parentElement,value=t.textContent,end=offset+value.length;
        while(index<ranges.length && ranges[index].end<=offset)index++;
        if(ranges[index]?.start<end){
          let pos=offset;
          // Split only where a native highlight starts or ends inside an exported run.
          while(pos<end){
            const range=ranges[index];
            const inside=range && range.start<=pos;
            const stop=Math.min(end,inside ? range.end : (range?.start ?? end));
            if(pos===offset && stop===end){
              if(inside)highlightRun(run,range.color);
            }else{
              const part=run.cloneNode(true);
              part.getElementsByTagNameNS(drawingNS,'t')[0].textContent=value.slice(pos-offset,stop-offset);
              if(inside)highlightRun(part,range.color);
              run.before(part);
              if(stop===end)run.remove();
            }
            pos=stop;
            if(range && pos===range.end)index++;
          }
          edited=true;
        }
        offset=end;
      }
    }
    if(edited){
      member.content=new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
      member.size=member.content.length;changed=true;
    }
  }
  return changed?new Blob([CFB.write(archive,{fileType:'zip',type:'array',compression:true})],{type:blob.type}):blob;
}

// Calc in the standalone bundle predates XLOOKUP. Use its native range and
// calculation engine, then export the original Excel function and cached value.
const lookupReference = /^(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?([A-Z]{1,3})\$?([1-9]\d*)$/i;
const lookupMarker = '"Synchronous XLOOKUP 1"';

function formulaArguments(text, begin) {
  const args = [];
  let depth = 0, quote = '';
  for (let pos = begin; pos < text.length; pos++) {
    const ch = text[pos];
    if (quote) {
      if (ch === quote && text[pos + 1] === quote) pos++;
      else if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === '(') depth++;
    else if (ch === ')' && depth === 0) {
      args.push(text.slice(begin, pos).trim());
      return {args,end:pos+1};
    } else if (ch === ')') depth--;
    else if (ch === ',' && depth === 0) {
      args.push(text.slice(begin, pos).trim());
      begin = pos + 1;
    }
  }
}

function lookupDimensions(reference) {
  if (!/^(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/i.test(reference)) return;
  const split = reference.lastIndexOf(':');
  const first = split < 0 ? reference : reference.slice(0, split);
  const last = split < 0 ? first : reference.slice(split + 1);
  const a = lookupReference.exec(first), b = lookupReference.exec(last);
  if (!a || !b) return;
  const col = letters => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const rows = Math.abs(Number(a[2]) - Number(b[2])) + 1;
  const cols = Math.abs(col(a[1]) - col(b[1])) + 1;
  return {rows,cols};
}

function lookupVector(reference){
  const dimensions=lookupDimensions(reference);
  if(!dimensions)return;
  const {rows,cols}=dimensions;
  if(rows!==1 && cols!==1)return;
  return {length: Math.max(rows, cols), horizontal: cols > 1};
}

function lookupOutputShape(search,result){
  const vector=lookupVector(search),matrix=lookupDimensions(result);
  if(!vector || !matrix)return;
  if(vector.horizontal && vector.length===matrix.cols)return {rows:matrix.rows,cols:1};
  if(!vector.horizontal && vector.length===matrix.rows)return {rows:1,cols:matrix.cols};
}

function lookupSpillShape(formula){
  const head=/^=\s*(?:_xlfn\.)?XLOOKUP\s*\(/i.exec(formula);
  if(!head)return;
  const call=formulaArguments(formula,head[0].length);
  if(!call || formula.slice(call.end).trim() || call.args.length<3)return;
  const shape=lookupOutputShape(call.args[1],call.args[2]);
  return shape && (shape.rows>1 || shape.cols>1)?shape:undefined;
}

function excelLookupNames(formula) {
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\b(?:_xlfn\.)?XLOOKUP(?=\s*\()/gi,
    token=>token.startsWith('"') || token.startsWith("'")?token:'_xlfn.XLOOKUP');
}

function lookupPosition(key, range, horizontal, mode, direction) {
  const indexed=pos=>'INDEX('+range+','+(horizontal?'1,'+pos:pos+',1')+')';
  const axis=horizontal?'COLUMN':'ROW';
  const offsets=axis+'('+range+')-MIN('+axis+'('+range+'))+1';
  const lastMatch=condition=>'LOOKUP(2,1/('+condition+'),'+offsets+')';
  const escaped=v=>'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('+v+',"~","~~"),"*","~*"),"?","~?")';
  const exact=v=>direction<0?lastMatch(range+'='+v):
    'MATCH(IF(ISTEXT('+v+'),'+escaped(v)+','+v+'),'+range+',0)';
  if(Math.abs(direction)===2){
    const sorted=direction>0?1:-1,base='MATCH('+key+','+range+','+sorted+')';
    if(mode===-sorted)return base;
    if(mode===0)return 'IF('+indexed(base)+'='+key+','+base+',NA())';
    const next='IFNA(IF('+indexed(base)+'='+key+','+base+','+base+'+1),1)';
    return 'IF('+next+'<='+ (horizontal?'COLUMNS':'ROWS')+'('+range+'),'+next+',NA())';
  }
  if(mode===2){
    return direction===1?'MATCH('+key+','+range+',0)':
      lastMatch('ISNUMBER(SEARCH(CHAR(1)&'+key+'&CHAR(1),CHAR(1)&'+range+'&CHAR(1)))');
  }
  if(mode===0)return exact(key);
  const comparison=mode<0?'"<="':'">="';
  const count='COUNTIF('+range+','+comparison+'&'+key+')';
  const numeric=(mode<0?'MAXIFS':'MINIFS')+'('+range+','+range+','+comparison+'&'+key+')';
  // COUNTIF ranks text in an unsorted range. Two equal entries get the same
  // rank. Use the requested search direction when choosing between them.
  const ranks='COUNTIF('+range+','+comparison+'&'+range+')';
  const textPosition=direction>0?'MATCH('+count+',INDEX('+ranks+',0),0)':lastMatch(ranks+'='+count);
  return 'IF('+count+'=0,NA(),IF(ISNUMBER('+key+'),'+exact(numeric)+','+textPosition+'))';
}

function compileLookup(args) {
  if(args.length<3 || args.length>6)return;
  const [key, search, result, missing, matchMode, searchMode] = args;
  const input = lookupVector(search), output = lookupOutputShape(search,result);
  const mode = Number(matchMode || 0), direction = Number(searchMode || 1);
  if (!input || !output ||
      ![0,1,-1,2].includes(mode) || ![1,-1,2,-2].includes(direction) || mode===2 && Math.abs(direction)===2) return;
  // Repeating a volatile lookup key can yield different positions in one calculation.
  if (!lookupReference.test(key) && !/^(?:"(?:[^"]|"")*"|[+-]?(?:\d+\.?\d*|\.\d+))$/.test(key)) return;
  const position=lookupPosition(key,search,input.horizontal,mode,direction);
  const value='INDEX('+result+','+(input.horizontal?(output.rows>1?'0,':'1,')+position:position+(output.cols>1?',0':',1'))+')';
  const fallback=missing?'IF(ISNA('+position+'),'+missing+','+value+')':value;
  return 'IFERROR(_xlfn.XLOOKUP('+args.join(',')+'),IF(N('+lookupMarker+'),0,'+fallback+'))';
}

function formulaSignature(text){
  // Calc adds the Excel namespace to newer functions during export.
  return text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|_xlfn\.(?=(?:MINIFS|MAXIFS|IFNA)\()|[a-z]+/gi,
    token=>token.startsWith('"') || token.startsWith("'")?token:token.endsWith('.')?'':token.toUpperCase());
}

function transformLookups(formula,reading) {
  if (typeof formula!=='string' || !formula.startsWith('=') || !/\bXLOOKUP\s*\(/i.test(formula))return formula;
  if (reading && !formula.includes(lookupMarker) || !reading && formula.includes(lookupMarker))return formula;
  const tokens=/"(?:[^"]|"")*"|'(?:[^']|'')*'|\b(?:(?:_xlfn\.|com\.microsoft\.)?XLOOKUP|IFERROR)\s*\(/gi;
  let result='',cursor=0,token;
  while((token=tokens.exec(formula))){
    const head=token[0];
    if(!head.endsWith('(') || reading!==/^IFERROR/i.test(head))continue;
    const call=formulaArguments(formula,tokens.lastIndex);
    if(!call)continue;
    let replacement;
    if(!reading)replacement=compileLookup(call.args);
    else if(call.args.length===2 && call.args[1].startsWith('IF(N('+lookupMarker+')')){
      const original=call.args[0].replace(/^(?:_xlfn\.)?XLOOKUP\(/i,'XLOOKUP(');
      const args=original.startsWith('XLOOKUP(') && formulaArguments(original,8);
      const compiled=args && compileLookup(args.args);
      if(compiled && formulaSignature(compiled)===formulaSignature(formula.slice(token.index,call.end)))replacement=original;
    }
    if(!replacement)continue;
    result+=formula.slice(cursor,token.index)+replacement;
    cursor=tokens.lastIndex=call.end;
  }
  const transformed=result+formula.slice(cursor);
  return !reading && transformed.length>8192?formula:transformed;
}

function standaloneLookup(formula){return transformLookups(formula,false);}
function displayedLookup(formula){return transformLookups(formula,true);}

// The cached cell result comes from Calc. Restore the standard Excel formula
// without rebuilding cells, charts, number formats or other workbook parts.
async function rewriteExcelLookups(blob, forEditor=false) {
  if(forEditor){
    const archive=await readOfficeArchive(blob);
    let found=false;
    for(const name of archive.names.filter(name=>/^xl\/worksheets\/[^/]+\.xml$/i.test(name))){
      const member=await archive.read(name,16*1024*1024);
      if(member && /<f\b[^>]*\bt="array"[^>]*>[^<]*XLOOKUP\s*\(/i.test(await member.text())){found=true;break;}
    }
    if(!found)return blob;
  }
  const {CFB}=await chartLibrary('workbook');
  const archive=CFB.read(new Uint8Array(await blob.arrayBuffer()),{type:'array'});
  let changed=false;
  for(const [i,path] of archive.FullPaths.entries()){
    if(!/\/xl\/worksheets\/[^/]+\.xml$/i.test(path))continue;
    const entry=archive.FileIndex[i],xml=new TextDecoder().decode(entry.content);
    if(forEditor?!/XLOOKUP/i.test(xml):!xml.includes('Synchronous XLOOKUP 1'))continue;
    const xmlDoc=new DOMParser().parseFromString(xml,'application/xml');
    let edited=false;
    for(const node of xmlDoc.getElementsByTagNameNS('*','f')){
      const formula='='+node.textContent;
      if(forEditor && (node.getAttribute('t')!=='array' || !lookupSpillShape(formula)))continue;
      const lookup=forEditor?standaloneLookup(formula):displayedLookup(formula);
      if(lookup===formula)continue;
      node.textContent=excelLookupNames(lookup.slice(1));
      edited=true;
    }
    if(edited){
      entry.content=new TextEncoder().encode(new XMLSerializer().serializeToString(xmlDoc));
      entry.size=entry.content.length;
      changed=true;
    }
  }
  return changed?new Blob([CFB.write(archive,{fileType:'zip',type:'array',compression:true})],{type:blob.type}):blob;
}

async function officeArchiveXml(archive,path){
  const member=await archive.read(path,4*1024*1024);
  if(!member)return;
  const source=await member.text();
  if(/<!DOCTYPE/i.test(source))return;
  const doc=new DOMParser().parseFromString(source,'application/xml');
  if(!doc.getElementsByTagName('parsererror').length)return doc;
}

async function officeContext(blob,type,archive) {
  archive ??= await readOfficeArchive(blob);
  const {names}=archive;
  const xml=path=>officeArchiveXml(archive,path);
  const nodes=(doc,name)=>doc?Array.from(doc.getElementsByTagNameNS('*',name)):[];
  const text=(doc,name)=>nodes(doc,name).map(n=>n.textContent).join('\n');
  const odf=await xml('content.xml');
  if(odf && type!=='Sheet')return {officeExcerpt:text(odf,'p').slice(0,36000)};
  if(type==='Sheet'){
    const rows=[];
    if(odf){
      const table=nodes(odf,'table')[0];
      for(const row of nodes(table,'table-row').slice(0,150)){
        const values=[];
        for(const cell of row.children){
          if(!['table-cell','covered-table-cell'].includes(cell.localName))continue;
          const repeats=Number(cell.getAttribute('table:number-columns-repeated') || 1);
          for(let i=0;i<repeats && values.length<40;i++)values.push(text(cell,'p').slice(0,1000));
          if(values.length>=40)break;
        }
        rows.push(values);
      }
    }else{
      const book=await xml('xl/workbook.xml'),rels=await xml('xl/_rels/workbook.xml.rels');
      const id=nodes(book,'sheet')[0]?.getAttribute('r:id');
      const target=nodes(rels,'Relationship').find(r=>r.getAttribute('Id')===id)?.getAttribute('Target');
      const path=target?new URL(target,'https://package.invalid/xl/workbook.xml').pathname.slice(1):'xl/worksheets/sheet1.xml';
      const sheet=await xml(path),strings=nodes(await xml('xl/sharedStrings.xml'),'si');
      for(const row of nodes(sheet,'row').slice(0,150)){
        const index=Number(row.getAttribute('r') || rows.length+1);
        if(index<1 || index>150)continue;
        const values=[];
        for(const cell of nodes(row,'c')){
          const letters=/^[A-Z]+/.exec(cell.getAttribute('r') || '')?.[0];
          const col=letters?[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1:values.length;
          if(col>=40)continue;
          const v=nodes(cell,'v')[0]?.textContent || '',kind=cell.getAttribute('t');
          values[col]=(kind==='s'?strings[Number(v)]?.textContent || '':kind==='inlineStr'?nodes(cell,'is')[0]?.textContent || '':v).slice(0,1000);
        }
        rows[index-1]=values;
      }
    }
    const grid=Array.from(rows,row=>Array.from(row || [],v=>v || ''));
    return {officeSheetPreview:grid,officeExcerpt:grid.map(row=>row.join('\t')).join('\n').slice(0,36000)};
  }
  if(type==='Doc')return {officeExcerpt:text(await xml('word/document.xml'),'p').slice(0,36000)};
  const slides=names.filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));
  const paragraphs=[];
  for(const slide of slides.slice(0,100)){paragraphs.push(text(await xml(slide),'p'));if(paragraphs.join('\n').length>=36000)break;}
  return {officeExcerpt:paragraphs.join('\n').slice(0,36000)};
}

// Resolve actual relationships rather than assuming sheet, drawing, pivot and
// chart parts share numbers. A worksheet can contain multiple charts and pivots.
async function workbookPivotCharts(blob, bindings, filename, buffer, onRangeChart) {
  if(bindings && !bindings.length)return blob;
  if(!bindings){
    const index=await readOfficeArchive(blob,{buffer});
    if(!index.names.some(name=>/^xl\/charts\/[^/]+\.xml$/.test(name)) || !index.names.some(name=>/^xl\/pivotTables\/[^/]+\.xml$/.test(name)))return filename ? blob : [];
  }
  const {CFB}=await chartLibrary('workbook');
  const pkg=CFB.read(new Uint8Array(buffer || await blob.arrayBuffer()),{type:'array'});
  const xml=new DOMParser(),decoder=new TextDecoder(),encoder=new TextEncoder();
  const ns='http://schemas.openxmlformats.org/drawingml/2006/chart';
  const relNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const syncNS='urn:synchronous:spreadsheet:pivot-chart:1';
  const docs=new Map();
  function get(path){
    if(!docs.has(path)){
      const member=CFB.find(pkg,'/'+path);
      docs.set(path,member && xml.parseFromString(decoder.decode(member.content),'application/xml'));
    }
    return docs.get(path);
  }
  function related(path){
    const split=path.lastIndexOf('/')+1;
    const rels=get(path.slice(0,split)+'_rels/'+path.slice(split)+'.rels');
    return Array.from(rels?.documentElement.children || []).filter(r=>r.getAttribute('TargetMode')!=='External').map(r=>({
      id:r.getAttribute('Id'),type:r.getAttribute('Type').split('/').pop(),path:decodeURI(new URL(r.getAttribute('Target'),'https://package.invalid/'+path).pathname.slice(1))
    }));
  }
  const list=(node,name)=>Array.from(node?.getElementsByTagNameNS('*',name) || []);
  const first=(node,name)=>list(node,name)[0];
  const workbook='xl/workbook.xml',bookrels=related(workbook),charts=[],pivots=new Map(),result=[];
  for(const sheet of list(get(workbook),'sheet')){
    const name=sheet.getAttribute('name'),part=bookrels.find(r=>r.id===sheet.getAttributeNS(relNS,'id'));
    if(!part)continue;
    let index=0;
    for(const rel of related(part.path)){
      if(rel.type==='pivotTable'){
        const def=get(rel.path)?.documentElement;
        if(def)pivots.set(def.getAttribute('name'),{name,def,path:rel.path});
      }else if(rel.type==='drawing'){
        const drawrels=related(rel.path);
        for(const chart of list(get(rel.path),'chart')){
          const target=drawrels.find(r=>r.id===chart.getAttributeNS(relNS,'id') && r.type==='chart');
          if(target)charts.push({sheet:name,index:index++,path:target.path});
        }
      }
    }
  }
  function abs(col,row){
    let s='';
    for(;col>0;col=Math.floor((col-1)/26))s=String.fromCharCode(65+(col-1)%26)+s;
    return '$'+s+'$'+row;
  }
  function fixReferences(doc,owner,def){
    const loc=first(def,'location'),a=loc?.getAttribute('ref').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    const col=s=>[...s].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0);
    const rowFields=list(first(def,'rowFields'),'field'),colFields=list(first(def,'colFields'),'field');
    // Flat row labels and measures occupy contiguous ranges. Other pivot
    // layouts can skip subtotal rows, so retain the provider's cache literally.
    const flat=a && rowFields.length===1 && rowFields[0].getAttribute('x')!=='-2' && colFields.every(f=>f.getAttribute('x')==='-2');
    const prefix="'"+owner.replaceAll("'","''")+"'!";
    for(const f of list(doc,'f')){
      const match=/^pt@(label|data|categories)(?:\s+(\d+))?$/i.exec(f.textContent);
      if(!match)continue;
      const kind=match[1].toLowerCase(),num=match[2],ref=f.parentElement,cache=Array.from(ref.children).find(c=>c.localName.endsWith('Cache'));
      const count=Number(first(cache,'ptCount')?.getAttribute('val'));
      if(flat && ref.localName!=='multiLvlStrRef' && count>0){
        const firstRow=Number(a[2])+Number(loc.getAttribute('firstDataRow'));
        const c=col(a[1])+(kind==='categories' ? 0 : Number(loc.getAttribute('firstDataCol'))+Number(num || 0));
        const row=kind==='label' ? firstRow-1 : firstRow;
        if(c<=col(a[3]) && row+count-1<=Number(a[4])){
          f.textContent=prefix+abs(c,row)+(count>1?':'+abs(c,row+count-1):'');
          continue;
        }
      }
      if(ref.parentElement.localName==='tx'){
        const value=doc.createElementNS(ns,'c:v');value.textContent=first(cache,'v')?.textContent || '';ref.replaceWith(value);
      }else{
        const literal=doc.createElementNS(ns,ref.localName==='numRef'?'c:numLit':'c:strLit');
        if(cache){
          const level=first(cache,'lvl');
          for(const child of Array.from(cache.children)){
            if(child.localName==='ptCount' || !level)literal.append(child.cloneNode(true));
          }
          if(level)for(const pt of level.children)literal.append(pt.cloneNode(true));
        }
        ref.replaceWith(literal);
      }
    }
  }
  function describePivot(pivot){
    const {def}=pivot,doc=def.ownerDocument;
    const create=name=>doc.createElementNS(def.namespaceURI,name);
    // Calc writes the definitions but omits the axis item lists. Desktop
    // Excel uses these lists to construct a PivotChart on first display.
    for(const axis of ['row','col']){
      const fields=first(def,axis+'Fields');
      if(!fields || fields.children.length!==1 || first(def,axis+'Items'))continue;
      const fieldIndex=Number(fields.firstElementChild.getAttribute('x'));
      const items=create(axis+'Items');
      function append(index,dataIndex,grand=false){
        const item=create('i'),x=create('x');
        if(index)x.setAttribute('v',String(index));
        if(dataIndex)item.setAttribute('i',String(dataIndex));
        if(grand)item.setAttribute('t','grand');
        item.append(x);items.append(item);
      }
      if(fieldIndex===-2){
        const measures=list(first(def,'dataFields'),'dataField');
        measures.forEach((_,index)=>append(index,index));
      }else{
        const field=first(def,'pivotFields')?.children[fieldIndex];
        const members=list(field,'item');
        if(!members.length || members.some(m=>m.hasAttribute('t') && m.getAttribute('t')!=='default'))continue;
        members.forEach((m,index)=>{if(!['1','true'].includes(m.getAttribute('h')) && !m.hasAttribute('t'))append(index,0);});
        if(!['false','0'].includes(def.getAttribute(axis+'GrandTotals')))append(0,0,true);
      }
      items.setAttribute('count',String(items.children.length));
      fields.after(items);
    }
    write(pivot.path,doc);
  }
  function write(path,doc){
    const member=CFB.find(pkg,'/'+path);
    member.content=encoder.encode(new XMLSerializer().serializeToString(doc));
    member.size=member.content.length;
  }
  for(const {sheet,index,path} of charts){
    const doc=get(path),space=doc?.documentElement;
    if(!space)continue;
    const source=Array.from(space.children).find(el=>el.localName==='pivotSource');
    const stored=space.getElementsByTagNameNS(syncNS,'pivot')[0];
    if(!bindings){
      if(!source && stored){
        const pivot=stored.getAttribute('name'),owner=stored.getAttribute('sheet');
        if(pivots.get(pivot)?.name===owner){
          if(filename)onRangeChart?.();
          else result.push({sheet,index,pivot,owner});
        }
        continue;
      }
      const name=first(source,'name'),text=name?.textContent || '';
      const split=text.lastIndexOf('!'),pivot=text.slice(split+1),owner=pivots.get(pivot)?.name;
      if(!owner || text.slice(text.lastIndexOf(']')+1,split)!==owner)continue;
      if(filename){
        const qualified='[0]'+owner+'!'+pivot;
        if(text===qualified)continue;
        name.textContent=qualified;
        write(path,doc);
      }
      result.push({sheet,index,pivot,owner});
      continue;
    }
    const binding=bindings.find(b=>b.sheet===sheet && b.index===index);
    if(!binding)continue;
    const pivot=pivots.get(binding.pivot);
    if(!pivot || pivot.name!==binding.owner)throw Error('Could not locate the PivotTable for the exported chart.');
    const main=first(space,'chart');
    const background=Array.from(space.children).find(el=>el.localName==='spPr');
    const dark=first(first(background,'solidFill'),'srgbClr')?.getAttribute('val')==='000000';
    const drawingNS='http://schemas.openxmlformats.org/drawingml/2006/main';
    function solidColor(value){
      const fill=doc.createElementNS(drawingNS,'a:solidFill'),rgb=doc.createElementNS(drawingNS,'a:srgbClr');
      rgb.setAttribute('val',value);fill.append(rgb);return fill;
    }
    if(dark){
      for(const title of list(main,'title')){
        for(const run of [...list(title,'rPr'),...list(title,'defRPr')]){
          const fill=Array.from(run.children).find(el=>el.localName.endsWith('Fill'));
          if(!fill){
            // Excel inherits black for runs where Calc omits the automatic color.
            run.insertBefore(solidColor('EEEEEE'),Array.from(run.children).find(el=>el.localName!=='ln') || null);
          }else if(first(fill,'srgbClr')?.getAttribute('val')==='000000'){
            first(fill,'srgbClr').setAttribute('val','EEEEEE');
          }
        }
      }
    }
    // Excel only supports these three plot types as ordinary charts. Keep
    // their source ranges usable in Excel and their pivot identity on return.
    if(['scatterChart','stockChart','bubbleChart'].some(type=>first(doc,type))){
      for(const stock of list(main,'stockChart')){
        const series=list(stock,'ser');
        if(series.length!==3)continue;
        // Up/down bodies require an opening price. For HLC plot the range
        // and close only, including when Excel supplies default series styles.
        first(stock,'upDownBars')?.remove();
        const line=first(first(stock,'hiLowLines'),'ln');
        if(dark && line?.getAttribute('w')==='0'){
          line.setAttribute('w','12700');
          line.replaceChildren(solidColor('A6A6A6'));
        }
        for(const [index,ser] of series.entries()){
          if(first(ser,'marker'))continue;
          const marker=doc.createElementNS(ns,'c:marker'),symbol=doc.createElementNS(ns,'c:symbol');
          symbol.setAttribute('val',index===2?'dash':'none');marker.append(symbol);
          if(index===2){
            const size=doc.createElementNS(ns,'c:size'),style=doc.createElementNS(ns,'c:spPr');
            size.setAttribute('val','7');style.append(solidColor(dark?'EEEEEE':'333333'));marker.append(size,style);
          }
          ser.insertBefore(marker,Array.from(ser.children).find(el=>!['idx','order','tx','spPr'].includes(el.localName)) || null);
        }
      }
      source?.remove();
      if(!stored){
        const extensions=Array.from(space.children).find(el=>el.localName==='extLst') || space.appendChild(doc.createElementNS(ns,'c:extLst'));
        const ext=doc.createElementNS(ns,'c:ext');
        ext.setAttribute('uri','{51724B50-9F13-4F61-9E72-3105B3C234C1}');
        const marker=doc.createElementNS(syncNS,'sync:pivot');
        ext.append(marker);extensions.append(ext);
        marker.setAttribute('name',binding.pivot);marker.setAttribute('sheet',pivot.name);
      }else{stored.setAttribute('name',binding.pivot);stored.setAttribute('sheet',pivot.name);}
      fixReferences(doc,pivot.name,pivot.def);
      // Calc labels numeric pivot categories as strings. Excel's XY plots
      // require numeric X values to preserve the horizontal spacing.
      for(const x of list(main,'xVal')){
        const ref=first(x,'strRef'),cache=first(ref,'strCache'),points=list(cache,'pt');
        if(!points.length || !points.every(p=>/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(first(p,'v')?.textContent?.trim())))continue;
        const numbers=doc.createElementNS(ns,'c:numRef'),values=doc.createElementNS(ns,'c:numCache');
        const format=doc.createElementNS(ns,'c:formatCode');
        format.textContent='General';values.append(format,...Array.from(cache.children));
        numbers.append(first(ref,'f'),values);ref.replaceWith(numbers);
      }
      write(path,doc);result.push(binding);
      onRangeChart?.();
      continue;
    }
    stored?.parentElement.remove();
    describePivot(pivot);
    if(!first(main,'pivotFmts')){
      const fmts=doc.createElementNS(ns,'c:pivotFmts');
      for(const series of list(main,'ser')){
        const fmt=doc.createElementNS(ns,'c:pivotFmt');
        const index=first(series,'idx');
        if(!index)continue;
        fmt.append(index.cloneNode());
        for(const key of ['spPr','marker']){
          const value=Array.from(series.children).find(el=>el.localName===key);
          if(value)fmt.append(value.cloneNode(true));
        }
        fmts.append(fmt);
      }
      main.insertBefore(fmts,Array.from(main.children).find(el=>!['title','autoTitleDeleted'].includes(el.localName)) || null);
    }
    const node=source || doc.createElementNS(ns,'c:pivotSource');
    const name=first(node,'name') || doc.createElementNS(ns,'c:name');
    const id=first(node,'fmtId') || doc.createElementNS(ns,'c:fmtId');
    name.textContent='[0]'+pivot.name+'!'+binding.pivot;
    if(!id.hasAttribute('val'))id.setAttribute('val','0');
    if(!name.parentNode)node.prepend(name);
    if(!id.parentNode)name.after(id);
    if(!source)space.insertBefore(node,Array.from(space.children).find(el=>['protection','chart'].includes(el.localName)));
    fixReferences(doc,pivot.name,pivot.def);
    write(path,doc);
    result.push(binding);
  }
  if(!bindings && !filename)return result;
  if(!bindings && !result.length)return blob;
  if(bindings && result.length!==bindings.length)throw Error('The exported workbook is missing a linked PivotChart.');
  return new Blob([CFB.write(pkg,{type:'array',fileType:'zip',compression:true})],{type:blob.type});
}
