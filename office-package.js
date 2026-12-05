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

function lookupVector(reference) {
  if (!/^(?:(?:'(?:[^']|'')+'|[\w.]+)!)?\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/i.test(reference)) return;
  const split = reference.lastIndexOf(':');
  const first = split < 0 ? reference : reference.slice(0, split);
  const last = split < 0 ? first : reference.slice(split + 1);
  const a = lookupReference.exec(first), b = lookupReference.exec(last);
  if (!a || !b) return;
  const col = letters => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const rows = Math.abs(Number(a[2]) - Number(b[2])) + 1;
  const cols = Math.abs(col(a[1]) - col(b[1])) + 1;
  if (rows !== 1 && cols !== 1) return;
  return {length: Math.max(rows, cols), horizontal: cols > 1};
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
  const input = lookupVector(search), output = lookupVector(result);
  const mode = Number(matchMode || 0), direction = Number(searchMode || 1);
  if (!input || !output || input.length !== output.length || input.horizontal !== output.horizontal ||
      ![0,1,-1,2].includes(mode) || ![1,-1,2,-2].includes(direction) || mode===2 && Math.abs(direction)===2) return;
  // Repeating a volatile lookup key can yield different positions in one calculation.
  if (!lookupReference.test(key) && !/^(?:"(?:[^"]|"")*"|[+-]?(?:\d+\.?\d*|\.\d+))$/.test(key)) return;
  const position=lookupPosition(key,search,input.horizontal,mode,direction);
  const value='INDEX('+result+','+(input.horizontal?'1,'+position:position+',1')+')';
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
async function restoreExcelLookups(blob) {
  const {CFB}=await chartLibrary('workbook');
  const archive=CFB.read(new Uint8Array(await blob.arrayBuffer()),{type:'array'});
  let changed=false;
  for(const [i,path] of archive.FullPaths.entries()){
    if(!/\/xl\/worksheets\/[^/]+\.xml$/i.test(path))continue;
    const entry=archive.FileIndex[i],xml=new TextDecoder().decode(entry.content);
    if(!xml.includes('Synchronous XLOOKUP 1'))continue;
    const xmlDoc=new DOMParser().parseFromString(xml,'application/xml');
    let edited=false;
    for(const node of xmlDoc.getElementsByTagNameNS('*','f')){
      const formula='='+node.textContent;
      const lookup=displayedLookup(formula);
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

async function officeContext(blob,type) {
  const {read,names}=await readOfficeArchive(blob);
  async function xml(path){
    const member=await read(path,4*1024*1024);
    if(!member)return;
    const text=await member.text();
    if(/<!DOCTYPE/i.test(text))return;
    const doc=new DOMParser().parseFromString(text,'application/xml');
    if(!doc.getElementsByTagName('parsererror').length)return doc;
  }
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
