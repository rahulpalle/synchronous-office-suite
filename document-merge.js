// Personalize text in the document body, tables, headers and footers while retaining
// the original DOCX parts (including relationships and embedded objects).
function mergeDatePicture(value,picture){
  const parts=/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?$/.exec(value.trim());
  if(!parts)throw Error('Date picture fields require a YYYY-MM-DD value with an optional time.');
  const [year,month,day,hour=0,minute=0,second=0]=parts.slice(1).map(v=>v===undefined?undefined:Number(v));
  const date=new Date(0);date.setUTCFullYear(year,month-1,day);date.setUTCHours(hour,minute,second,0);
  if(date.getUTCMonth()!==month-1||date.getUTCDate()!==day||hour>23||minute>59||second>59)throw Error('Invalid date: '+value);
  const pad=n=>String(n).padStart(2,'0');
  const word=(unit,length)=>date.toLocaleString('en-US',{[unit]:length,timeZone:'UTC'});
  const tokens={yyyy:String(year).padStart(4,'0'),yy:pad(year%100),MMMM:word('month','long'),MMM:word('month','short'),MM:pad(month),M:month,
    dddd:word('weekday','long'),ddd:word('weekday','short'),dd:pad(day),d:day,HH:pad(hour),H:hour,hh:pad(hour%12||12),h:hour%12||12,
    mm:pad(minute),m:minute,ss:pad(second),s:second,'AM/PM':hour<12?'AM':'PM','am/pm':hour<12?'am':'pm'};
  return picture.replace(/'[^']*'|AM\/PM|am\/pm|yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|[A-Za-z]/g,t=>{
    if(t.startsWith("'"))return t.slice(1,-1);if(Object.hasOwn(tokens,t))return tokens[t];throw Error('Unsupported date picture token: '+t);
  });
}
async function documentMailMerge(file) {
  try {
    const source = file.officeBlob ? await savedOfficeBlob(file) : wordPackage(file);
    const archive = await readOfficeArchive(source);
    const parts = Object.create(null), templates = new Map(), fields = new Map();
    const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const encoder = new TextEncoder(), serializer = new XMLSerializer();
    const expressions=new Map(),marker='merge-'+crypto.randomUUID()+'-';
    let numericPictures=false,numberFormats;
    function compile(instruction) {
      if(!/^\s*(MERGEFIELD|IF)\b/i.test(instruction))return null;
      const tokens=instruction.trim().match(/"(?:[^"]|"")*"|[^\s"]+/g)?.map(s=>s.startsWith('"')?s.slice(1,-1).replace(/""/g,'"'):s) || [];
      const kind=tokens.shift().toUpperCase(),id=marker+expressions.size;
      function expand(s,record){return s.replace(/\uE000([^\uE001]+)\uE001/g,(_,key)=>expressions.get(key)(record));}
      let evaluate;
      if(kind==='MERGEFIELD'){
        const name=tokens.shift();if(!name)throw Error('A MERGEFIELD needs a column name.');
        const key=name.toLowerCase();fields.set(key,name);
        let prefix='',suffix='',format='',numberPicture,datePicture;
        while(tokens.length){const sw=tokens.shift().toLowerCase(),arg=tokens.shift();
          if(arg===undefined)throw Error('Missing Word field switch value.');
          if(sw==='\\b')prefix=arg;
          else if(sw==='\\f')suffix=arg;
          else if(sw==='\\#'){numberPicture=arg;numericPictures=true;}
          else if(sw==='\\@')datePicture=arg;
          else if(sw==='\\*' && /^(upper|lower|caps|firstcap)$/i.test(arg))format=arg.toLowerCase();
          else if(sw!=='\\*' || !/^(mergeformat|charformat)$/i.test(arg))throw Error('Unsupported Word field switch: '+sw+' '+arg);
        }
        evaluate=record=>{let value=record[key] ?? '';if(!value)return '';
          if(numberPicture){const number=Number(value.trim());if(!value.trim() || !Number.isFinite(number))throw Error('Expected a number in '+name+': '+value);
            value=numberFormats.format(numberPicture.replace(/'([^']*)'/g,'"$1"'),number);}
          if(datePicture)value=mergeDatePicture(value,datePicture);
          if(format==='upper')value=value.toLocaleUpperCase();
          else if(format==='lower')value=value.toLocaleLowerCase();
          else if(format==='firstcap')value=value.charAt(0).toLocaleUpperCase()+value.slice(1);
          else if(format==='caps')value=value.replace(/(^|\s)(\S)/gu,(_,gap,c)=>gap+c.toLocaleUpperCase());
          return prefix+value+suffix;};
      }else{
        while(tokens.length>5 && tokens.at(-2)==='\\*' && /^(mergeformat|charformat)$/i.test(tokens.at(-1)))tokens.splice(-2);
        if(tokens.length!==5 || !['=','<>','<','>','<=','>='].includes(tokens[1]))throw Error('Use IF with two values, a comparison, and two quoted results.');
        const [left,op,right,yes,no]=tokens;
        evaluate=record=>{const a=expand(left,record),b=expand(right,record);
          const numeric=s=>/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s.trim());
          const cmp=numeric(a)&&numeric(b)?Number(a)-Number(b):a.localeCompare(b,undefined,{sensitivity:'accent'});
          const pass={'=':cmp===0,'<>':cmp!==0,'<':cmp<0,'>':cmp>0,'<=':cmp<=0,'>=':cmp>=0}[op];
          return expand(pass?yes:no,record);};
      }
      expressions.set(id,evaluate);return id;
    }
    function prepareWordFields(doc) {
      for (const field of Array.from(doc.getElementsByTagNameNS(ns,'fldSimple'))) {
        const key = compile(field.getAttributeNS(ns,'instr') || '');
        const value = key && '{{'+key+'}}';
        if (!value) continue;
        const run = doc.createElementNS(ns,'w:r');
        const style = field.getElementsByTagNameNS(ns,'rPr')[0];
        if (style) run.append(style.cloneNode(true));
        const text = doc.createElementNS(ns,'w:t');
        text.textContent = value; run.append(text); field.replaceWith(run);
      }
      for (const paragraph of doc.getElementsByTagNameNS(ns,'p')) {
        const stack = [];
        for (const node of Array.from(paragraph.getElementsByTagNameNS(ns,'*'))) {
          if (node.closest('p') !== paragraph) continue;
          const active = stack.at(-1);
          if (node.localName === 'fldChar') {
            const type = node.getAttributeNS(ns,'fldCharType');
            if (type === 'begin') {
              stack.push({begin:node, instruction:'', separated:false});
            } else if (active && type === 'separate') active.separated = true;
            else if (active && type === 'end') {
              stack.pop();
              const key=compile(active.instruction),parent=stack.at(-1);
              if(parent){if(!parent.separated)parent.instruction+=key?'\uE000'+key+'\uE001':' ';continue;}
              const value=key && '{{'+key+'}}';
              if (!value) continue;
              const range = doc.createRange();
              // Keep the cached result run so its character formatting survives.
              const result = active.result || doc.createElementNS(ns,'w:t');
              if (active.result) {
                const run = result.parentElement;
                const style = Array.from(run.children).find(child => child.localName === 'rPr')?.cloneNode(true);
                range.setStartAfter(result); range.setEndAfter(node); range.deleteContents();
                range.setStartBefore(active.begin); range.setEndBefore(result); range.deleteContents();
                if (style && !Array.from(run.children).some(child => child.localName === 'rPr')) run.prepend(style);
              } else {
                active.begin.before(result);
                range.setStartBefore(active.begin); range.setEndAfter(node); range.deleteContents();
              }
              result.textContent = value;
            }
          } else if (active && !active.separated && node.localName === 'instrText') active.instruction += node.textContent;
          else if (active?.separated && node.localName === 't') active.result ??= node;
        }
        if (stack.some(field => /^\s*MERGEFIELD\b/i.test(field.instruction))) throw Error('A Word merge field is incomplete or spans multiple paragraphs.');
      }
    }
    function mergeParagraphs(doc, record) {
      for (const paragraph of doc.getElementsByTagNameNS(ns,'p')) {
        let runs = [], text = '';
        function flush() {
          const matches = [...text.matchAll(/\{\{([^{}\r\n]+)\}\}/g)];
          let runIndex = runs.length - 1;
          for (const match of matches.reverse()) {
            const label = match[1].trim(), key = label.toLowerCase();
            if (!label) continue;
            if (!record) { if(!expressions.has(key))fields.set(key,label); continue; }
            const start = match.index, end = start + match[0].length;
            while (runs[runIndex].start >= end) runIndex--;
            const last = runIndex;
            while (runs[runIndex].start > start) runIndex--;
            for (let i=runIndex; i<=last; i++) {
              const {node,start:offset} = runs[i], value = node.textContent;
              const prefix = i===runIndex ? value.slice(0,start-offset) : '';
              const suffix = i===last ? value.slice(end-offset) : '';
              node.textContent = prefix + (i===runIndex ? (expressions.has(key)?expressions.get(key)(record):record[key]) : '') + suffix;
              node.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
            }
          }
          text = ''; runs = [];
        }
        function visit(parent) {
          for (const child of parent.children) {
            if (child.namespaceURI !== ns) { flush(); continue; }
            if (child.localName === 't' && child.textContent) {
              runs.push({node:child,start:text.length}); text += child.textContent;
            } else if (['r','hyperlink','ins','sdt','sdtContent','smartTag'].includes(child.localName)) visit(child);
            else if (!['rPr','pPr','proofErr','bookmarkStart','bookmarkEnd','t'].includes(child.localName)) flush();
          }
        }
        visit(paragraph); flush();
      }
      if (record) {
        // Word uses elements for line breaks and tabs inside a text run.
        for (const text of Array.from(doc.getElementsByTagNameNS(ns,'t'))) {
          if (!/[\r\n\t]/.test(text.textContent)) continue;
          const chunks=text.textContent.split(/(\r\n|[\r\n\t])/);
          for (const chunk of chunks) {
            if (!chunk) continue;
            const control = /^[\r\n\t]/.test(chunk);
            const node = control ? doc.createElementNS(ns,chunk==='\t'?'w:tab':'w:br') : text.cloneNode(false);
            if (!control) node.textContent=chunk;
            text.before(node);
          }
          text.remove();
        }
      }
    }
    for (const name of archive.names) {
      const member=await archive.read(name,12*1024*1024);
      if (!member) throw Error('This document is too large to merge in the browser.');
      parts[name]=new Uint8Array(await member.arrayBuffer());
      if (!/^word\/(?:document|header\d+|footer\d+)\.xml$/.test(name)) continue;
      const doc=new DOMParser().parseFromString(await member.text(),'application/xml');
      if (doc.querySelector('parsererror')) throw Error('The document contains unreadable XML.');
      prepareWordFields(doc);
      mergeParagraphs(doc);
      templates.set(name,doc);
    }
    if (!templates.has('word/document.xml')) throw Error('Choose a Word document saved as DOCX.');
    if (!fields.size) throw Error('Add a placeholder such as {{Name}} to the document, save it, and open Mail merge again.');
    const headings=[...fields.values()];
    const filename=(file.name || 'Document').replace(/\.docx$/i,'').replace(/[^\p{L}\p{N} ._-]/gu,'_').slice(0,100) || 'Document';
    importCsvDialog('Mail merge','Match the CSV headings to these fields: '+headings.join(', ')+'. Each row produces one DOCX in a ZIP file.',
      [headings,headings.map(name=>'Example '+name)],records=>{
        for (const [key,label] of fields) if (!Object.hasOwn(records[0],key)) throw Error('Missing CSV column: '+label);
        return async ()=>{
          if(numericPictures)numberFormats=(await chartLibrary('workbook')).SSF;
          const output=Object.create(null);
          let bytes=0;
          const form=$('file-action-body').querySelector('form');
          for (const [index,record] of records.entries()) {
            if (!form.isConnected || !$('file-action-dialog').open) return;
            if (Object.values(record).some(v=>/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(v)))
              throw Error('Row '+(index+2)+' contains characters Word cannot store.');
            for (const [path,template] of templates) {
              const doc=template.cloneNode(true);
              mergeParagraphs(doc,record);
              parts[path]=encoder.encode(serializer.serializeToString(doc));
            }
            const docx=writeStoredZip(parts);
            bytes+=docx.size;
            if (bytes>64*1024*1024) throw Error('The merged files exceed 64 MB. Split the CSV into smaller batches.');
            output[filename+' '+(index+1)+'.docx']=new Uint8Array(await docx.arrayBuffer());
            if ((index+1)%10===0) await new Promise(resolve=>setTimeout(resolve,0));
          }
          if (form.isConnected && $('file-action-dialog').open)
            downloadFile(filename+' mail merge.zip','application/zip',writeStoredZip(output));
        };
      },{action:'Download merged documents',preserveWhitespace:true});
  } catch (error) { workspaceAlert(error.message); }
}
