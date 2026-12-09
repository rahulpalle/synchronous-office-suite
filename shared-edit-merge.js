// Merge saved working copies against their common ancestor. Ambiguous edits stay in the local copy.
function sharedEqual(a,b){
  if(a===b)return true;
  if(!a || !b || typeof a!=='object' || typeof b!=='object' || Array.isArray(a)!==Array.isArray(b))return false;
  const keys=Object.keys(a).filter(k=>a[k]!==undefined);
  return keys.length===Object.keys(b).filter(k=>b[k]!==undefined).length && keys.every(k=>Object.hasOwn(b,k) && sharedEqual(a[k],b[k]));
}
function sharedConflict(where) {
  throw Object.assign(Error('Both editors changed '+where+'. Your local copy is saved. Resolve the conflict before publishing.'),{mergeConflict:true});
}
function sharedSequence(base,local,remote,equal,where){
  function change(values){
    let start=0,end=base.length,last=values.length;
    while(start<end && start<last && equal(base[start],values[start]))start++;
    while(end>start && last>start && equal(base[end-1],values[last-1])){end--;last--;}
    return {start,end,items:values.slice(start,last)};
  }
  const a=change(local),b=change(remote);
  if(a.start===b.start && a.end===b.end && a.items.length===b.items.length && a.items.every((v,i)=>equal(v,b.items[i])))return local;
  if(a.start===base.length && !a.items.length)return remote;
  if(b.start===base.length && !b.items.length)return local;
  const [first,last]=a.start<b.start || (a.start===b.start && a.end<b.end)?[a,b]:[b,a];
  if(first.end>last.start || first.start===last.start && first.end===first.start && last.end===last.start)sharedConflict(where);
  return [...base.slice(0,first.start),...first.items,...base.slice(first.end,last.start),...last.items,...base.slice(last.end)];
}
function sharedScalar(base,local,remote,where){
  if(local===base || local===remote)return remote;
  if(remote===base)return local;
  sharedConflict(where);
}
async function mergeOfficeCopies(base,local,remote){
  if(!['docx','xlsx'].includes(base.ext) || local.ext!==base.ext || remote.ext!==base.ext)sharedConflict('the Office file');
  const books=await Promise.all([base,local,remote].map(f=>readOfficeArchive(sharedOfficeBytes(f))));
  const names=new Set(books.flatMap(b=>b.names)),parts=Object.create(null),text=new TextDecoder(),bytes=new TextEncoder();
  const eq=(a,b)=>a===b || !!a && !!b && a.length===b.length && a.every((v,i)=>v===b[i]);
  const xmlDoc=data=>{
    const doc=new DOMParser().parseFromString(text.decode(data),'application/xml');
    if(doc.querySelector('parsererror'))sharedConflict('a document part');
    return doc;
  };
  const serialize=n=>new XMLSerializer().serializeToString(n);
  const stringParts=await Promise.all(books.map(async book=>{
    if(!book.names.includes('xl/sharedStrings.xml'))return null;
    const blob=await book.read('xl/sharedStrings.xml',6*1024*1024);
    if(!blob)sharedConflict('the string table');
    return new Uint8Array(await blob.arrayBuffer());
  }));
  const stringTables=stringParts.map(data=>data?[...xmlDoc(data).getElementsByTagNameNS('*','si')]:[]);
  const nodeEq=(a,b)=>a===b || !!a && a.isEqualNode(b);
  function mergeNode(b,l,r,where){
    if(nodeEq(b,l) || nodeEq(l,r))return r;
    if(nodeEq(b,r))return l;
    if(!b && l?.localName==='row' && r?.localName==='row' && base.ext==='xlsx'){
      b=l.ownerDocument.createElementNS(l.namespaceURI,'row');
      b.setAttribute('r',l.getAttribute('r'));
    }
    if(!b || !l || !r || b.nodeType!==1 || b.nodeName!==l.nodeName || b.nodeName!==r.nodeName)sharedConflict(where);
    const shell=n=>n.cloneNode(false);
    const blank=[b,l,r].map(shell);
    const result=nodeEq(blank[0],blank[1]) || nodeEq(blank[1],blank[2])?blank[2]:nodeEq(blank[0],blank[2])?blank[1]:sharedConflict(where);
    const children=[b,l,r].map(n=>[...n.childNodes]);
    let merged;
    if(base.ext==='xlsx' && ['sheetData','row'].includes(b.localName)){
      const maps=children.map(nodes=>new Map(nodes.filter(n=>n.nodeType===1).map(n=>[n.getAttribute('r'),n])));
      const positions=[...new Set(maps.flatMap(m=>[...m.keys()]))];
      const ordinal=k=>b.localName==='sheetData'?Number(k):[...k.replace(/[0-9]/g,'')].reduce((total,c)=>26*total+c.charCodeAt(0)-64,0);
      merged=positions.sort((x,y)=>ordinal(x)-ordinal(y)).map(k=>mergeNode(...maps.map(m=>m.get(k)),where+' '+k)).filter(Boolean);
    }else if(children.every(c=>c.length===children[0].length)){
      merged=children[0].map((_,i)=>mergeNode(...children.map(c=>c[i]),where));
    }else merged=sharedSequence(...children,nodeEq,where);
    result.append(...merged.map(n=>n.cloneNode(true)));
    return result;
  }
  for(const name of names){
    const data=await Promise.all(books.map(async book=>{
      if(name==='xl/sharedStrings.xml' || !book.names.includes(name))return;
      const part=await book.read(name,10*1024*1024);
      if(!part)sharedConflict('an unsupported package member');
      return new Uint8Array(await part.arrayBuffer());
    }));
    if(name==='xl/sharedStrings.xml'){
      // All sheet cells are made independent of each editor's private string index.
      if(stringParts[2])parts[name]=stringParts[2];
      continue;
    }
    let chosen;
    if((name==='xl/styles.xml' || name==='xl/workbook.xml' || name.endsWith('.rels') || name==='[Content_Types].xml') &&
      !(eq(data[0],data[1]) && eq(data[0],data[2])))sharedConflict('package structure or styles');
    const worksheet=/^xl\/worksheets\/sheet\d+\.xml$/.test(name);
    if(worksheet && !data.every(Boolean))sharedConflict('the workbook sheet list');
    if(worksheet){
      const docs=data.map(xmlDoc);
      docs.forEach((doc,i)=>{
        // The used range is optional and each editor may have extended it independently.
        doc.documentElement.getElementsByTagNameNS('*','dimension')[0]?.remove();
        for(const cell of doc.getElementsByTagNameNS('*','c')){
          if(cell.getAttribute('t')!=='s')continue;
          const value=cell.getElementsByTagNameNS('*','v')[0],si=value && stringTables[i][Number(value.textContent)];
          if(!si)sharedConflict('a shared string');
          const inline=doc.createElementNS(cell.namespaceURI,'is');
          inline.append(...[...si.childNodes].map(n=>doc.importNode(n,true)));
          cell.setAttribute('t','inlineStr');value.replaceWith(inline);
        }
      });
      const node=mergeNode(...docs.map(d=>d.documentElement),name);
      chosen=bytes.encode(serialize(node));
    }else if(eq(data[0],data[1]) || eq(data[1],data[2]))chosen=data[2];
    else if(eq(data[0],data[2]))chosen=data[1];
    else if(name==='docProps/core.xml' || name==='docProps/app.xml')chosen=data[2];
    else if(name==='word/document.xml' && data.every(Boolean)){
      chosen=bytes.encode(serialize(mergeNode(...data.map(d=>xmlDoc(d).documentElement),'the same paragraph')));
    }else sharedConflict(name);
    if(name==='xl/workbook.xml' && chosen){
      const doc=xmlDoc(chosen),root=doc.documentElement;
      const calc=root.getElementsByTagNameNS(root.namespaceURI,'calcPr')[0] || doc.createElementNS(root.namespaceURI,'calcPr');
      calc.setAttribute('fullCalcOnLoad','1');calc.setAttribute('forceFullCalc','1');
      if(!calc.parentNode){
        const later=['oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst'];
        root.insertBefore(calc,[...root.children].find(node=>later.includes(node.localName)) || null);
      }
      chosen=bytes.encode(serialize(root));
    }
    if(chosen)parts[name]=chosen;
  }
  const lib=await chartLibrary('workbook'),zip=lib.CFB.utils.cfb_new();
  for(const [name,bytes] of Object.entries(parts))lib.CFB.utils.cfb_add(zip,name,bytes);
  const blob=new Blob([lib.CFB.write(zip,{type:'array',fileType:'zip',compression:true})]);
  if(blob.size>2*1024*1024)throw Error('The merged Office file exceeds the 2 MiB sharing limit. Your local copy is saved.');
  return fileBase64(blob);
}
async function mergeSharedCopies(base,local,remote){
  const equal=sharedEqual;
  if(equal(base,remote) || equal(local,remote))return local;
  if(equal(base,local))return remote;
  if(base.type!==local.type || base.type!==remote.type)sharedConflict('the file type');
  const result={...remote,name:sharedScalar(base.name,local.name,remote.name,'the file name')};
  if(local.bytes){
    result.bytes=local.bytes===base.bytes?remote.bytes:remote.bytes===base.bytes || local.bytes===remote.bytes?local.bytes:await mergeOfficeCopies(base,local,remote);
  }else{
    function merge(b,l,r,path){
      if(equal(b,l) || equal(l,r))return r;
      if(equal(b,r))return l;
      if([b,l,r].every(v=>typeof v==='string'))return sharedSequence([...b],[...l],[...r],(x,y)=>x===y,path).join('');
      if([b,l,r].every(Array.isArray))return sharedSequence(b,l,r,equal,path);
      if([b,l,r].every(v=>v && typeof v==='object' && !Array.isArray(v))){
        const entries=[...new Set([...Object.keys(b),...Object.keys(l),...Object.keys(r)])];
        return Object.fromEntries(entries.map(k=>[k,merge(b[k],l[k],r[k],path+' / '+k)]).filter(([,v])=>v!==undefined));
      }
      sharedConflict(path);
    }
    result.content=merge(base.content,local.content,remote.content,'the same content');
    if(local.type==='Note')result.note=merge(base.note,local.note,remote.note,'note details');
  }
  return result;
}
