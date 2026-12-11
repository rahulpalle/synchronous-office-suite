function canPreloadWorkspace() {
  const network=navigator.connection;
  return !document.hidden && location.protocol!=='file:' && !network?.saveData &&
    !['slow-2g','2g'].includes(network?.effectiveType);
}

let preloadScheduled=false;
function scheduleWorkspacePreload() {
  if (preloadScheduled || activeEditor || !canPreloadWorkspace()) return;
  preloadScheduled=true;
  requestAnimationFrame(()=>{
    const run=()=>{
      preloadScheduled=false;
      if (activeEditor || !canPreloadWorkspace()) return;
      prepareOfficeEngine();
      // Warm shared tools once, without opening a file, contacting a provider, or changing focus.
      chartLibrary('plot','low').catch(()=>{});
      chartLibrary('workbook','low').catch(()=>{});
      prepareRecentOfficeFile();
    };
    if (window.requestIdleCallback) window.requestIdleCallback(run,{timeout:1200});
    else setTimeout(run,50);
  });
}

function warmOfficeOnIntent(control,file) {
  if (!officeDefaults[file?.type]) return;
  let timer;
  const prepare=()=>{
    clearTimeout(timer);
    if (activeEditor || !canPreloadWorkspace()) return;
    prepareOfficeEngine(file);
    prepareLocalOfficeSession(file,prepareFileOpening(file));
  };
  control.addEventListener('pointerenter',()=>{timer=setTimeout(prepare,120);});
  control.addEventListener('pointerleave',()=>clearTimeout(timer));
  control.addEventListener('focusin',prepare);
}

const recentOfficeKey='synchronous.lastLocalOfficeFile';
function rememberLocalOfficeFile(file) {
  if (window.betaAccount || !officeDefaults[file.type] || file.sharedDocument || file.responseSourceForm ||
      sharedEditingSessions.has(file.id) || existingSharedId(file)) return;
  try {sessionStorage.setItem(recentOfficeKey,file.id);} catch {}
}

async function prepareRecentOfficeFile() {
  if (window.betaAccount || !canRunOffice) return;
  try {
    const id=sessionStorage.getItem(recentOfficeKey);
    const file=id && files.find(item=>item.id===id);
    if (!file?.officeBlob || file.trash || file.sharedDocument || file.responseSourceForm || existingSharedId(file)) return;
    if (pendingOpeningFile) {
      if (pendingOpeningFile.id===id && pendingOpeningFile.key===file.officeBlob) prepareLocalOfficeSession(file,pendingOpeningFile);
      return;
    }
    // Large imports remain on demand. A file the user points to takes precedence over recent history.
    const size=await officeStore('readonly',store=>store.get('size:'+file.officeBlob));
    if (!pendingOpeningFile && size && size.bytes<=2*1024*1024) {
      prepareLocalOfficeSession(file,prepareFileOpening(file));
    }
  } catch { /* First-time and storage-restricted sessions can open files normally. */ }
}

async function prepareOpeningSurface(file,blob) {
  const host=element('div');
  const writePackage=await openingPackageContent(file,blob,host);
  if (writePackage) return {host,writePackage};
}

// One local immutable revision can be handed off, including an in-flight package read.
// Detached controls only become interactive after the normal open and permission checks.
let pendingOpeningFile;
function prepareFileOpening(file) {
  if (!file.officeBlob || !canRunOffice || window.betaAccount || file.sharedDocument || file.trash || file.responseSourceForm ||
      activeEditor || existingSharedId(file) || sharedEditingSessions.has(file.id) || !canPreloadWorkspace()) return;
  if (pendingOpeningFile?.key===file.officeBlob && pendingOpeningFile.id===file.id) return pendingOpeningFile;
  if (pendingOpeningFile) clearTimeout(pendingOpeningFile.timer);
  const entry={id:file.id,key:file.officeBlob,source:savedOfficeBlob(file)};
  pendingOpeningFile=entry;
  if (file.openingContentRevision!==file.officeBlob && ['docx','xlsx','pptx'].includes(file.officeExtension)) {
    entry.surface=entry.source.then(blob=>{
      if (entry.claimed || (pendingOpeningFile===entry && canPreloadWorkspace())) return prepareOpeningSurface(file,blob);
      entry.surface=undefined;
    }).catch(()=>{entry.surface=undefined;});
  }
  entry.source.catch(()=>{if (pendingOpeningFile===entry) pendingOpeningFile=undefined;});
  entry.timer=setTimeout(()=>{if (pendingOpeningFile===entry) pendingOpeningFile=undefined;},120000);
  return entry;
}
function takeOpeningFile(file) {
  const entry=pendingOpeningFile;
  if (!entry) return;
  clearTimeout(entry.timer);
  pendingOpeningFile=undefined;
  if (entry.id===file.id && entry.key===file.officeBlob && !file.sharedDocument && !sharedEditingSessions.has(file.id) && !existingSharedId(file)) {
    entry.claimed=true;
    return entry;
  }
}

// The opening surface edits workspace content or specific text/value fields in the original
// Office package. Excerpts and thumbnails are never used as a source for writing a file.
function openingWorkspaceContent(file, host) {
  const content=file.content;
  if (file.type==='Doc') return documentEditor(file,host);
  if (file.type==='Drawing') return drawingEditor({...file,content:Array.isArray(content)?content:[]},host);
  if (file.type==='Slide' && Array.isArray(content) && content.length && !content.some(s=>s[4]?.composition))
    return slideEditor(file,host);
  if (file.type==='Sheet' && content) {
    const sheets=workbookSheets(content);
    if (sheets?.length && sheets.every(sheet=>sheet.rows.length<=200 && sheet.rows.every(row=>row.length<=40)))
      return sheetEditor(file,host);
  }
}

async function openingPackageContent(file, blob, host) {
  if (!blob || blob.size>8*1024*1024 || !['docx','pptx','xlsx'].includes(file.officeExtension)) return;
  const pkg=await editableOfficePackage(blob);
  if (Object.keys(pkg.parts).some(path=>path.startsWith('_xmlsignatures/'))) return;
  let path,doc;
  if (file.officeExtension==='xlsx') {
    const book=pkg.doc('xl/workbook.xml');
    const first=pkg.nodes(book,'sheet').find(s=>!['hidden','veryHidden'].includes(s.getAttribute('state')));
    if (!first || pkg.nodes(book,'workbookProtection').length) return;
    path=pkg.linked('xl/workbook.xml',first);
    doc=pkg.doc(path);
    // Defer restricted ranges, complex calculated cells and validation to the full spreadsheet engine.
    if (['sheetProtection','mergeCells','dataValidations','tableParts','pivotTableParts'].some(key=>pkg.nodes(doc,key).length) ||
        pkg.nodes(doc,'f').some(f=>f.hasAttribute('t')) || pkg.parts['xl/calcChain.xml']) return;
    const strings=pkg.parts['xl/sharedStrings.xml'] ? pkg.nodes(pkg.doc('xl/sharedStrings.xml'),'si') : [];
    const table=element('table','','opening-cells'), head=table.createTHead().insertRow();
    head.append(element('th'));
    for (let col=0;col<8;col++) head.append(element('th',columnName(col)));
    const body=table.createTBody(), values=new Map(pkg.nodes(doc,'c').map(c=>[c.getAttribute('r'),c]));
    const sheetData=pkg.nodes(doc,'sheetData')[0];
    if (!sheetData) return;
    const add=tag=>doc.createElementNS(sheetData.namespaceURI,tag);
    const edits=new Map();
    for (let n=1;n<=18;n++) {
      const row=body.insertRow();row.append(element('th',String(n)));
      for (let col=0;col<8;col++) {
        const address=columnName(col)+n, cell=values.get(address), kind=cell?.getAttribute('t');
        const v=cell && pkg.nodes(cell,'v')[0]?.textContent || '';
        const f=cell && pkg.nodes(cell,'f')[0];
        const input=element('input');
        input.setAttribute('aria-label',address);
        input.value=f?'='+f.textContent:kind==='s'?(strings[Number(v)]?.textContent || ''):kind==='inlineStr'?cell.textContent:v;
        input.readOnly=Boolean(f || (kind && !['s','inlineStr','n','str'].includes(kind)));
        input.oninput=()=>edits.set(address,{n,col,value:input.value});
        row.insertCell().append(input);
      }
    }
    host.append(table);
    return ()=>{
      for (const [address,{n,col,value}] of edits) {
        let cell=values.get(address);
        if (!cell) {
          let row=pkg.nodes(sheetData,'row').find(r=>Number(r.getAttribute('r'))===n);
          if (!row) {
            row=add('row');row.setAttribute('r',String(n));
            sheetData.insertBefore(row,Array.from(sheetData.children).find(r=>Number(r.getAttribute('r'))>n) || null);
          }
          cell=add('c');cell.setAttribute('r',address);
          row.insertBefore(cell,Array.from(row.children).find(c=>{
            const letters=c.getAttribute('r')?.match(/^[A-Z]+/)?.[0];
            return !letters || letters.length>1 || letters>columnName(col);
          }) || null);
          values.set(address,cell);
        }
        for (const child of Array.from(cell.children)) if (['v','is','f'].includes(child.localName)) child.remove();
        cell.removeAttribute('t');
        if (value.startsWith('=') && value.length>1) {
          const f=add('f');f.textContent=value.slice(1);cell.prepend(f);
        } else if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)) {
          const v=add('v');v.textContent=value;cell.prepend(v);
        } else if (value) {
          cell.setAttribute('t','inlineStr');
          const inline=add('is'),t=add('t');t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
          t.textContent=value;inline.append(t);cell.prepend(inline);
        }
      }
      // The used range is optional. Let the reader recompute it when a new cell extends the sheet.
      pkg.nodes(doc,'dimension')[0]?.remove();
      const calc=pkg.nodes(book,'calcPr')[0];
      if (calc) {calc.setAttribute('fullCalcOnLoad','1');pkg.saveXml('xl/workbook.xml',book);}
      pkg.saveXml(path,doc);return pkg.blob();
    };
  }
  if (file.officeExtension==='docx') {
    if (pkg.parts['word/settings.xml'] && ['documentProtection','writeProtection','trackRevisions'].some(key=>pkg.nodes(pkg.doc('word/settings.xml'),key).length)) return;
    path='word/document.xml';
  } else {
    const presentation=pkg.doc('ppt/presentation.xml');
    if (pkg.nodes(presentation,'modifyVerifier').length) return;
    path=presentationSlides(pkg)[0];
  }
  if (!path) return;
  doc=pkg.doc(path);
  if (['fldChar','fldSimple','sdt','ins','del','fld'].some(key=>pkg.nodes(doc,key).length)) return;
  const paper=element('div','','opening-paper');
  const changes=new Map();
  const ns=file.officeExtension==='docx'?'http://schemas.openxmlformats.org/wordprocessingml/2006/main':'http://schemas.openxmlformats.org/drawingml/2006/main';
  for (const paragraph of Array.from(doc.getElementsByTagNameNS(ns,'p')).slice(0,80)) {
    const line=element('p');
    const runs=Array.from(paragraph.getElementsByTagNameNS(ns,'t'));
    // Empty paragraphs (including a freshly saved, blank document) still accept the first keystroke.
    if (!runs.length && Array.from(paragraph.children).every(c=>['pPr','endParaRPr'].includes(c.localName))) runs.push(null);
    for (let run of runs) {
      const field=element('span',run?.textContent || '');
      field.contentEditable='plaintext-only';field.setAttribute('role','textbox');
      field.setAttribute('aria-label',file.type==='Doc'?'Document text':'Slide text');
      const prefix=file.type==='Doc'?'w:':'a:';
      const node=name=>doc.createElementNS(ns,prefix+name);
      let inserted=[];
      const apply=value=>{
        if (!run) {
          const container=node('r');
          run=node('t');container.append(run);
          paragraph.insertBefore(container,Array.from(paragraph.children).find(c=>c.localName==='endParaRPr') || null);
        }
        for (const child of inserted) child.remove();
        inserted=[];
        const [first,...rest]=value.split('\n');
        run.textContent=first;run.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
        let anchor=file.type==='Doc'?run:run.parentElement;
        for (const text of rest) {
          const br=node('br'),t=node('t');t.textContent=text;
          t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
          let next=t;
          if (file.type==='Slide') {
            next=node('r');
            const style=Array.from(run.parentElement.children).find(c=>c.localName==='rPr');
            if(style)next.append(style.cloneNode(true));
            next.append(t);
          }
          anchor.after(br,next);anchor=next;inserted.push(br,next);
        }
      };
      field.oninput=()=>changes.set(apply,field.innerText);
      line.append(field);
    }
    if(line.childElementCount)paper.append(line);
  }
  if (!paper.childElementCount) return;
  host.append(paper);
  return ()=>{
    for (const [apply,value] of changes) apply(value);
    changes.clear();
    pkg.saveXml(path,doc);return pkg.blob();
  };
}
