// Document bytes live in IndexedDB. A file-list record points at its last committed version.
const officeExtensions = { docx: 'Doc', odt: 'Doc', doc: 'Doc', rtf: 'Doc', xlsx: 'Sheet', ods: 'Sheet', xls: 'Sheet', pptx: 'Slide', odp: 'Slide', ppt: 'Slide', odg: 'Drawing' };
const officeDefaults = { Doc: 'docx', Sheet: 'xlsx', Slide: 'pptx', Drawing: 'odg' };
const officeNames = { Doc: 'Writer', Sheet: 'Calc', Slide: 'Impress', Drawing: 'Draw' };
const openOfficeWindow = window.open.bind(window);
// Keep the last editable drawing available between editor frames in this tab.
// The receiving editor must find the matching token on the system clipboard.
let lastOfficeDrawing;
function rememberOfficeDrawing(token,bytes) {
  lastOfficeDrawing={token,bytes:new Uint8Array(bytes)};
}
function copiedOfficeDrawing(token) {
  return token && token===lastOfficeDrawing?.token ? lastOfficeDrawing.bytes : undefined;
}
const canRunOffice = Boolean(window.betaAccount) || window.crossOriginIsolated && typeof SharedArrayBuffer === 'function' && typeof WebAssembly === 'object';
// The frame stays in one DOM slot for its lifetime. Its browsing context and workers survive activation on WebKit too.
const idleOfficeEngines=new Set();
const officePreloadLimit=(navigator.deviceMemory<=4 || matchMedia('(pointer:coarse)').matches) ? 1 : 2;
function engineTarget(idle) {
  return idle.snapshot || idle.opening || idle.prepared?.target;
}
function preparedOfficeEngine(target) {
  return [...idleOfficeEngines].find(idle=>sameOfficeTarget(engineTarget(idle),target));
}
function prepareOfficeEngine(additional=false) {
  if (window.betaAccount) {
    const origin=window.betaAccount.editorOrigin;
    if (origin && !document.getElementById('office-preconnect')) {
      const link=element('link');link.id='office-preconnect';link.rel='preconnect';link.href=origin;document.head.append(link);
    }
    return;
  }
  if (!canRunOffice || !canPreloadWorkspace() || activeEditor) return;
  if ((!additional && idleOfficeEngines.size) || idleOfficeEngines.size>=officePreloadLimit) return;
  const frame = element('iframe','','office-idle-engine');
  frame.inert = true;
  frame.title = 'Office engine';
  frame.setAttribute('aria-hidden','true');
  configureOfficeFrame(frame);
  const channel = new MessageChannel();
  const idle = {frame,channel,connected:false};
  function listening(event) {
    if (event.source!==frame.contentWindow || event.origin!==location.origin || event.data!=='office-frame-listening') return;
    idle.connected=true;
    frame.contentWindow.postMessage('office-connect',location.origin,[channel.port2]);
    window.removeEventListener('message',listening);
  }
  retainOfficeEngine(idle,()=>window.removeEventListener('message',listening));
  channel.port1.onmessage=({data})=>{
    if (data.kind==='error') {
      if (idle.prepared) skipOfficePreload(idle.prepared.file);
      idle.discard();
      if (idle.opening) scheduleWorkspacePreload();
    }
    else if (data.kind==='started') {
      idle.started=true;
      idle.prepareFile?.();
    } else if (data.kind==='ready' && idle.opening) {
      idle.snapshot=idle.opening;
      if (!data.preserveStructureLock) idle.snapshot.structureLock=undefined;
      scheduleWorkspacePreload();
    } else if (idle.opening && ['changed','formula-edit','cell-edit'].includes(data.kind)) idle.discard();
  };
  window.addEventListener('message',listening);
  frame.src='office/frame.html';
  $('editor').after(frame);
  return idle;
}
// Each retained frame owns a single isolated native document and its workers.
function retainOfficeEngine(idle,cleanup) {
  if (idleOfficeEngines.size>=officePreloadLimit) idleOfficeEngines.values().next().value.discard();
  let timer;
  // Keep the engine available while browsing. Give an inactive tab a short grace period.
  function visibilityChanged() {
    clearTimeout(timer);
    if (document.hidden) timer=setTimeout(()=>idle.discard(),120000);
  }
  document.addEventListener('visibilitychange',visibilityChanged);
  visibilityChanged();
  idle.release=()=>{
    clearTimeout(timer);
    document.removeEventListener('visibilitychange',visibilityChanged);
    window.removeEventListener('pagehide',idle.discard);
    cleanup?.();
    idleOfficeEngines.delete(idle);
  };
  idle.discard=()=>{
    if (!idleOfficeEngines.has(idle)) return;
    idle.release();
    idle.channel.port1.close();idle.channel.port2.close();
    try {idle.frame.contentWindow?.releaseOfficeEngine?.();} finally {idle.frame.remove();}
  };
  idleOfficeEngines.add(idle);
  window.addEventListener('pagehide',idle.discard);
}
async function officeOpenPayload(file,extension,source,csv,drawingSource) {
  let compiledArrays=false,structureLock;
  if (extension==='xlsx' && source && !csv) {
    const prepared=await rewriteExcelLookups(source,true).catch(()=>source);
    compiledArrays=prepared!==source;
    source=prepared;
  }
  const bytes=source && await source.arrayBuffer();
  const pivotCharts=extension==='xlsx' && bytes && !csv ? await workbookPivotCharts(source,undefined,undefined,bytes) : undefined;
  if (extension==='xlsx' && file.officeBlob && !csv) structureLock=await readWorkbookStructureLock(source,bytes);
  const message={kind:'open',extension,bytes,compiledArrays,pivotCharts,lockStructure:Boolean(structureLock),
    csv:Boolean(csv),drawingType:drawingSource?.name.split('.').pop().toLowerCase()};
  return {message,structureLock};
}

// Prepare a small local file. Hand off an open in progress through the same port
// if the user clicks before the native editor reports ready.
function prepareLocalOfficeSession(file,priorities) {
  if (activeEditor || !canRunOffice || !canPreloadWorkspace() || !canPrepareOfficeFile(file)) return;
  const target=officeTarget(file,!file.id);
  if (file.id && !files.some(f=>sameOfficeTarget(officeTarget(f),target) && !f.trash)) return;
  if (preparedOfficeEngine(target)) return;
  let idle=[...idleOfficeEngines].find(engine=>!engineTarget(engine));
  if (!idle && idleOfficeEngines.size>=officePreloadLimit) {
    const unused=[...idleOfficeEngines].find(engine=>!priorities.some(t=>sameOfficeTarget(t,engineTarget(engine))));
    if (!unused) return;
    unused.discard();
  }
  idle ??=prepareOfficeEngine(true);
  if (!idle) return;
  const source=Promise.resolve().then(()=>target.blank ? null :
    file.officeBlob ? savedOfficeBlob(file) : nativeExport[file.type][3](file));
  const extension=file.officeExtension || officeDefaults[file.type];
  const entry={file,target,source};
  // Read and convert concurrently with engine startup. Large and legacy binary imports open on demand.
  entry.payload=source.then(blob=>!blob || (blob.size<=2*1024*1024 && /^(docx|odt|xlsx|ods|pptx|odp|odg)$/.test(extension))
    ? officeOpenPayload(file,extension,blob) : undefined).catch(()=>undefined);
  idle.prepared=entry;
  idle.prepareFile=async()=>{
    const payload=await entry.payload;
    if (!idleOfficeEngines.has(idle) || idle.prepared!==entry || idle.opening || activeEditor ||
        !canPreloadWorkspace() || !canPrepareOfficeFile(file)) return;
    if (!payload) {
      skipOfficePreload(file);
      idle.prepared=idle.prepareFile=undefined;
      scheduleWorkspacePreload();
      return;
    }
    if (!target.blank && !files.some(f=>!f.trash && sameOfficeTarget(officeTarget(f),target))) return;
    idle.opening={...target,revision:0,structureLock:payload.structureLock};
    idle.channel.port1.postMessage(payload.message,payload.message.bytes ? [payload.message.bytes] : []);
  };
  if (idle.started) void idle.prepareFile();
}

function configureOfficeFrame(frame) {
  frame.setAttribute('allow','cross-origin-isolated; fullscreen; clipboard-read; clipboard-write');
  frame.setAttribute('sandbox','allow-scripts allow-same-origin allow-downloads allow-forms allow-modals allow-presentation');
}
let officeDatabase;
function officeStore(mode, operation) {
  if (!officeDatabase) officeDatabase = new Promise((resolve, reject) => {
    const request = indexedDB.open('synchronous.office', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('documents');
    request.onerror = () => { officeDatabase = undefined; reject(request.error); };
    request.onsuccess = () => resolve(request.result);
  });
  return officeDatabase.then(db => new Promise((resolve, reject) => {
    const transaction = db.transaction('documents', mode);
    const request = operation(transaction.objectStore('documents'));
    transaction.oncomplete = () => resolve(request.result);
    transaction.onabort = () => reject(transaction.error || request.error || Error('Browser storage could not complete the operation.'));
  }));
}

async function readOfficeRevision(key) {
  if(window.betaAccount) return (await betaRequest('/beta/blobs/'+encodeURIComponent(key))).blob();
  const stored = await officeStore('readonly', store => store.get(key));
  if (stored instanceof Blob) return stored;
  if (stored instanceof ArrayBuffer) return new Blob([stored], {type: 'application/octet-stream'});
  throw Error('This browser is missing the stored file. Import the original again.');
}
function savedOfficeBlob(file) {
  return readOfficeRevision(file.officeBlob);
}
async function writeOfficeRevision(key, blob) {
  if(window.betaAccount) return betaRequest('/beta/blobs/'+encodeURIComponent(key),{method:'PUT',body:blob});
  // Some WebKit storage backends reject Blob values but persist the same bytes as an ArrayBuffer.
  const bytes = await blob.arrayBuffer();
  // Live revisions use fresh IDs. Backup imports reuse the hash of the verified bytes.
  return officeStore('readwrite', store => {
    store.put({key,bytes:bytes.byteLength},'size:'+key);
    return store.put(bytes,key);
  });
}
async function localFileStorage() {
  const manifest=workspaceStorage.getItem('synchronous.files') || '[]';
  const records=workspaceStorage.getItem('synchronous.records') || '';
  const sizes=new Map();
  let used=new Blob([manifest,records]).size;
  const keys=new Set(JSON.parse(manifest).flatMap(officeBlobKeys));
  if(keys.size){
    const index=await officeStore('readonly',store=>store.getAll(IDBKeyRange.bound('size:','size:\uffff')));
    for(const {key,bytes} of index)if(keys.has(key))sizes.set(key,bytes);
    for(const key of keys){
      if(!sizes.has(key)){
        // Older workspaces stored the binary alone. Index each legacy revision once.
        const value=await officeStore('readwrite',store=>{
          const request=store.get(key);
          request.onsuccess=()=>{
            const bytes=request.result?.size ?? request.result?.byteLength;
            if(Number.isSafeInteger(bytes))store.put({key,bytes},'size:'+key);
          };
          return request;
        });
        const bytes=value?.size ?? value?.byteLength;
        if(!Number.isSafeInteger(bytes))throw Error('A saved file version is missing from this device.');
        sizes.set(key,bytes);
      }
      used+=sizes.get(key);
    }
  }
  return {used,quota:10_000_000_000,revisions:[...sizes].map(([key,bytes])=>({key,bytes}))};
}
function firstOfficeVersion(file) {
  return file.officeOriginal || file.officeVersions?.at(-1) || { key: file.officeBlob, at: file.officeSavedAt || file.updated };
}
function officeBlobKeys(file) {
  return [file.officeBlob, file.officeOriginal?.key, ...(file.officeVersions || []).map(version => version.key),file.meetingArchiveKey].filter(Boolean);
}
function previousOfficeVersions(file, nextKey) {
  if (!file?.officeBlob) return [];
  const original = firstOfficeVersion(file);
  const versions = [{ key: file.officeBlob, at: file.officeSavedAt || file.updated }, ...(file.officeVersions || [])];
  let unnamed=0;
  const recent=versions.filter((v,i)=>v.key!==original.key && v.key!==nextKey && versions.findIndex(w=>w.key===v.key)===i)
    .filter(v=>file.officeVersionNames?.[v.key] || unnamed++<5);
  return original.key === nextKey ? recent : [...recent, original];
}
async function removeUnusedOfficeBlob(key) {
  if(window.betaAccount){await betaFlush();return betaRequest('/beta/blobs/'+encodeURIComponent(key),{method:'DELETE'});}
  if (!key) return;
  const current = JSON.parse(workspaceStorage.getItem('synchronous.files') ?? '[]');
  if (!current.some(item => officeBlobKeys(item).includes(key))) await officeStore('readwrite', store => {
    store.delete('size:'+key);
    return store.delete(key);
  });
}
async function commitOfficeBlob(record, previous, blob, options={}) {
  const key = crypto.randomUUID();
  await writeOfficeRevision(key, blob);
  let committed = false,releaseEditor;
  try {
    if(options.background && activeEditor?.readFile?.()?.id===record.id){
      const editor=activeEditor;
      releaseEditor=await editor.prepareQueryRefresh?.(previous,Boolean(options.sharedRefresh || options.scoutEdit));
      if(!releaseEditor || activeEditor!==editor)throw Error(options.scoutEdit?'Finish saving your current edit, then ask Scout again.':'Refresh will resume when the workbook is idle.');
    }
    options.checkBeforeSave?.();
    const existing = files.find(item => item.id === record.id);
    if (JSON.stringify(existing) !== JSON.stringify(previous)) throw Error('This file changed in another tab. Export your edits before reopening it.');
    const now = Date.now();
    const next = { ...record, officeBlob: key, officeOriginal: previous?.officeBlob ? firstOfficeVersion(previous) : { key, at: now }, officeVersions: previousOfficeVersions(previous, key), officeSavedAt: now, updated: now };
    delete next.openingContentRevision;
    if(options.queryResult)next.sheetQuery={...record.sheetQuery,dataRevision:key};
    committed = save(previous ? files.map(item => item.id === next.id ? next : item) : [...files, next],options);
    if (!committed) throw Error('Workspace save failed. Your editor is still open.');
    releaseEditor?.(next);releaseEditor=undefined;
    if (previous?.officeBlob) {
      const retained = new Set(officeBlobKeys(next));
      for (const old of officeBlobKeys(previous)) if (!retained.has(old)) removeUnusedOfficeBlob(old).catch(console.error);
    }
    return next;
  } finally {
    releaseEditor?.();
    if (!committed) await removeUnusedOfficeBlob(key);
  }
}
async function chooseWorksheetTransfer(sheet,canMove,lightweight=false) {
  const editor=activeEditor,source=editor?.readFile();
  if(source?.type!=='Sheet')return null;
  const workbooks=files.filter(file=>file.type==='Sheet' && file.id!==source.id && !file.trash &&
    !file.sharedDocument && !file.responseSourceForm && (lightweight?!file.officeBlob:
      !file.officeExtension || file.officeExtension==='xlsx'));
  const dialog=$('file-action-dialog'),body=$('file-action-body');
  $('file-action-title').textContent='Move or copy worksheet';
  const form=element('form');body.replaceChildren(form);dialog.returnValue='';
  const target=field('Destination workbook','select','',form);
  target.add(new Option('New workbook','new'));
  for(const file of workbooks)target.add(new Option(file.name,file.id));
  const name=field('Workbook name','input',sheet+' workbook',form);name.required=true;
  target.onchange=()=>{name.parentElement.hidden=target.value!=='new';name.required=target.value==='new';};
  const operation=field('Operation','select','',form);
  operation.add(new Option('Copy worksheet','copy'));
  if(canMove)operation.add(new Option('Move worksheet','move'));
  form.append(element('p','The worksheet is added at the end of the destination. Moving removes it from this workbook after the destination saves.','muted'));
  const actions=element('div','','actions'),submit=element('button','Continue','primary');
  submit.type='submit';actions.append(button('Cancel',()=>dialog.close()),submit);form.append(actions);
  form.onsubmit=event=>{event.preventDefault();if(form.reportValidity())dialog.close('transfer');};
  await new Promise(resolve=>{dialog.addEventListener('close',resolve,{once:true});dialog.showModal();});
  if(dialog.returnValue!=='transfer' || activeEditor!==editor)return null;
  const previous=workbooks.find(file=>file.id===target.value);
  if(target.value!=='new' && (!previous || JSON.stringify(files.find(file=>file.id===previous.id))!==JSON.stringify(previous)))
    throw Error('The destination workbook changed. Reopen the worksheet menu.');
  const record=previous || {...create('Sheet',name.value.trim() || sheet+' workbook'),parent:source.parent};
  return {editor,record,previous,move:operation.value==='move'};
}
async function prepareNativeWorksheetTransfer(sheet,canMove){
  const plan=await chooseWorksheetTransfer(sheet,canMove);
  if(!plan)return null;
  const input=plan.previous && (plan.previous.officeBlob?await savedOfficeBlob(plan.previous):excelPackage(plan.previous));
  if(input && await readWorkbookStructureLock(input))throw Error('Unlock the destination workbook before transferring a worksheet.');
  return {plan,bytes:input && await input.arrayBuffer()};
}
async function saveNativeWorksheetTransfer(plan,bytes){
  if(activeEditor!==plan.editor)throw Error('The source workbook is no longer open.');
  const blob=new Blob([bytes],{type:officeMime+nativeExport.Sheet[2]});
  const archive=await readOfficeArchive(blob);
  if(archive.names.some(path=>path.startsWith('xl/externalLinks/')))
    throw Error('The destination would contain external workbook links. Use a worksheet with self-contained formulas.');
  const saved=await commitOfficeBlob({...plan.record,officeExtension:'xlsx',officeExcerpt:'',officeSheetPreview:undefined},plan.previous,blob);
  if(window.betaAccount)await betaFlush();
  return saved.name;
}
function showOfficeHistory(file) {
  const dialog = $('file-action-dialog');
  $('file-action-title').textContent = 'Version history · ' + file.name;
  const list = element('div', '', 'version-history');
  const versions = [{ key: file.officeBlob, at: file.officeSavedAt || file.updated }, ...(file.officeVersions || [])];
  for (const [index, version] of versions.entries()) {
    const row = element('div', '', 'version-entry');
    const when = new Date(version.at).toLocaleString();
    const original = version.key === firstOfficeVersion(file).key;
    const label=file.officeVersionNames?.[version.key] || '';
    row.append(element('span', (index ? '' : 'Current · ') + (original ? 'Original · ' : '') + (label ? label+' · ' : '') + when),
      button('Download', () => downloadSavedOfficeFile({ ...file, officeBlob: version.key })));
    row.append(button(label?'Rename version':'Name version',async()=>{
      const value=await workspacePrompt('Version name',label);
      if(value===null)return;
      const current=files.find(candidate=>candidate.id===file.id && !candidate.trash);
      if(!current || !officeBlobKeys(current).includes(version.key) || (current.officeVersionNames?.[version.key] || '')!==label){
        await workspaceAlert('This version changed. Reopen version history.');return;
      }
      const names={...current.officeVersionNames};
      if(value.trim())names[version.key]=value.trim();else delete names[version.key];
      const updated={...current,officeVersionNames:names};
      if(save(files.map(candidate=>candidate.id===current.id?updated:candidate)))showOfficeHistory(updated);
    }));
    row.append(button('Make a copy', async event => {
      const trigger = event.currentTarget;
      trigger.disabled = true;
      try {
        const name = await workspacePrompt('Name this version’s copy', file.name+' copy');
        if (!name?.trim()) return;
        const bytes = await readOfficeRevision(version.key);
        const copy = create(file.type, name.trim());
        copy.parent = files.find(item => item.id === file.id)?.parent ?? null;
        copy.officeExtension = file.officeExtension || officeDefaults[file.type];
        await commitOfficeBlob(copy, undefined, bytes);
        dialog.close();
      } catch (error) { await workspaceAlert(error.message); }
      finally { trigger.disabled = false; }
    }));
    if (index) row.append(button('Restore', () => {
      const current = files.find(f => f.id === file.id);
      if (current?.officeBlob !== file.officeBlob || current.trash) {
        dialog.close();
        return workspaceAlert('The file changed. Reopen its version history.');
      }
      const now = Date.now();
      const restored = { ...current, officeOriginal: firstOfficeVersion(current), officeBlob: version.key, officeVersions: previousOfficeVersions(current, version.key),
        officeSavedAt: now, updated: now, officeExcerpt: '', officeSheetPreview: undefined };
      if (save(files.map(f => f.id === file.id ? restored : f))) dialog.close();
    }));
    list.append(row);
  }
  $('file-action-body').replaceChildren(list, button('Close', () => dialog.close()));
  if(!dialog.open)dialog.showModal();
}

async function downloadSavedOfficeFile(file) {
  try {
    const name=file.name+'.'+file.officeExtension;
    let blob=await savedOfficeBlob(file);
    if(file.officeExtension==='xlsx')blob=await workbookPivotCharts(blob,undefined,name);
    downloadFile(name,'application/octet-stream',blob);
  } catch (error) { workspaceAlert(error.message); }
}
function importOfficeFile(type) {
  const picker = element('input');
  picker.type = 'file';
  picker.accept = Object.keys(officeExtensions).filter(ext => !type || officeExtensions[ext] === type).map(ext => '.' + ext).join(',');
  picker.onchange = async () => {
    const source = picker.files[0];
    if (!source) return;
    const extension = source.name.split('.').at(-1).toLowerCase();
    if (!Object.hasOwn(officeExtensions, extension)) return workspaceAlert('Choose a supported Office or OpenDocument file.');
    if (!canRunOffice) return workspaceAlert('Open Synchronous through its local server to import and edit Office files.');
    if (!closeEditor(()=>picker.onchange())) return;
    const file = create(officeExtensions[extension], source.name.slice(0, -extension.length - 1) || 'Untitled');
    file.officeExtension = extension;
    try {
      // Retain the exact import, even if the engine subsequently cannot open it.
      const imported = await commitOfficeBlob(file, undefined, source);
      openWorkspaceFile(imported);
    } catch (error) { workspaceAlert(error.message); }
  };
  picker.click();
}

function importDiagram() {
  const picker = element('input'); picker.type = 'file'; picker.accept = '.vsdx,.vsd,.vdx,.svg';
  picker.onchange = () => {
    const source = picker.files[0];
    if (!source || !/\.(vsdx|vsd|vdx|svg)$/i.test(source.name)) return;
    openWorkspaceFile(create('Drawing', source.name.replace(/\.[^.]+$/, '') || 'Drawing'),true,{drawingSource:source});
  };
  picker.click();
}

function showOfficePrintPreview(blob, name) {
  const url = URL.createObjectURL(blob);
  const dialog = element('dialog','','office-file-dialog office-print-preview');
  dialog.setAttribute('aria-label','Print preview');
  const paper = element('iframe');
  paper.title = 'Printable PDF';
  const download = element('a','Download PDF');
  download.download = name + '.pdf';
  download.href = url;
  const external = element('a','Open PDF in new tab');
  external.href = url;
  external.target = '_blank';
  external.rel = 'noopener';
  const print = button('Print',()=>{
    try { paper.contentWindow.focus(); paper.contentWindow.print(); }
    catch { external.click(); }
  },'primary');
  print.disabled = true;
  paper.onload = () => { print.disabled = false; };
  paper.src = url;
  const actions = element('footer','','actions');
  actions.append(external,download,button('Close',()=>dialog.close()),print);
  dialog.append(element('h2',name),paper,actions);
  document.body.append(dialog);
  dialog.addEventListener('close',()=>{ dialog.remove(); URL.revokeObjectURL(url); },{once:true});
  dialog.showModal();
}

function officePreviewPdf(blob,extension,signal){
  return convertWorkspaceOffice(blob,extension,'pdf',signal);
}
async function convertWorkspaceOffice(blob, extension, format, signal) {
  signal.throwIfAborted();
  if(window.betaAccount){
    const url=format==='xlsx'?'/beta/recalculate/xlsx':'/beta/preview/'+extension+'?format='+encodeURIComponent(format);
    return (await betaRequest(url,{method:'POST',body:blob,signal})).blob();
  }
  if(!canRunOffice)throw Error('Open the local workspace server to preview this Office file.');
  const bytes=await blob.arrayBuffer();
  signal.throwIfAborted();
  return new Promise((resolve,reject)=>{
    const frame=element('iframe','','office-preview-engine'),channel=new MessageChannel();
    frame.title='Office document converter';
    frame.inert=true;
    frame.setAttribute('aria-hidden','true');
    frame.allow='cross-origin-isolated';
    frame.sandbox='allow-scripts allow-same-origin';
    function finish(error,pdf){
      signal.removeEventListener('abort',cancel);
      window.removeEventListener('message',connect);
      channel.port1.close();channel.port2.close();
      try{frame.contentWindow?.releaseOfficeEngine?.();}catch{}
      frame.remove();
      if(error)reject(error);else resolve(pdf);
    }
    function cancel(){finish(signal.reason);}
    function connect(event){
      if(event.origin!==location.origin || event.source!==frame.contentWindow || event.data!=='office-frame-listening')return;
      window.removeEventListener('message',connect);
      frame.contentWindow.postMessage('office-connect',location.origin,[channel.port2]);
    }
    channel.port1.onmessage=({data})=>{
      if(data.kind==='started')channel.port1.postMessage({kind:'open',extension,bytes},[bytes]);
      if(data.kind==='ready')channel.port1.postMessage({kind:'convert',format,recalculate:format==='xlsx'});
      if(data.kind==='converted'){
        const mime={pdf:'application/pdf',png:'image/png'}[format] || officeMime+nativeExport[officeExtensions[format]][2];
        finish(null,new Blob([data.bytes],{type:mime}));
      }
      if(data.kind==='error')finish(Error(data.message || 'The Office preview could not be rendered.'));
    };
    signal.addEventListener('abort',cancel,{once:true});
    window.addEventListener('message',connect);
    frame.src='office/frame.html';
    document.body.append(frame);
  });
}

function offerOfficeWindow(file) {
  const dialog = element('dialog','','office-file-dialog office-window-dialog');
  dialog.setAttribute('aria-label','New window');
  const link = element('a','Open in new tab');
  const address = new URL(location.pathname,location.origin);
  address.searchParams.set('file',file.id);
  link.href = address.href;
  link.target = '_blank';
  link.rel = 'noopener';
  link.onclick = () => dialog.close();
  const actions=element('footer','','actions');
  actions.append(button('Cancel',()=>dialog.close()),link);
  dialog.append(element('h2',file.name),actions);
  document.body.append(dialog);
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});
  dialog.showModal();
  link.focus();
}

function mountOfficeFile(file, isNew, { form, surface, name, actions, submit, download, insertChart, trigger, status, blank, csv, drawingSource }) {
  const extension = file.officeExtension || officeDefaults[file.type];
  let sourceRead;
  function sourceBlob() {
    if (!sourceRead) {
      sourceRead=Promise.resolve().then(()=>drawingSource || csv || (file.officeBlob ? savedOfficeBlob(file) : null));
      sourceRead.catch(()=>{sourceRead=undefined;});
    }
    return sourceRead;
  }
  async function prepareCurrentFile(sourcePort,prepared) {
    if (prepared) {
      const staged=await prepared.payload;
      if (staged || disposed || sourcePort!==port) return staged;
    }
    let source=await sourceBlob();
    if (disposed || sourcePort!==port) return;
    if (!source && !blank && nativeExport[file.type]) source=nativeExport[file.type][3](file);
    return officeOpenPayload(file,extension,source,csv,drawingSource);
  }
  let ready = false, startupFailed=false;
  let disposed = false;
  let pending;
  let queuedFileAction;
  let cellEditing = false;
  let formulaEditing = false, formulaRevision = 0, savedFormulaRevision = 0;
  let importedStructureLock;
  let revision = 0;
  let savedRevision = 0;
  let excerpt = file.officeExcerpt || '';
  let sheetPreview = file.officeSheetPreview;
  let contextWaiter;
  const chartReads = new AbortController();
  let autosaveTimer;
  let leaving;
  let closeCheck = 0;
  let refreshView;
  async function prepareQueryRefresh(base,shared=false){
    if(!base || !shared && !base.sheetQuery || !ready || disposed || leaving || frame.inert || form.inert || dirty() || previous?.officeBlob!==base.officeBlob ||
      document.querySelector('dialog[open]') || frame.contentDocument?.querySelector('dialog[open]'))return;
    const source=frame,sourcePort=port,id=crypto.randomUUID();
    const focused=document.activeElement===source;
    source.inert=true;form.inert=true;
    const view=await new Promise(resolve=>{
      function finish(state){clearTimeout(timeout);sourcePort.removeEventListener('message',read);resolve(state);}
      function read({data}){if(data.kind==='query-view' && data.id===id)finish(data);}
      const timeout=setTimeout(()=>finish(null),2500);
      sourcePort.addEventListener('message',read);sourcePort.postMessage({kind:'query-view',id});
    });
    const release=next=>{
      form.inert=false;
      if(disposed || source!==frame)return;
      source.inert=false;
      if(!next)return;
      file=previous=next;sourceRead=undefined;name.value=next.name;ready=false;revision=savedRevision=formulaRevision=savedFormulaRevision=0;
      excerpt=next.officeExcerpt || '';sheetPreview=next.officeSheetPreview;
      csv=drawingSource=undefined;
      cellEditing=formulaEditing=false;refreshView=view.tab?{...view,focused}:undefined;startFrame();
    };
    if(!view || !shared && !view.tab || view.modified || view.revision!==savedRevision || dirty() || disposed || leaving || source!==frame){release();return;}
    return release;
  }
  function checkBeforeClose() {
    clearTimeout(leaving.timer);
    leaving.timer = setTimeout(()=>{
      const message='The editor could not confirm your changes. Try saving again.';
      frame.inert=false;name.readOnly=false;display(message);
      leaving.reject(new Error(message));leaving=undefined;
    },10000);
    port.postMessage({kind:'check-edits',check:++closeCheck});
  }
  async function checkEdits(modified) {
    if (!leaving) return;
    clearTimeout(leaving.timer);
    if (pending) return;
    if (modified || dirty()) {
      if (autosaveEnabled()) {
        if (name.reportValidity()) { request('save'); return; }
      }
      const discard = await workspaceConfirm('Discard unsaved changes?', 'Discard');
      if (!discard) { frame.inert=false; name.readOnly=false; }
      leaving.resolve(discard);
    } else {closedClean=true;leaving.resolve(true);}
    leaving=undefined;
  }
  async function readChartWorksheet(signal,worksheet) {
    if (!ready || disposed) throw Error('Wait for the worksheet to finish opening.');
    const readSignal = AbortSignal.any([signal,chartReads.signal,AbortSignal.timeout(15000)]);
    readSignal.throwIfAborted();
    const id=crypto.randomUUID(), sourcePort=port;
    return new Promise((resolve,reject)=>{
      const stop=()=>{
        sourcePort.removeEventListener('message',receive);
        reject(readSignal.reason?.name==='TimeoutError' ? Error('Reading the worksheet timed out. Try again when the editor is ready.') : readSignal.reason);
      };
      const receive=({data})=>{
        if(data.kind!=='chart-source' || data.id!==id)return;
        readSignal.removeEventListener('abort',stop);
        sourcePort.removeEventListener('message',receive);
        if(data.error)reject(Error(data.error));
        else resolve(data);
      };
      readSignal.addEventListener('abort',stop,{once:true});
      sourcePort.addEventListener('message',receive);
      sourcePort.postMessage({kind:'chart-source',id,worksheet,commit:true});
    });
  }
  function requestContext() {
    if (!ready || disposed) return Promise.resolve();
    if (contextWaiter) return contextWaiter.promise;
    let resolve;
    const promise = new Promise(done => { resolve = done; });
    const timer = setTimeout(() => { contextWaiter = undefined; resolve(); }, 2500);
    contextWaiter = { promise, finish() { clearTimeout(timer); contextWaiter = undefined; resolve(); } };
    port.postMessage({ kind: 'context' });
    return promise;
  }
  let channel, port, frame, startTimer, stagedPayload;
  let connected=false, recoveredStartup=false;
  actions.classList.add('native-file-actions');
  status.className = 'office-status';
  const notice = element('div', '', 'office-notice');
  notice.setAttribute('role', 'status');
  notice.hidden = true;
  surface.className = 'office-surface';
  const formatPicker = element('select', '', 'office-formats');
  formatPicker.setAttribute('aria-label', 'Export format');
  const alternates = { Doc: ['docx', 'odt', 'doc', 'rtf'], Sheet: ['xlsx', 'ods', 'csv', 'xls'], Slide: ['pptx', 'odp', 'ppt', 'svg', 'png', 'jpg','png-zip','svg-zip'], Drawing: ['odg', 'svg', 'png', 'jpg','png-zip','svg-zip'] };
  formatPicker.add(new Option('Synchronous file (.sync)','sync'));
  for (const format of new Set([extension, ...alternates[file.type], 'pdf'])) {
    const label = {png:'PNG · current page',jpg:'JPG · current page',csv:'CSV · active sheet','png-zip':'PNG · all pages (ZIP)','svg-zip':'SVG · all pages (ZIP)'};
    formatPicker.add(new Option(label[format] || format.toUpperCase(), format));
  }
  formatPicker.title = 'Format for the Export button';
  actions.insertBefore(formatPicker, status);
  document.querySelector('.top-actions').before(actions);
  let closedClean=false;
  let previous = isNew ? undefined : file;
  const readFile = () => ({ ...file, name: name.value.trim(), officeExtension: extension, officeExcerpt: excerpt, officeSheetPreview: sheetPreview });
  const dirty = () => cellEditing || formulaEditing || formulaRevision !== savedFormulaRevision ||
    revision !== savedRevision || name.value.trim() !== file.name || Boolean(pending);
  function display(message) { status.textContent = message; submit.title = 'Save · ' + message; }
  function setBusy() {
    const busy=!ready || Boolean(pending);
    submit.disabled=busy;
    download.disabled=busy;
    if(insertChart)insertChart.disabled=busy;
  }
  function focusCanvas() {
    if (!disposed && ready && document.activeElement===$('file-path')?.querySelector('button'))
      frame.contentDocument?.querySelector('#qtcanvas')?.focus({preventScroll:true});
  }
  function showNative() {
    frame.inert=false;
    delete frame.dataset.opening;
    surface.removeAttribute('aria-busy');
    notice.hidden=true;
    setBusy();
    queueMicrotask(focusCanvas);
  }
  function scheduleSave() {
    clearTimeout(autosaveTimer);
    if (!ready || disposed || pending || leaving || cellEditing || formulaEditing || !autosaveEnabled() || !dirty() || !name.validity.valid) return;
    autosaveTimer = setTimeout(() => request('save', name.value.trim(), extension, false), 5000);
  }
  let insertionWaiter;
  function waitForOfficeSave() {
    return new Promise((resolve,reject)=>{
      const timeout=setTimeout(()=>{insertionWaiter=undefined;reject(Error('The editor has not confirmed saving yet.'));},45000);
      insertionWaiter=error=>{clearTimeout(timeout);insertionWaiter=undefined;error?reject(error):resolve();};
    });
  }
  async function saveForInsertion(){
    if(!ready || disposed || insertionWaiter)throw Error('Wait for the editor to finish opening or saving.');
    if(!name.reportValidity())throw Error('Give this file a name first.');
    if(pending)await waitForOfficeSave();
    const saved=waitForOfficeSave();request('save');await saved;
    return previous;
  }
  function scoutSelectionRequest(kind,id,replacement,signal){
    if(!ready || disposed || leaving || !name.checkValidity())throw Error('Wait for the Office editor to finish opening.');
    signal?.throwIfAborted();
    const source=port;
    return new Promise((resolve,reject)=>{
      const finish=(error,value)=>{
        clearTimeout(timer);source.removeEventListener('message',receive);signal?.removeEventListener('abort',abort);
        if(error)reject(error);else resolve(value);
      };
      const receive=({data})=>{
        if(data.kind==='scout-result' && data.id===id)finish(data.error && Error(data.error),data.selection);
      };
      const abort=()=>finish(signal.reason);
      const timer=setTimeout(()=>finish(Error('The Office editor did not confirm the selection operation.')),kind==='scout-pivot'?120000:8000);
      source.addEventListener('message',receive);
      signal?.addEventListener('abort',abort,{once:true});
      source.postMessage({kind,id,replacement,commit:kind!=='scout-apply'});
    });
  }
  async function readScoutSelection(signal){
    const id=crypto.randomUUID();
    const value=await scoutSelectionRequest('scout-selection',id,undefined,signal);
    return {...value,id};
  }
  async function applyScoutSelection(selection,replacement){
    if(cellEditing || formulaEditing)throw Error('Finish editing the cell, then select the range again and retry.');
    await scoutSelectionRequest('scout-apply',selection.id,replacement);
    try{await saveForInsertion();}
    catch(error){throw Error('The edit is in your open file. Save it from the editor. '+error.message);}
  }
  function fail(message) {
    insertionWaiter?.(Error(message));
    clearTimeout(startTimer);
    pending = undefined;
    queuedFileAction = undefined;
    if (leaving) {
      clearTimeout(leaving.timer);
      frame.inert = false;
      name.readOnly = false;
      leaving.reject(new Error(message));
      leaving = undefined;
    }
    setBusy();
    display(message);
    if (!ready) {
      startupFailed=true;
      surface.removeAttribute('aria-busy');
      notice.replaceChildren(element('p', message));
      notice.append(button('Retry opening',startFrame));
      if (drawingSource) notice.append(button('Choose another diagram',importDiagram));
      else if (file.officeBlob) notice.append(button('Download saved file', () => downloadSavedOfficeFile(file)));
      notice.hidden = false;
    }
  }
  function request(kind, outputName = name.value.trim(), outputFormat = formatPicker.value, commit = true) {
    if (!name.reportValidity() || !ready || pending) return;
    if(kind==='download' && outputFormat==='sync'){
      saveForInsertion().then(saved=>exportSynchronousFile({...saved,name:outputName})).catch(e=>workspaceAlert(e.message));
      return;
    }
    clearTimeout(autosaveTimer);
    const format = kind === 'print' ? 'pdf' : kind === 'download' ? outputFormat : extension;
    pending = { kind, name: outputName, format, formulaRevision };
    display(kind === 'print' ? 'Preparing print preview…' : kind === 'download' ? 'Preparing export…' : 'Saving…');
    setBusy();
    const reuse = kind === 'download' && Boolean(previous?.officeBlob);
    port.postMessage(format === extension ? { kind: 'save', commit, reuse, revision: savedRevision } : { kind: 'convert', format, commit });
  }
  async function onSaved(data) {
    const operation = pending;
    if (!operation) return;
    if (data.text !== undefined) { excerpt = data.text; sheetPreview = data.sheetPreview; }
    let blob,outputExtension=operation.format,rangeChart=false;
    if (['png-zip','svg-zip'].includes(operation.format)) {
      operation.pages ??= new Map();
      operation.totalBytes=(operation.totalBytes || 0)+data.bytes.byteLength;
      if(operation.totalBytes>128*1024*1024)throw Error('The page images exceed 128 MB. Export individual pages instead.');
      if(data.pageIndex!==operation.pages.size)throw Error('The page order changed during export. Try again.');
      const number=String(data.pageIndex+1).padStart(String(data.pageCount).length,'0');
      operation.pages.set((file.type==='Slide'?'Slide ':'Page ')+number+'.'+operation.format.slice(0,3),new Uint8Array(data.bytes));
      if(operation.pages.size<data.pageCount){
        display('Exporting page '+(operation.pages.size+1)+' of '+data.pageCount+'…');
        port.postMessage({kind:'convert',format:operation.format,pageIndex:operation.pages.size,snapshotRevision:data.revision});
        return;
      }
      blob=writeStoredZip(Object.fromEntries(operation.pages),'application/zip');
      outputExtension='zip';
    } else {
      blob = data.kind === 'unchanged' ? await savedOfficeBlob(previous) : new Blob([data.bytes], { type: ({png:'image/png',jpg:'image/jpeg',svg:'image/svg+xml',pdf:'application/pdf'})[operation.format] || 'application/octet-stream' });
      if(data.kind!=='unchanged' && operation.format==='xlsx' && (data.hasLookupFallbacks || extension==='ods')){
        blob=await rewriteExcelLookups(blob);
      }
      if(operation.format==='xlsx' && (data.kind==='unchanged' || data.pivotCharts?.length)){
        blob=await workbookPivotCharts(blob,data.pivotCharts,operation.name+'.xlsx',undefined,()=>{rangeChart=true;});
      }
      if(operation.format==='xlsx' && data.highlights?.length)blob=await restoreDrawingHighlights(blob,data.highlights);
      if(importedStructureLock && data.kind!=='unchanged' && operation.format==='xlsx') {
        blob=await restoreWorkbookStructureLock(blob,importedStructureLock);
      }
    }
    if (operation.kind === 'print') {
      showOfficePrintPreview(blob,operation.name);
    } else if (operation.kind === 'download') {
      downloadFile(operation.name + '.' + outputExtension, blob.type, blob);
    } else {
      const next = await commitOfficeBlob({ ...readFile(), name: operation.name }, previous, blob);
      file = previous = next;
      sourceRead=Promise.resolve(blob);
      isNew = false;
      savedRevision = data.revision;
      savedFormulaRevision = operation.formulaRevision;
      if (operation.kind === 'new-window') offerOfficeWindow(file);
    }
    pending = undefined;
    insertionWaiter?.();
    if(operation.kind==='download' && rangeChart)display('Exported. Excel opens scatter, bubble and stock charts as standard charts.');
    else display(dirty() || isNew ? 'Unsaved changes' : 'Saved');
    setBusy();
    if (leaving) {
      checkBeforeClose();
      return;
    }
    scheduleSave();
    if (queuedFileAction) {
      const action = queuedFileAction;
      queuedFileAction = undefined;
      fileAction(action);
    }
  }
  form.onsubmit = event => { event.preventDefault(); request('save'); };
  download.onclick = () => request('download');
  async function packageEditor(action){
    if(action==='timeline' && extension!=='pptx'){workspaceAlert('Save a PPTX copy to edit its animation timeline.');return;}
    const sourceFrame=frame;
    try{
      frame.inert=true;
      const current=dirty() || !previous?.officeBlob?await saveForInsertion():previous;
      if(disposed || frame!==sourceFrame)return;
      if(action==='timeline')await slideTimelineDialog(current);
      else if(current.sheetQuery)sheetQueryDialog(current,true);
      else sheetQueryDialog(undefined,true,current);
      const dialog=$('file-action-dialog');
      if(dialog.open)afterWorkspaceDialogClose(dialog,()=>{
        const saved=files.find(f=>f.id===current.id);
        if(!disposed && frame===sourceFrame && saved && saved.officeBlob!==current.officeBlob){file=previous=saved;sourceRead=undefined;ready=false;revision=savedRevision=formulaRevision=savedFormulaRevision=0;cellEditing=formulaEditing=false;startFrame();}
      });
    }catch(error){workspaceAlert(error.message);}finally{if(!disposed && frame===sourceFrame)sourceFrame.inert=false;}
  }
  function fileAction(action) {
    if(action==='timeline' || action==='power-query')return packageEditor(action);
    if (action === 'new-window' || action === 'print') {
      if (pending) { queuedFileAction = action; return; }
      return request(action);
    }
    if (action === 'save') return request('save');
    if (action === 'close') return closeEditor();
    if (action === 'pdf') return request('download', name.value.trim(), 'pdf');
    const dialog = document.createElement('dialog');
    dialog.className = 'office-file-dialog';
    const content = element('form');
    content.method = 'dialog';
    const heading = element('h2', {open: 'Open file', picture: 'Insert image', 'save-as': 'Download a copy'}[action]);
    content.append(heading);
    const cancel = button('Cancel', () => dialog.close());
    if (action === 'save-as') {
      const filename = field('File name', 'input', name.value.trim(), content);
      filename.required = true;
      filename.pattern = '.*\\S.*';
      const formats = formatPicker.cloneNode(true);
      formats.value = formatPicker.value;
      const label = element('label', 'File format');
      label.append(formats);
      const submit = element('button', 'Download');
      submit.type = 'submit';
      content.append(label, submit, cancel);
      content.onsubmit = () => request('download', filename.value.trim(), formats.value);
    } else {
      if(action==='open')content.append(button('Open Synchronous file',()=>{dialog.close();chooseSynchronousFile();}));
      content.append(button(action === 'open' ? 'Choose Office file' : 'Choose image', () => {
        dialog.close();
        if (action === 'open') importOfficeFile();
        else frame.contentWindow.chooseOfficePicture();
      }), cancel);
    }
    dialog.append(content);
    document.body.append(dialog);
    dialog.addEventListener('close', () => dialog.remove(), { once: true });
    dialog.showModal();
  }
  name.addEventListener('input', () => { display('Unsaved changes'); scheduleSave(); });
  function connectFrame() {
    if(disposed || connected) return;
    connected=true;
    frame.contentWindow.postMessage('office-connect',location.origin,[channel.port2]);
  }
  function frameListening(event) {
    if(event.origin===location.origin && event.source===frame.contentWindow && event.data==='office-frame-listening') connectFrame();
  }
  window.addEventListener('message',frameListening);
  function stopFrame() {
    clearTimeout(startTimer);
    port?.close();
    channel?.port2.close();
    try { frame?.contentWindow?.releaseOfficeEngine?.(); }
    catch(error){console.warn('Office shutdown',error.message);}
    finally { frame?.remove(); }
  }
  function startFrame() {
    if(disposed || ready)return;
    stopFrame();startupFailed=false;
    const target=officeTarget(file,Boolean(isNew && blank && !file.officeBlob));
    const safeToReuse=!drawingSource && !csv && canPrepareOfficeFile(file) && (!isNew || target.blank);
    const warm=(safeToReuse && preparedOfficeEngine(target)) ||
      [...idleOfficeEngines].find(engine=>!engine.opening && !engine.snapshot);
    const cached=warm?.snapshot || warm?.opening;
    // Give foreground startup the CPU and memory of any unrelated speculative import.
    for (const idle of idleOfficeEngines) {
      if (idle!==warm && (!idle.snapshot || (!warm && idleOfficeEngines.size>=officePreloadLimit))) idle.discard();
    }
    const prepared=safeToReuse && sameOfficeTarget(warm?.prepared?.target,target) ? warm.prepared : undefined;
    if (prepared) sourceRead=prepared.source;
    warm?.release();
    connected=warm?.connected || false;
    channel=warm?.channel || new MessageChannel();
    port=channel.port1;
    port.onmessage=receiveOfficeMessage;
    frame=warm?.frame || element('iframe');
    frame.className='office-frame';
    frame.removeAttribute('aria-hidden');
    frame.title=officeNames[file.type]+' editor';
    if (!warm) configureOfficeFrame(frame);
    frame.dataset.opening='';
    frame.inert=true;
    if (!warm) frame.src='office/frame.html';
    // File preparation and native startup are independent, including on a direct or touch open.
    if (!warm?.opening && !warm?.snapshot) {
      stagedPayload=prepareCurrentFile(port,prepared);
      stagedPayload.catch(()=>{}); // The active port reports the error when it requests the file.
    } else stagedPayload=undefined;
    notice.textContent='Opening '+file.type.toLowerCase()+'…';
    notice.hidden=false;
    surface.setAttribute('aria-busy','true');
    if (!warm) $('editor').after(frame);
    if (warm?.snapshot) {
      ready=true;
      revision=savedRevision=cached.revision;
      importedStructureLock=cached.structureLock;
      showNative();display(isNew ? 'Unsaved' : 'Saved');port.postMessage({kind:'context'});
      return;
    }
    const sourcePort=port;
    if (warm?.opening) importedStructureLock=cached.structureLock;
    else if (warm?.started) queueMicrotask(()=>receiveOfficeMessage({data:{kind:'started'},currentTarget:sourcePort}));
    status.textContent='';
    submit.title='Save';
    setBusy();
    // Allow a slow cold download to finish. Offer a retry without replacing it.
    startTimer=setTimeout(()=>fail('Office is taking longer to load. You can wait here or retry.'),90000);
  }
  async function receiveOfficeMessage(event) {
    const {data,currentTarget:sourcePort}=event;
    if(disposed || sourcePort!==port)return;
    try {
      switch (data.kind) {
        case 'workspace-search':
          workspaceSearch.open(frame.contentDocument.activeElement);
          break;
        case 'presentation-audio': {
          if(file.type!=='Slide')break;
          const tracks=await presentationAudioTracks(data.package).catch(()=>[]);
          if(!disposed && port===sourcePort)port.postMessage({kind:'presentation-audio',show:data.show,tracks});
          break;
        }
        case 'started': {
          const payload=await stagedPayload;
          if(disposed || sourcePort!==port)return;
          const {message,structureLock}=payload;
          stagedPayload=undefined;
          importedStructureLock=structureLock;
          const bytes=message.bytes;
          const starter=!file.officeBlob && !drawingSource && !csv && (!bytes || bytes.byteLength<=262144);
          port.postMessage(message,bytes ? [bytes] : []);
          clearTimeout(startTimer);
          // For a new or starter file the full engine is now loaded and the
          // user has no editable canvas yet. Recover once from a silent hang.
          // Let imported and previously saved documents take as long as needed.
          startTimer=setTimeout(()=>{
            if(disposed || ready || sourcePort!==port)return;
            if(starter && !recoveredStartup){
              recoveredStartup=true;
              startFrame();
            }else fail('Office is taking longer to open this file. You can wait here or retry.');
          },starter?45000:90000);
          break;
        }
        case 'ready':
          if(!data.preserveStructureLock)importedStructureLock=undefined;
          clearTimeout(startTimer);
          ready = true;
          showNative();
          display(isNew || dirty() ? 'Unsaved' : 'Saved');
          setBusy();
          scheduleSave();
          if (drawingSource) request('save');
          if(refreshView){port.postMessage({kind:'restore-query-view',view:refreshView});if(refreshView.focused)frame.focus();refreshView=undefined;}
          port.postMessage({ kind: 'context' });
          break;
        case 'formula-edit':
        case 'cell-edit':
          if (data.kind === 'formula-edit') {
            formulaEditing = data.active;
            // A blur can queue a cell entry just before Back, before the model reports it.
            if (data.changed) formulaRevision++;
          } else cellEditing = data.active;
          if (!pending) display(dirty() ? 'Unsaved changes' : 'Saved');
          scheduleSave();
          break;
        case 'changed':
          revision = data.revision;
          if (!pending) display('Unsaved changes');
          scheduleSave();
          break;
        case 'context':
          excerpt = data.text;
          sheetPreview = data.sheetPreview;
          contextWaiter?.finish();
          refreshAssistantContext();
          break;
        case 'save-request': request('save'); break;
        case 'edit-state':
          if(data.check===closeCheck) await checkEdits(data.modified || data.revision !== savedRevision);
          break;
        case 'file-action': fileAction(data.action); break;
        case 'unchanged':
        case 'saved':
        case 'converted': await onSaved(data); break;
        case 'error': fail(data.message); break;
      }
    } catch (error) { if(!disposed && sourcePort===port)fail(error.message || 'This file could not be saved on this browser.'); }
  }
  // Transfer the port only after this particular iframe has installed its listener.
  // A load event can also belong to the iframe's initial empty document.
  surface.append(notice);
  startFrame();
  return {
    type:file.type, trigger, form, readFile, dirty, prepareQueryRefresh, isNew: () => isNew,
    assistantBase(current) {
      if(isNew || pending || leaving || name.value.trim()!==file.name)throw Error('Finish saving the file before changing its details.');
      if(JSON.stringify(previous)!==JSON.stringify(current))throw Error('Reopen the latest version of this file before changing it.');
      return current;
    },
    acceptAssistantFile(updated) {
      file=previous=updated;name.value=updated.name;
    },
    busy: () => Boolean(pending),
    requestContext, readChartWorksheet, scheduleSave, saveForInsertion,
    readScoutSelection, applyScoutSelection,
    async buildScoutPivot(plan){
      if(disposed || leaving || !ready || cellEditing || formulaEditing || insertionWaiter)throw Error('Finish the current edit or save before building pivot charts.');
      if(pending)await waitForOfficeSave();
      const result=await scoutSelectionRequest('scout-pivot',crypto.randomUUID(),plan);
      const saved=await saveForInsertion();
      if(plan.download){
        const finished=waitForOfficeSave();
        request('download',saved.name,'xlsx');await finished;
      }
      return {file:saved,result};
    },
    saveBeforeLeave() {
      if (!ready) return;
      if (!name.validity.valid) return;
      clearTimeout(autosaveTimer);
      frame.inert = true;
      name.readOnly = true;
      return new Promise((resolve,reject) => {
        leaving = {resolve,reject};
        if (!pending) checkBeforeClose();
      });
    },
    dispose() {
      actions.remove();
      disposed = true;insertionWaiter?.(Error('The editor closed before saving.'));
      chartReads.abort(Error('The worksheet closed before the chart data was read.'));
      window.removeEventListener('message',frameListening);
      contextWaiter?.finish();
      clearTimeout(startTimer);
      clearTimeout(autosaveTimer);
      if (closedClean && !startupFailed && ready && !isNew && file.officeBlob && frame.isConnected &&
          !file.sharedDocument && !existingSharedId(file) && !sharedEditingSessions.has(file.id)) {
        frame.inert=true;
        frame.className='office-idle-engine';
        frame.setAttribute('aria-hidden','true');
        const idle={frame,channel,connected:true,snapshot:{...officeTarget(file),
          revision:savedRevision,structureLock:importedStructureLock}};
        channel.port1.onmessage=({data})=>{
          if (['changed','error','formula-edit','cell-edit'].includes(data.kind)) idle.discard();
        };
        retainOfficeEngine(idle);
      } else stopFrame();
    }
  };
}

function transferLocalOfficeFile(file) {
  const origin = 'http://127.0.0.1:8080';
  const token = crypto.randomUUID();
  const blob = nativeExport[file.type][3](file);
  const popup = openOfficeWindow(origin + '/office/transfer.html#' + token, '_blank');
  if (!popup) return workspaceAlert('Allow the local editor window to open, or use Export and import the file into the full workspace.');
  const timer = setTimeout(() => window.removeEventListener('message', ready), 45000);
  async function ready(event) {
    if (event.source !== popup || event.origin !== origin || event.data?.token !== token || event.data?.kind !== 'office-transfer-ready') return;
    clearTimeout(timer);
    window.removeEventListener('message', ready);
    let workspace = workspaceStorage.getItem('synchronous.standaloneId');
    if (!workspace) {
      workspace = crypto.randomUUID();
      try { workspaceStorage.setItem('synchronous.standaloneId', workspace); } catch {}
    }
    const input = new TextEncoder().encode(JSON.stringify([file.name,file.type,file.content]));
    const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', input));
    const sourceDigest = Array.from(digest, value => value.toString(16).padStart(2,'0')).join('');
    popup.postMessage({ token, blob, name: file.name, extension: nativeExport[file.type][1],
      sourceKey: workspace + '/' + file.id, sourceDigest }, origin);
  }
  window.addEventListener('message', ready);
}

async function openTransferredOfficeFile() {
  const token = /^#office-transfer=([0-9a-f-]{36})$/.exec(location.hash)?.[1];
  if (!token || !canRunOffice) return;
  const key = 'transfer-' + token;
  try {
    const offered = await officeStore('readonly', store => store.get(key));
    if (!offered) throw Error('The transferred file is no longer available.');
    const file = create(officeExtensions[offered.extension], offered.name);
    file.officeExtension = offered.extension;
    const existing = offered.sourceKey && files.find(item => !item.trash && item.officeSource === offered.sourceKey && item.officeSourceDigest === offered.sourceDigest);
    file.officeSource = offered.sourceKey;
    file.officeSourceDigest = offered.sourceDigest;
    const imported = existing || await commitOfficeBlob(file, undefined, offered.bytes ? new Blob([offered.bytes]) : offered.blob);
    history.replaceState(null, '', location.pathname);
    await officeStore('readwrite', store => store.delete(key));
    navigate(types[file.type][1]);
    openWorkspaceFile(imported);
  } catch (error) { workspaceAlert(error.message); }
}
