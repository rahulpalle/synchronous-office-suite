// A length-prefixed manifest keeps native office revisions as binary blobs. No provider credentials are archived.
const archiveMagic = 'SYNCOFF1';
const archiveHeaderSize = 8 + 4 + 32;
const archiveMaxManifest = 16 * 1024 * 1024;
const archiveMaxBytes = 1024 * 1024 * 1024;
async function archiveHash(blob) {
  return new Uint8Array(await crypto.subtle.digest('SHA-256', await blob.arrayBuffer()));
}
const archiveHex = bytes => Array.from(bytes,b=>b.toString(16).padStart(2,'0')).join('');
function archiveCheck(value, message='This backup contains invalid workspace data.') {
  if (!value) throw Error(message);
}
async function makeWorkspaceBackup() {
  const stored=JSON.parse(workspaceStorage.getItem('synchronous.files') || 'null') || files;
  const records=JSON.parse(workspaceStorage.getItem(recordsKey) || '[]');
  const manifest={id:crypto.randomUUID(),created:new Date().toISOString(),files:stored,records,
    apps:[...addedPlugins],brandKits:slideBrands(),blobs:[]};
  return encodeWorkspaceArchive(manifest);
}
async function encodeWorkspaceArchive(manifest, currentBlobs=new Map()) {
  const blobs=[];
  let total=0;
  for(const key of new Set(manifest.files.flatMap(officeBlobKeys))) {
    const blob=currentBlobs.get(key) || await readOfficeRevision(key);
    total+=blob.size;archiveCheck(total<=archiveMaxBytes,'This backup exceeds 1 GiB.');
    manifest.blobs.push({key,size:blob.size,hash:archiveHex(await archiveHash(blob))});blobs.push(blob);
  }
  const metadata=new Blob([JSON.stringify(manifest)]);
  archiveCheck(metadata.size<=archiveMaxManifest,'The workspace manifest exceeds 16 MiB.');
  const header=new Uint8Array(archiveHeaderSize);
  header.set(new TextEncoder().encode(archiveMagic));new DataView(header.buffer).setUint32(8,metadata.size);
  header.set(await archiveHash(metadata),12);
  return new Blob([header,metadata,...blobs],{type:'application/octet-stream'});
}
function validateArchive(manifest) {
  const str=v=>typeof v==='string', id=v=>str(v) && v.length>0 && v.length<=500;
  const records=(arr,valid)=>Array.isArray(arr) && arr.every(item=>item && id(item.id) && valid(item)) && new Set(arr.map(i=>i.id)).size===arr.length;
  const point=p=>Array.isArray(p) && p.length===2 && p.every(Number.isFinite);
  const strokes=v=>Array.isArray(v) && v.every(s=>s && Array.isArray(s.points || s) && (s.points || s).every(point));
  const rows=rr=>Array.isArray(rr) && rr.every(row=>Array.isArray(row) && row.every(v=>str(v) || v==null || typeof v==='number'));
  archiveCheck(manifest && /^[a-f\d-]{36}$/i.test(manifest.id) && Number.isFinite(Date.parse(manifest.created)));
  archiveCheck(records(manifest.files,f=>{
    if(!Object.hasOwn(types,f.type) || !str(f.name) || !Number.isFinite(f.updated)) return false;
    const v=f.content;
    if(f.officeBlob && (!id(f.officeBlob) || officeExtensions[f.officeExtension]!==f.type)) return false;
    if(f.meetingArchiveKey && (f.type!=='Note' || !id(f.meetingArchiveKey) || !/^[a-f0-9]{64}$/.test(f.meetingArchiveDigest))) return false;
    if(f.officeOriginal && !id(f.officeOriginal.key)) return false;
    if(f.officeVersions && (!Array.isArray(f.officeVersions) || f.officeVersions.some(x=>!x || !id(x.key)))) return false;
    if(f.officeVersionNames){
      const keys=new Set([f.officeBlob,f.officeOriginal?.key,...(f.officeVersions || []).map(v=>v.key)]);
      if(typeof f.officeVersionNames!=='object' || Array.isArray(f.officeVersionNames) ||
        !Object.entries(f.officeVersionNames).every(([key,label])=>keys.has(key) && str(label)))return false;
    }
    if(f.tasks && !records(f.tasks,t=>str(t.title) && projectStages.includes(t.status))) return false;
    if(isContainer(f)) return true;
    if(f.type==='Chat') {
      const linkedMessage=m=>m && str(m.text) && Array.isArray(m.links) && m.links.every(l=>l && id(l.id) && str(l.name));
      return Array.isArray(v) && v.every(m=>str(m) || linkedMessage(m)) && (!f.chatDraft || linkedMessage(f.chatDraft));
    }
    if(f.type==='Note') return str(v) && (!f.note?.labels || Array.isArray(f.note.labels) && f.note.labels.every(str)) &&
      (!f.note?.items || records(f.note.items,x=>str(x.text))) && (!f.note?.sketch || strokes(f.note.sketch)) &&
      (!f.note?.fileIds || Array.isArray(f.note.fileIds) && f.note.fileIds.every(id));
    if(f.type==='Doc') return str(v) || v && str(v.html);
    if(f.type==='Slide') return Array.isArray(v) && v.every(t=>Array.isArray(t) && str(t[0]) && str(t[1]));
    if(f.type==='Sheet') return rows(v) || Array.isArray(v?.worksheets) && v.worksheets.length && v.worksheets.every(sheet=>sheet && str(sheet.name) && rows(sheet.rows));
    if(f.type==='Chart') return validChartReport(v);
    if(f.type==='Drawing') return v==='' || strokes(v);
    if(f.type==='Form') return v && Array.isArray(v.questions) && v.questions.every(str) && (!v.fields || records(v.fields,q=>str(q.label) && str(q.type) && Array.isArray(q.options) && q.options.every(str) &&
      (!isFormGrid(q.type) || q.rows?.length>0 && q.rows.length<=50 && records(q.rows,row=>str(row.label))))) &&
      (!v.responses || Array.isArray(v.responses) && v.responses.every(r=>r && Number.isFinite(r.at) && Array.isArray(r.answers) && r.answers.every(a=>a && str(a.question) && (str(a.answer) || Array.isArray(a.answer) && a.answer.every(str)))));
    return false;
  }));
  archiveCheck(records(manifest.records,r=>['event','meeting','draft'].includes(r.type) && str(r.title) &&
    (r.type==='draft' || str(r.when) && Number.isFinite(calendarDate(r.when).getTime())) && (!r.guests || Array.isArray(r.guests) && r.guests.every(str))));
  archiveCheck(Array.isArray(manifest.apps) && manifest.apps.every(str));
  if(manifest.brandKits!==undefined){
    archiveCheck(records(manifest.brandKits,kit=>Boolean(normalizeBrand(kit)) && typeof kit.isDefault==='boolean') &&
      manifest.brandKits.filter(kit=>kit.isDefault).length<=1,'The backup contains invalid brand kits.');
  }
  archiveCheck(Array.isArray(manifest.blobs) && manifest.blobs.every(b=>b && id(b.key) && Number.isSafeInteger(b.size) && b.size>=0 && /^[0-9a-f]{64}$/.test(b.hash)));
  const keys=new Set(manifest.blobs.map(b=>b.key));
  archiveCheck(keys.size===manifest.blobs.length && manifest.files.flatMap(officeBlobKeys).every(k=>keys.has(k)));
}
async function inspectArchive(upload) {
  const header=new Uint8Array(await upload.slice(0,archiveHeaderSize).arrayBuffer());
  archiveCheck(header.length===archiveHeaderSize && new TextDecoder().decode(header.slice(0,8))===archiveMagic,'Choose a Synchronous workspace backup.');
  const size=new DataView(header.buffer).getUint32(8);
  archiveCheck(size<=archiveMaxManifest && upload.size<=archiveHeaderSize+archiveMaxManifest+archiveMaxBytes,'The backup exceeds the supported size.');
  const blob=upload.slice(archiveHeaderSize,archiveHeaderSize+size);
  archiveCheck(archiveHex(await archiveHash(blob))===archiveHex(header.slice(12)),'Backup metadata failed its integrity check.');
  const manifest=JSON.parse(await blob.text());validateArchive(manifest);
  let offset=archiveHeaderSize+size;
  const blocks=new Map();
  const named=new Set(manifest.files.flatMap(file=>Object.keys(file.officeVersionNames || {})));
  for(const entry of manifest.blobs) {
    const end=offset+entry.size;
    archiveCheck(end<=upload.size,'The backup is incomplete.');
    const part=upload.slice(offset,end);
    archiveCheck(archiveHex(await archiveHash(part))===entry.hash,'An office revision failed its integrity check.');
    // Two checkpoints can have identical bytes and different names.
    const key=named.has(entry.key)?'recovery-'+entry.hash+'-v'+blocks.size.toString(36):'recovery-'+entry.hash;
    blocks.set(entry.key,{blob:part,key});
    offset=end;
  }
  archiveCheck(offset===upload.size,'The backup length is incorrect.');
  return {manifest,blocks};
}

// A portable file carries the current editable revision. Access grants and provider
// connections belong to the workspace where the user chose to share the original.
function nativeFileRecord(file) {
  const record={id:file.id,name:file.name,type:file.type,content:file.content,updated:file.updated,parent:null};
  for(const key of ['officeBlob','officeExtension','documentBrand','documentPageColor','workbookBrand','slideBrand','officeTemplate','officeExcerpt','officeSheetPreview','meetingArchiveKey','meetingArchiveDigest']){
    if(file[key]!==undefined)record[key]=file[key];
  }
  if(file.type==='Chart')record.content={...file.content,source:{name:file.content.source?.name || 'Imported data'},refreshSeconds:0};
  if(file.type==='Note')record.note=portableNote(file.note);
  return record;
}
async function exportSynchronousFile(file,editorBytes) {
  try {
    const record=nativeFileRecord(file);
    const currentBlobs=new Map();
    if(file.responseSourceForm || editorBytes || file.sharedDocument){
      const blob=editorBytes || (file.sharedDocument ? await (await betaRequest('/beta/office/'+encodeURIComponent(file.sharedDocument)+'/file')).blob() :
        await buildResponseWorkbook(await linkedFormRows(file)));
      const key=crypto.randomUUID();
      record.officeBlob=key;record.officeExtension=file.officeExtension || officeDefaults[file.type];currentBlobs.set(key,blob);
      if(file.sharedDocument)record.content=create(file.type).content;
    }
    const archive=await encodeWorkspaceArchive({kind:'synchronous-file',version:1,id:crypto.randomUUID(),
      created:new Date().toISOString(),files:[record],records:[],apps:[],blobs:[]},currentBlobs);
    downloadFile(record.name+'.sync',archive.type,archive);
  } catch(e){await workspaceAlert(e.message);}
}
async function openSynchronousFile(upload,{parent=folder,open=true}={}) {
  const {manifest,blocks}=await inspectArchive(upload);
  archiveCheck(manifest.kind==='synchronous-file' && manifest.version===1 && manifest.files.length===1 &&
    roleFileTypes.has(manifest.files[0].type),'Choose an exported Synchronous file (.sync).');
  const source=nativeFileRecord(manifest.files[0]);
  const file={...source,id:crypto.randomUUID(),parent:parent || null,updated:Date.now(),starred:false};
  for(const key of ['officeBlob','meetingArchiveKey']){
    if(!source[key])continue;
    const block=blocks.get(source[key]);
    await writeOfficeRevision(block.key,block.blob);file[key]=block.key;
  }
  if(!save([...files,file]))throw Error('Could not store this file in the workspace.');
  if(window.betaAccount)await betaFlush();
  if(open)openWorkspaceFile(file);
  return file;
}
function chooseSynchronousFile(){
  const input=element('input');input.type='file';input.accept='.sync,.syncfile';
  input.onchange=()=>{if(input.files[0])openSynchronousFile(input.files[0]).catch(e=>workspaceAlert(e.message));};
  input.click();
}
async function restoreArchive({manifest:m,blocks}) {
  const prefix='recovered-'+m.id+'-', root=prefix+'folder';
  const ids=new Map(m.files.map((f,i)=>[f.id,prefix+'file-'+i]));
  const appointments=new Map(m.records.map((r,i)=>[r.id,prefix+'record-'+i]));
  const version=v=>({...v,key:blocks.get(v.key).key});
  const restored=m.files.map(f=>{
    const out={...f,id:ids.get(f.id),parent:ids.get(f.parent) || root};
    if(f.type==='Chat') {
      const remap=m=>({
        ...m,
        ...(m.scopeId?{scopeId:ids.get(m.scopeId) || m.scopeId}:{}),
        ...(m.sources?{sources:m.sources.map(s=>s.fileId?{...s,fileId:ids.get(s.fileId) || s.fileId}:s)}:{}),
        links:m.links.map(link=>({...link,id:(link.record?appointments:ids).get(link.id) || link.id}))
      });
      out.content=f.content.map(m=>typeof m==='string'?m:remap(m));
      if(f.chatDraft) out.chatDraft=remap(f.chatDraft);
    }
    if(f.type==='Chart') out.content=remapChartSource(f.content,ids);
    if(f.source) out.source={...f.source,id:ids.get(f.source.id) || f.source.id};
    if(f.note?.fileIds) out.note={...f.note,fileIds:f.note.fileIds.map(id=>ids.get(id)).filter(Boolean)};
    if(f.meetingId) out.meetingId=appointments.get(f.meetingId) || f.meetingId;
    if(f.responseSourceForm)out.responseSourceForm=ids.get(f.responseSourceForm) || f.responseSourceForm;
    if(f.tasks) out.tasks=f.tasks.map(t=>({...t,fileId:ids.get(t.fileId) || null}));
    if(f.trash) out.trash={...f.trash,root:ids.get(f.trash.root) || out.id};
    if(f.officeBlob) out.officeBlob=blocks.get(f.officeBlob).key;
    if(f.meetingArchiveKey) out.meetingArchiveKey=blocks.get(f.meetingArchiveKey).key;
    if(f.officeOriginal) out.officeOriginal=version(f.officeOriginal);
    if(f.officeVersions) out.officeVersions=f.officeVersions.map(version);
    if(f.officeVersionNames)out.officeVersionNames=Object.fromEntries(Object.entries(f.officeVersionNames).map(([key,label])=>[blocks.get(key).key,label]));
    return out;
  });
  restored.unshift({...create('Folder','Recovered workspace · '+m.created.slice(0,10)),id:root,parent:null});
  const schedule=m.records.map(r=>({...r,id:appointments.get(r.id),...(r.noteId?{noteId:ids.get(r.noteId)}:{})}));
  const action=async()=>{
    // Validate and stage all bytes before making their metadata visible.
    for(const {key,blob} of blocks.values()) await writeOfficeRevision(key,blob);
    const previousFiles=workspaceStorage.getItem('synchronous.files'), previousRecords=workspaceStorage.getItem(recordsKey);
    const beforeFiles=JSON.parse(previousFiles || '[]'),beforeRecords=JSON.parse(previousRecords || '[]');
    const existing=new Set(beforeFiles.map(f=>f.id)), scheduled=new Set(beforeRecords.map(r=>r.id));
    const newFiles=restored.filter(f=>!existing.has(f.id)),newRecords=schedule.filter(r=>!scheduled.has(r.id));
    const nextFiles=[...beforeFiles,...newFiles],nextRecords=[...beforeRecords,...newRecords];
    const apps=[...new Set([...(JSON.parse(workspaceStorage.getItem(pluginStorageKey) || '[]')),...m.apps])];
    const payloads=[['synchronous.files',JSON.stringify(nextFiles),previousFiles],[recordsKey,JSON.stringify(nextRecords),previousRecords],[pluginStorageKey,JSON.stringify(apps),workspaceStorage.getItem(pluginStorageKey)]];
    if(m.brandKits?.length){
      const kits=slideBrands(),known=new Set(kits.map(kit=>kit.id)),hasDefault=kits.some(kit=>kit.isDefault);
      const missing=m.brandKits.filter(kit=>!known.has(kit.id)).map(kit=>({
        ...normalizeBrand(kit),id:kit.id,isDefault:kit.isDefault && !hasDefault
      }));
      if(missing.length)payloads.push([slideBrandKey,JSON.stringify([...kits,...missing]),workspaceStorage.getItem(slideBrandKey)]);
    }
    const committed=[];
    try {
      for(const [key,value,previous] of payloads) {workspaceStorage.setItem(key,value);committed.push([key,previous]);}
    } catch(e) {
      for(const [key,previous] of committed.reverse()) previous===null?workspaceStorage.removeItem(key):workspaceStorage.setItem(key,previous);
      // Unreferenced staged bytes are safe to reuse on retry.
      throw Error('The browser could not store this workspace. Free storage and retry the same backup.');
    }
    files=nextFiles;workspaceRecords=nextRecords;addedPlugins=new Set(apps);render();
    return {files:newFiles.filter(f=>f.id!==root).length,records:newRecords.length,root};
  };
  return navigator.locks ? navigator.locks.request('synchronous.restore',action) : action();
}
function initializeRecovery() {
  const status=$('backup-status'),picker=$('backup-picker'),exporter=$('backup-export'),importer=$('backup-import'),restore=$('backup-confirm');
  let inspected;
  async function perform(fn) {
    restore.disabled=exporter.disabled=importer.disabled=true;
    try {await fn();} catch(e) {status.textContent=e.message;}
    finally {restore.disabled=exporter.disabled=importer.disabled=false;}
  }
  exporter.onclick=()=>perform(async()=>{
    if(activeEditor?.dirty()) throw Error('Save the open file before backing up the workspace.');
    status.textContent='Reading saved files and revisions…';
    const archive=await makeWorkspaceBackup();
    downloadFile('Synchronous-'+new Date().toISOString().slice(0,10)+'.syncbackup',archive.type,archive);
    status.textContent='Backup downloaded.';
  });
  importer.onclick=()=>picker.click();
  picker.onchange=()=>perform(async()=>{
    const upload=picker.files[0];picker.value='';inspected=null;restore.hidden=true;
    if(!upload) return;
    status.textContent='Checking the backup…';inspected=await inspectArchive(upload);
    const m=inspected.manifest;
    const kits=m.brandKits?.length?', '+m.brandKits.length+' brand kits':'';
    status.textContent=m.files.length+' files, '+m.records.length+' calendar, meeting and mail records, '+m.blobs.length+' office revisions'+kits+'. Files will be added in a recovered folder.';
    restore.hidden=false;
  });
  restore.onclick=()=>perform(async()=>{
    if(!inspected) return;
    const result=await restoreArchive(inspected);inspected=null;restore.hidden=true;
    renderSettingsMetrics();await loadSettingsStorage();
    status.textContent='Restored '+result.files+' files and '+result.records+' records.';
  });
  $('settings-dialog').addEventListener('close',()=>{inspected=null;restore.hidden=true;status.textContent='';});
}
