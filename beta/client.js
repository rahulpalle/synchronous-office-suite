// Active only on an authenticated hosted workspace. Account data stays out of browser-wide storage.
const betaNetwork=window.fetch.bind(window);
window.fetch=(input,options={})=>{
  const url=new URL(input instanceof Request?input.url:input,location.href);
  if(url.origin===location.origin && (/^\/(beta|api)\//.test(url.pathname))){
    const headers=new Headers(options.headers || (input instanceof Request?input.headers:undefined));
    headers.set('X-Workspace-Account',betaAccount.id);
    options={...options,headers};
  }
  return betaNetwork(input,options);
};
async function betaRequest(path,options) {
  const response=await fetch(path,options);
  if(!response.ok && response.status!==304){
    const {error}=await response.json().catch(()=>({}));
    if(response.status===401 || response.status===409 && error?.includes('different account')){
      document.body.hidden=true;
      location.replace('/beta/login?next='+encodeURIComponent(location.pathname+location.search));
    }
    throw Object.assign(new Error(error || 'Workspace server unavailable.'),{status:response.status});
  }
  return response;
}
const betaValues=new Map(Object.entries(betaAccount.values));
const betaPending=new Map();
let betaTask,betaTimer,betaStateTag,betaBlocked=false,betaEpoch=0,betaShared=[];
function betaStatus(message=''){
  const status=document.getElementById('workspace-sync-error');
  if(status.textContent!==message)status.textContent=message;
  status.hidden=!message;
}
function betaApply(data) {
  for(const k of new Set([...betaValues.keys(),...Object.keys(data)])){
    if(betaPending.has(k))continue;
    const old=betaValues.get(k) ?? null,next=data[k] ?? null;
    if(old===next)continue;
    if(next===null)betaValues.delete(k);else betaValues.set(k,next);
    window.dispatchEvent(new StorageEvent('storage',{key:k,oldValue:old,newValue:next}));
  }
}
function betaSet(key,after) {
  const before=betaValues.get(key) ?? null;
  if(before===after)return;
  const pending=betaPending.get(key);betaPending.set(key,{key,before:pending?pending.before:before,after});
  if(after===null)betaValues.delete(key);else betaValues.set(key,after);
  clearTimeout(betaTimer);
  betaTimer=setTimeout(()=>betaFlush().catch(()=>{}),150);
}
window.betaStore={getItem:key=>betaValues.get(key) ?? null,setItem:(key,v)=>betaSet(key,String(v)),removeItem:key=>betaSet(key,null)};
function betaFlush() {
  if(betaTask)return betaTask;
  if(betaBlocked)return Promise.reject(Error('Resolve the workspace conflict before continuing.'));
  betaTask=(async()=>{
    while(betaPending.size) {
      const batch=[...betaPending.values()];betaEpoch++;
      const response=await betaRequest('/beta/state',{method:'PATCH',headers:{'Content-Type':'application/json'},body:JSON.stringify(batch)});
      const data=await response.json();
      for(const item of batch){
        const pending=betaPending.get(item.key);
        if(pending===item)betaPending.delete(item.key);
        else if(pending){
          const canonical=data[item.key] ?? null;
          if(canonical!==item.after && item.after && canonical && pending.after && ['synchronous.files','synchronous.records'].includes(item.key)){
            pending.after=mergeWorkspaceState(item.key,item.after,pending.after,canonical);
            betaValues.set(item.key,pending.after);
            window.dispatchEvent(new StorageEvent('storage',{key:item.key,newValue:pending.after}));
          }
          pending.before=canonical;
        }
      }
      betaApply(data);
      betaStateTag=response.headers.get('ETag');
    }
    betaStatus();
  })().catch(e=>{betaBlocked=e.status===409;betaStatus(e.message);throw e;}).finally(()=>{betaTask=null;});
  return betaTask;
}
async function betaRefresh(){
  if(betaBlocked || betaTask)return;
  if(betaPending.size)return betaFlush();
  const seq=++betaEpoch;
  const response=await betaRequest('/beta/state',{headers:betaStateTag?{'If-None-Match':betaStateTag}:{}});
  if(response.status!==304){
    const data=await response.json();
    if(seq===betaEpoch && !betaPending.size){betaApply(data);betaStateTag=response.headers.get('ETag');}
  }
  const shared=await (await betaRequest('/beta/office/shared')).json();
  if(seq===betaEpoch && JSON.stringify(shared)!==JSON.stringify(betaShared)){betaShared=shared;render();}
  if(seq===betaEpoch)betaStatus();
}
window.addEventListener('pageshow',event=>{if(event.persisted)location.reload();});
window.addEventListener('beforeunload',e=>{if(betaPending.size && !document.body.hidden)e.preventDefault();});
function betaInviteEditors(id,saveBeforeRemoval) {
  const dialog=$('file-action-dialog'),area=$('file-action-body');$('file-action-title').textContent='Document editors';
  const form=element('form'),input=field('Beta account email','input','',form);input.type='email';input.required=true;
  const add=element('button','Grant edit access');add.type='submit';const list=element('div'),status=element('p');
  status.setAttribute('role','status');form.append(add);
  const address=field('Document link','input',location.origin+'/?edit='+id,area);address.readOnly=true;const label=address.parentElement;
  area.replaceChildren(label,form,list,status);dialog.showModal();
  const path='/beta/office/'+id+'/editors';
  input.parentElement.after(element('p','Removing an editor saves this document and restarts its live session.'));
  async function refresh(){
    const records=await (await betaRequest(path)).json();
    list.replaceChildren(...records.map(({email})=>{
      const row=element('div','', 'file-details');row.append(element('span',email),button('Remove '+email,async()=>{
        try{await saveBeforeRemoval();await betaRequest(path,{method:'DELETE',body:JSON.stringify({email})});await refresh();status.textContent='Access removed. Remaining editors will reconnect to the saved revision.';}catch(e){status.textContent=e.message;}
      }));return row;
    }));
  }
  form.onsubmit=async e=>{
    e.preventDefault();add.disabled=true;
    try{await betaRequest(path,{method:'POST',body:JSON.stringify({email:input.value})});input.value='';await refresh();status.textContent='Edit access granted. You can share the document link.';}catch(e){status.textContent=e.message;}finally{add.disabled=false;}
  };
  refresh().catch(e=>status.textContent=e.message);
}
function mountHostedOffice(file,isNew,options) {
  const {surface,form,actions,name,status,submit,download,insertChart,trigger,csv,drawingSource}=options;
  let contextTask,contextData={},contextVersion,saveWaiter,room,connectTimer,checking=false;
  let closed=false,docId=file.sharedDocument,loaded=false,changed=false;
  const frame=element('iframe','','office-frame');frame.title=file.type+' collaborative editor';frame.name='live-'+crypto.randomUUID();frame.allow='fullscreen; clipboard-read; clipboard-write';
  frame.dataset.opening = '';
  surface.className='office-surface';surface.append(frame);
  const notice=element('div','','office-notice');notice.setAttribute('role','status');notice.hidden=true;surface.append(notice);
  const pencil=file.type==='Drawing' ? ribbonTool('Pencil','drawing',()=>{
    if(!loaded)return;
    signal('Workspace_Pencil_Toggle');
    frame.focus();
  }) : null;
  if(pencil){pencil.hidden=true;pencil.setAttribute('aria-pressed','false');actions.prepend(pencil);}
  function setFileActionsDisabled(value){
    submit.disabled=download.disabled=value;
    if(insertChart)insertChart.disabled=value;
    if(pencil)pencil.disabled=value;
  }
  actions.classList.add('native-file-actions');status.className='office-status';setFileActionsDisabled(true);
  actions.querySelector('[aria-label="Share saved version"]')?.remove();
  const invite=ribbonTool('Manage document editors','link',()=>betaInviteEditors(docId,saveEditor));invite.hidden=true;actions.prepend(invite);document.querySelector('.top-actions').before(actions);
  const signal=(MessageId,Values={})=>frame.contentWindow?.postMessage(JSON.stringify({MessageId,SendTime:Date.now(),Values}),betaAccount.editorOrigin);
  let scoutWaiter;
  function scoutRequest(command,id,replacement,abortSignal){
    if(!loaded || closed)throw Error('Wait for the collaborative editor to finish opening.');
    if(scoutWaiter)throw Error('Wait for the current selection operation to finish.');
    abortSignal?.throwIfAborted();
    const request=crypto.randomUUID();
    return new Promise((resolve,reject)=>{
      const finish=(error,values)=>{
        clearTimeout(timer);
        abortSignal?.removeEventListener('abort',abort);
        scoutWaiter=undefined;
        if(error)reject(error);else resolve(values);
      };
      const abort=()=>finish(abortSignal.reason);
      const timer=setTimeout(()=>finish(Error('The collaborative editor did not confirm the selection operation.')),command==='Workspace_ScoutRead'?8000:45000);
      scoutWaiter={request,finish};
      abortSignal?.addEventListener('abort',abort,{once:true});
      signal(command,{id,request,replacement});
    });
  }
  async function readScoutSelection(abortSignal){
    const id=crypto.randomUUID();
    const {selection}=await scoutRequest('Workspace_ScoutRead',id,undefined,abortSignal);
    if(!selection)throw Error('The collaborative editor did not return a selection.');
    return {...selection,id,room};
  }
  async function applyScoutSelection(selection,replacement){
    if(selection.room!==room)throw Error('The collaborative session changed. Select the content again and retry.');
    const {applied}=await scoutRequest('Workspace_ScoutApply',selection.id,replacement);
    if(!applied)throw Error('The collaborative editor did not confirm the edit.');
    try{await saveEditor();}
    catch(error){throw Error('The edit is in the open file, but storage did not confirm it. Save it from the editor. '+error.message);}
  }
  let compact = false;
  function updateEditorWidth() {
    const next = frame.clientWidth > 0 && frame.clientWidth <= 700;
    if (loaded && next && !compact) signal('Workspace_CompactEditor');
    compact = loaded && next;
  }
  const widthObserver = new ResizeObserver(updateEditorWidth);
  widthObserver.observe(frame);
  async function downloadLatest() {
    const bytes=await (await betaRequest('/beta/office/'+docId+'/file')).blob();
    downloadFile(name.value+'.'+(file.officeExtension || officeDefaults[file.type]),bytes.type,bytes);
  }
  function saveEditor(){
    if(!loaded)return Promise.reject(Error('Wait for the document to finish opening.'));
    if(saveWaiter)return saveWaiter.promise;
    let resolve,reject;
    const promise=new Promise((done,fail)=>{resolve=done;reject=fail;});
    const receipt=crypto.randomUUID();
    const timeout=setTimeout(()=>{saveWaiter=undefined;reject(Error('Workspace storage has not confirmed this save. Try again.'));},35000);
    saveWaiter={promise,receipt,finish(ok){clearTimeout(timeout);saveWaiter=undefined;if(ok)resolve();else reject(Error('The editor could not save this revision.'));}};
    status.textContent='Saving to workspace…';
    // Finish the active cell edit on the same editor queue before requesting a save.
    if(file.type==='Sheet') signal('Send_UNO_Command',{Command:'.uno:AcceptFormula'});
    if(pencil && !pencil.hidden)signal('Workspace_Pencil_Flush',{receipt});
    else sendSave(receipt);
    return promise;
  }
  function sendSave(receipt){
    signal('Action_Save',{Notify:true,DontSaveIfUnmodified:file.type!=='Sheet',ExtendedData:receipt});
  }
  async function confirmSave(waiter){
    // Collabora may acknowledge its own save before the WOPI upload reaches this server.
    if(waiter.confirming)return;
    waiter.confirming=true;
    try{
      while(waiter===saveWaiter && !closed){
        const response=await betaRequest('/beta/office/'+docId+'/info?save='+waiter.receipt);
        const info=await response.json();
        if(waiter!==saveWaiter)return;
        if(info.committed){status.textContent='Saved to workspace';waiter.finish(true);return;}
        if(info.room!==room)break;
        await new Promise(done=>setTimeout(done,250));
      }
    }catch{}
    if(waiter===saveWaiter)waiter.finish(false);
  }
  function requestContext(){
    if(!loaded || closed)return Promise.resolve();
    if(contextTask)return contextTask;
    contextTask=(async()=>{
      if(changed)await saveEditor();
      const info=await (await betaRequest('/beta/office/'+docId+'/info')).json();
      if(closed || contextVersion===info.version)return;
      const response=await betaRequest('/beta/office/'+docId+'/file');
      const context=await officeContext(await response.blob(),file.type);
      if(!closed){contextData=context;contextVersion=info.version;refreshAssistantContext();}
    })().finally(()=>{contextTask=undefined;});
    return contextTask;
  }
  function message(e) {
    if(e.source!==frame.contentWindow || e.origin!==betaAccount.editorOrigin)return;
    let m;try{m=typeof e.data==='string'?JSON.parse(e.data):e.data;}catch{return;}
    if(m?.MessageId==='UI_WorkspaceScoutResult' && scoutWaiter && m.Values?.request===scoutWaiter.request){
      scoutWaiter.finish(m.Values.error && Error(m.Values.error),m.Values);
      return;
    }
    if(m?.MessageId==='UI_WorkspacePencil' && pencil && loaded){
      pencil.hidden=false;pencil.setAttribute('aria-pressed',String(m.Values?.active===true));
      if(m.Values?.error)status.textContent=m.Values.error;
      return;
    }
    if(m?.MessageId==='UI_WorkspacePencilFlushed' && saveWaiter && m.Values?.receipt===saveWaiter.receipt){
      if(m.Values.error){saveWaiter.finish(false);status.textContent=m.Values.error;}
      else sendSave(m.Values.receipt);
      return;
    }
    if(m?.MessageId==='UI_WorkspaceSheetEquation' && loaded && !closed && file.type==='Sheet') {
      if ((file.officeExtension || 'xlsx')==='ods') signal('Send_UNO_Command',{Command:'.uno:InsertObjectStarMath'});
      else composeSheetEquation(bytes=>{
        if(closed || !loaded)return;
        frame.contentWindow.postMessage({MessageId:'Action_Paste',Values:{Mimetype:'image/png',Data:bytes}},betaAccount.editorOrigin,[bytes]);
        frame.focus();
      });
      return;
    }
    if(m?.MessageId==='App_LoadingStatus'){
      signal('Host_PostmessageReady');
      if(m.Values?.Status==='Document_Loaded'){
        // The office engine sets its initial page color after reading the file.
        const scheme={Doc:'Synchronous Writer',Slide:'Synchronous Slides',Drawing:'Synchronous Slides',Sheet:'Synchronous Grid'}[file.type];
        if(!loaded && scheme && betaAccount.writerPageTheme){
          signal('Send_UNO_Command',{Command:'.uno:ChangeTheme',Args:{NewTheme:{type:'string',value:scheme}}});
        }
        clearTimeout(connectTimer);loaded=true;delete frame.dataset.opening;notice.hidden=true;setFileActionsDisabled(false);status.textContent='Live document';
        frame.inert=false;surface.removeAttribute('aria-busy');
        updateEditorWidth();
        if(pencil)signal('Workspace_Pencil_Query');
      }
    }else if(m?.MessageId==='Doc_ModifiedStatus'){changed=m.Values?.Modified===true || m.Values?.Modified==='true';status.textContent=changed?'Editing…':'Live document';}
    else if(m?.MessageId==='Action_Save_Resp'){
      if(!saveWaiter)return;
      if(m.Values?.result==='unmodified'){changed=false;status.textContent='Saved to workspace';saveWaiter.finish(true);}
      else if(m.Values?.success===true)confirmSave(saveWaiter);
      else {status.textContent='Save failed';saveWaiter.finish(false);}
      betaRefresh().catch(e=>betaStatus(e.message));
    }
  }
  window.addEventListener('message',message);
  form.onsubmit=e=>{e.preventDefault();if(loaded)saveEditor().catch(e=>status.textContent=e.message);};
  download.onclick=()=>{if(loaded)saveEditor().then(downloadLatest).catch(e=>status.textContent=e.message);};
  name.onchange=async()=>{
    if(file.sharedDocument || !name.reportValidity())return;
    const latest=files.find(f=>f.id===file.id);
    if(latest && save(files.map(f=>f.id===file.id?{...f,name:name.value.trim(),updated:Date.now()}:f)))await betaFlush().catch(e=>status.textContent=e.message);
  };
  const current=()=>files.find(f=>f.id===file.id) || file;
  async function open(){
    if(!docId){
      if(!file.officeBlob){
        if(csv)file={...file,content:parseCSV(await csv.text())};
        let data;
        if(drawingSource){
          const kind=drawingSource.name.split('.').at(-1).toLowerCase();
          data=await (await betaRequest('/beta/convert/'+kind,{method:'POST',body:drawingSource})).blob();
        }else data=nativeExport[file.type][3](file);
        if(closed)return;
        file=await commitOfficeBlob({...file,officeExtension:officeDefaults[file.type]},isNew?undefined:current(),data);
      }
      await betaFlush();if(closed)return;
      const d=await (await betaRequest('/beta/office/open',{method:'POST',body:JSON.stringify({local:file.id})})).json();docId=d.id;
    }
    const s=await (await betaRequest('/beta/office/'+docId+'/session',{method:'POST'})).json();if(closed)return;
    room=s.room;invite.hidden=!s.owner;name.readOnly=!s.owner || !!file.sharedDocument;
    const launch=element('form');launch.method='POST';launch.target=frame.name;launch.action=s.url;
    const settings={access_token:s.token,access_token_ttl:s.expires,ui_theme:'dark',ui_defaults:'UIMode=tabbed;UITheme=dark;SavedUIState=false'};
    settings.css_variables = '--color-background-document=#000000;--color-canvas=' +
      (s.type === 'Doc' ? '#101010;' : '#000000;');
    if (s.type === 'Doc') settings.ui_defaults += ';TextSidebar=false';
    if (frame.clientWidth <= 700) settings.ui_defaults += ';SpreadsheetSidebar=false;PresentationSidebar=false;DrawingSidebar=false';
    for(const [k,v] of Object.entries(settings)){
      const input=element('input');input.type='hidden';input.name=k;input.value=v;launch.append(input);
    }
    document.body.append(launch);launch.submit();launch.remove();
  }
  function connectionIssue(message){
    if(loaded || closed)return;
    clearTimeout(connectTimer);surface.removeAttribute('aria-busy');notice.hidden=false;status.textContent='Could not open file';
    notice.replaceChildren(element('span',message),button('Retry connection',connect));
  }
  function connect(){
    scoutWaiter?.finish(Error('The collaborative editor reconnected. Select the content again.'));
    compact=false;
    frame.dataset.opening = '';
    frame.inert=true;
    if(pencil){pencil.hidden=true;pencil.setAttribute('aria-pressed','false');}
    clearTimeout(connectTimer);notice.textContent='Loading...';notice.hidden=false;status.textContent='';
    surface.setAttribute('aria-busy','true');
    connectTimer=setTimeout(()=>connectionIssue('The editor has not connected. Check your connection and try again.'),60000);
    open().catch(error=>connectionIssue(error.message));
  }
  connect();
  const accessCheck=setInterval(async()=>{
    if(closed || !loaded || checking)return;
    checking=true;
    try{
      const info=await (await betaRequest('/beta/office/'+docId+'/info')).json();
      if(closed || info.room===room)return;
      loaded=false;changed=false;saveWaiter?.finish(false);contextData={};contextVersion=undefined;
      setFileActionsDisabled(true);
      connect();
    }catch(error){
      if(!closed && error.status===404){
        loaded=false;changed=false;saveWaiter?.finish(false);contextData={};
        scoutWaiter?.finish(Error('Your access to this document has ended.'));
        frame.remove();invite.hidden=true;setFileActionsDisabled(true);
        notice.hidden=false;notice.textContent='Your access to this document has ended.';status.textContent='Access removed';
      }
    }finally{checking=false;}
  },4000);
  function saveBeforeLeave(){
    if(!loaded)return;
    frame.inert=true;status.textContent='Saving to workspace…';
    return saveEditor().catch(error=>{frame.inert=false;status.textContent=error.message;throw error;});
  }
  return {type:file.type,trigger,form,readFile:()=>({...current(),...contextData}),requestContext,saveBeforeLeave,
    readScoutSelection,applyScoutSelection,
    assistantBase(latest) {
      if(!loaded || closed || file.sharedDocument || name.value.trim()!==latest.name)throw Error('Wait for the owned file to finish opening and saving its title.');
      return latest;
    },
    acceptAssistantFile(updated){file=updated;name.value=updated.name;},
    async saveForInsertion(){await saveEditor();const bytes=await (await betaRequest('/beta/office/'+docId+'/file')).blob();return {file:{...current(),name:name.value},bytes};},isNew:()=>false,dirty:()=>changed || Boolean(saveWaiter),dispose(){
    closed=true;widthObserver.disconnect();clearTimeout(connectTimer);clearInterval(accessCheck);window.removeEventListener('message',message);
    saveWaiter?.finish(false);
    scoutWaiter?.finish(Error('The collaborative editor closed.'));
    const address=new URL(location.href);if(address.searchParams.get('edit')===docId){address.searchParams.delete('edit');history.replaceState(null,'',address);}
    actions.remove();frame.remove();betaRefresh().catch(e=>betaStatus(e.message));
  }};
}
function betaOpenShared(item){openWorkspaceFile({...item,sharedDocument:item.id,officeExtension:item.officeExtension || officeDefaults[item.type],content:''});}
function betaLibraryFiles(kind) {
  return betaShared.filter(file => file.type === kind).map(file => ({ ...file, sharedDocument: file.id }));
}
document.addEventListener('DOMContentLoaded',async()=>{
  const signOutButton=$('settings-sign-out'),signOutStatus=$('settings-sign-out-status');
  async function signOut() {
    if(signOutButton.disabled)return;
    signOutButton.disabled=true;
    signOutStatus.textContent='Signing out…';
    try {await betaFlush();await betaRequest('/beta/logout',{method:'POST',signal:AbortSignal.timeout(10000)});location.replace('/beta/login');}
    catch(error){signOutStatus.textContent=error.message;signOutButton.disabled=false;}
  }
  signOutButton.hidden=false;
  signOutButton.onclick=()=>{if(closeEditor(signOut))signOut();};
  const password=$('settings-password'),passwordForm=$('settings-password-form');
  password.hidden=false;
  $('settings-security-title').hidden=false;
  const feedback=passwordForm.querySelector('[role=status]'),submit=passwordForm.querySelector('button');
  const clearPassword=()=>{passwordForm.reset();feedback.textContent='';};
  $('settings-dialog').addEventListener('close',clearPassword);
  passwordForm.onsubmit=event=>{
    event.preventDefault();
    async function change(){
      if(submit.disabled || !$('settings-dialog').open || !passwordForm.reportValidity())return;
      const fields=Object.fromEntries(new FormData(passwordForm));
      submit.disabled=true;feedback.textContent='Updating password…';
      try {
        await betaRequest('/beta/account/password',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(fields)});
        passwordForm.reset();feedback.textContent='Password updated. Other sessions have been signed out.';
        loadSettingsSessions();
      }catch(error){feedback.textContent=error.message;}
      finally{submit.disabled=false;}
    }
    if(!activeEditor || !officeDefaults[activeEditor.type] || closeEditor(change))change();
  };
  const open=new URLSearchParams(location.search).get('edit');
  try{
    await betaFlush();
    if(open && /^[a-f0-9-]{36}$/.test(open)){
      const item=await (await betaRequest('/beta/office/'+open+'/info')).json();
      navigate(types[item.type][1]);betaOpenShared(item);
    }
    await betaRefresh();
  }catch(e){betaStatus(e.message);if(open)workspaceAlert(e.message);}
  setInterval(()=>{if(!document.hidden)betaRefresh().catch(e=>betaStatus(e.message));},4000);
});
