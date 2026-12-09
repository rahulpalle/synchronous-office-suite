const workspacePreferences={
  compact:['compact','false'], sidebarCollapsed:['settings-sidebar','false'], sidebarMotion:['settings-motion','system'],
  defaultFileView:['settings-view','auto'], assistantModel:['settings-model',':auto'],
  assistantContext:['settings-context','true'], assistantActions:['settings-actions','true'],
  assistantMemory:['settings-memory-enabled','false'], assistantEffort:['assistant-effort','1'],
  assistantEffortAuto:['assistant-effort-auto','true']
};
const workspacePreference=name=>workspaceStorage.getItem('synchronous.'+name) ?? workspacePreferences[name][1];
const assistantActionsEnabled=()=>workspacePreference('assistantActions')!=='false';
const assistantMemoryKey='synchronous.assistantInstructions';
const workspaceTitleKey='synchronous.workspaceTitle';
const displayNameKey='synchronous.displayName';
const workspaceTitle=()=>workspaceStorage.getItem(workspaceTitleKey) || 'Workspace';
const savedAssistantInstructions=()=>workspacePreference('assistantMemory')==='true' ? workspaceStorage.getItem(assistantMemoryKey) || '' : '';
let modelRequest=0,connectionsRequest=0;
let reasoningLevelsByModel = {};
const assistantEffortLevels = [['low','Light'],['medium','Medium'],['high','High'],['xhigh','Extra high']];

function currentAssistantEffort() {
  const model = resolvedAssistantModel().replace(/^personal:/,'');
  const allowed = Object.hasOwn(reasoningLevelsByModel,model) ? reasoningLevelsByModel[model] : [];
  const preferred = assistantEffortLevels[Number($('assistant-effort').value)]?.[0];
  return allowed.includes(preferred) ? preferred : allowed.at(-1);
}

function renderAssistantEffort() {
  const slider = $('assistant-effort');
  const auto = workspacePreference('assistantEffortAuto')==='true';
  const [,label] = assistantEffortLevels[Number(slider.value)];
  slider.disabled=auto;
  $('settings-effort').value=auto ? 'auto' : slider.value;
  const effective = currentAssistantEffort();
  const actual = assistantEffortLevels.find(([id])=>id===effective)?.[1];
  slider.setAttribute('aria-valuetext',label);
  slider.style.setProperty('--effort-fill',(Number(slider.value)/3*100)+'%');
  $('assistant-effort-label').value=label;
  $('assistant-effort-label').hidden=auto;
  $('assistant-model-label').textContent=auto ? 'Auto' : label;
  slider.title = !auto && effective && actual!==label ? 'This model uses '+actual+' for this setting.' : '';
}

function resolvedAssistantModel() {
  const select = $('assistant-model');
  if (select.value !== ':auto') return select.value;
  const connected = [...select.options].filter(option => ![':auto', 'local', ':settings'].includes(option.value));
  return (connected.find(option => option.value.startsWith('personal:')) || connected[0])?.value || 'local';
}

function applyWorkspacePreference(name) {
  const value=workspacePreference(name);
  const control=$(workspacePreferences[name][0]);
  if(control.type==='checkbox')control.checked=value==='true';
  else if(name==='assistantModel'){
    const picker = $('assistant-model');
    for(const select of [control,picker])select.value=[...select.options].some(o=>o.value===value)?value:':auto';
    picker.hidden=![...picker.options].some(option=>![':auto','local',':settings'].includes(option.value));
    const model = resolvedAssistantModel();
    picker.title = picker.value === ':auto' ? 'Auto uses ' + (model === 'local' ? 'Built-in' : model.replace(/^personal:/,'')) : picker.selectedOptions[0].text;
  }else control.value=name==='assistantEffort' && !/^[0-3]$/.test(value) ? '1' : value;
  switch(name){
    case 'compact':document.body.classList.toggle('compact',control.checked);break;
    case 'sidebarCollapsed':if(!narrowSidebar.matches && !activeEditor)restoreSidebar();break;
    case 'sidebarMotion':document.body.classList.toggle('without-sidebar-motion',value==='off');break;
    case 'defaultFileView':if(!activeEditor)render();break;
    case 'assistantContext':control.checked=assistantReadingMode()!=='off';refreshAssistantContext();break;
    case 'assistantModel':renderAssistantEffort();refreshAssistantContext();break;
    case 'assistantEffort':
    case 'assistantEffortAuto':renderAssistantEffort();break;
    case 'assistantActions':refreshAssistantContext();break;
  }
}
function setWorkspacePreference(name,value) {
  try {workspaceStorage.setItem('synchronous.'+name,value);applyWorkspacePreference(name);$('settings-status').textContent='';}
  catch(error){applyWorkspacePreference(name);$('settings-status').textContent=error.message;}
}
function setPersonalModelOption(model){
  for(const select of [$('assistant-model'),$('settings-model')]){
    for(const option of [...select.options])if(option.value.startsWith('personal:'))option.remove();
    if(model)select.add(new Option(model+' · Personal','personal:'+model),select.querySelector('[data-settings]'));
  }
  $('settings-model-disconnect').hidden=!model;
}
async function loadAssistantModels() {
  const request=++modelRequest;
  const status=$('settings-model-state'),refresh=$('settings-model-refresh');
  if(!workspaceHasServer){status.textContent='Built-in actions are available. Connected models require a workspace server.';refresh.hidden=true;$('settings-personal-model').hidden=true;return;}
  refresh.disabled=true;
  try{
    const response=await fetch('/api/assistant/models',{cache:'no-store',signal:AbortSignal.timeout(10000)});
    if(!response.ok)throw Error('Could not load models from the workspace server.');
    const {models,personalModel,personalStorage,reasoningLevels}=await response.json();if(request!==modelRequest)return;
    reasoningLevelsByModel=reasoningLevels || {};
    for(const select of [$('assistant-model'),$('settings-model')]){
      select.replaceChildren(new Option('Auto',':auto'),new Option('Built-in','local'));
      for(const name of models || [])select.add(new Option(name,name));
    }
    const settingsOption=new Option('Model settings…',':settings');
    settingsOption.dataset.settings='';
    $('assistant-model').add(settingsOption);
    setPersonalModelOption(personalModel);
    applyWorkspacePreference('assistantModel');
    $('settings-key-storage').textContent=personalStorage==='account'?'Your API key is encrypted in your account.':'The server keeps this connection in memory for up to 12 hours.';
    if(!$('settings-model-id').value || personalModel)$('settings-model-id').value=personalModel || '';
    status.textContent=(models?.length || personalModel)?'Connected models receive your message, conversation history, and selected context.':
      'Built-in actions are ready. Connect a model for open-ended requests.';
  }catch(error){if(request===modelRequest)status.textContent='Could not refresh connected models. Built-in actions are available.';}
  finally{if(request===modelRequest)refresh.disabled=false;}
}

const settingsProviders=[
  ['drive','Google Drive','accounts/drive'],['onedrive','OneDrive','accounts/onedrive'],
  ['gmail','Gmail','accounts/gmail'],['outlook','Outlook Mail','accounts/outlook'],
  ['google','Google Calendar','calendars/google'],['microsoft','Outlook Calendar','calendars/microsoft'],
  ['onenote','OneNote','onenote']
];
async function loadSettingsConnections() {
  const target=$('settings-providers'),refresh=$('settings-connections-refresh');
  const generation=++connectionsRequest;
  if(!workspaceHasServer){target.textContent='Account connections require a workspace server.';refresh.hidden=true;return;}
  target.textContent='Checking connections…';refresh.disabled=true;
  try{
    const response=await fetch('/api/accounts/status',{cache:'no-store',signal:AbortSignal.timeout(10000)});
    if(!response.ok)throw Error('Could not load account connections.');
    const states=await response.json();if(generation!==connectionsRequest)return;
    target.replaceChildren();
    for(const [key,name,path] of settingsProviders){
      const state=states[key];
      const row=element('div','','settings-provider'),label=element('div');
      const status=element('small',!state?'Unavailable':state.connected?'Connected':state.configured?'Ready to connect':'Server setup required');
      label.append(element('span',name),status);row.append(label);target.append(row);
      if(!state || (!state.connected && !state.configured))continue;
      const action=button(state.connected?'Disconnect':'Connect',async()=>{
        if(!state.connected){
          const connect=()=>location.assign('/api/'+path+'/connect?return=settings');
          if(closeEditor(connect))connect();return;
        }
        action.disabled=true;
        try{
          const r=await fetch('/api/'+path+'/disconnect',{method:'POST',headers:{'Content-Type':'application/json','X-Workspace-Calendar':'1'},body:'{}'});
          if(!r.ok)throw Error('Could not disconnect '+name+'.');
          await loadSettingsConnections();if(!activeEditor)render();
        }catch(error){status.textContent=error.message;action.disabled=false;}
      });
      action.setAttribute('aria-label',(state.connected?'Disconnect ':'Connect ')+name);row.append(action);
    }
  }catch(error){if(generation===connectionsRequest)target.textContent=error.message;}
  finally{if(generation===connectionsRequest)refresh.disabled=false;}
}

function openWorkspaceSettings(section='general'){
  const dialog=$('settings-dialog'),tab=$('settings-tab-'+section);
  $('settings-sidebar').value=workspacePreference('sidebarCollapsed');
  $('settings-memory-text').value=workspaceStorage.getItem(assistantMemoryKey) || '';
  $('settings-workspace-name').value=workspaceTitle();
  $('settings-workspace-status').textContent='';
  $('settings-display-name').value=workspaceStorage.getItem(displayNameKey) || '';
  $('settings-profile-status').textContent='';
  $('settings-sign-out-status').textContent='';
  $('settings-status').textContent='';
  tab.click();
  dialog.showModal();
  tab.focus();
}

const settingsNumbers = new Intl.NumberFormat();
function writeSettingsMetrics(id, pairs) {
  $(id).replaceChildren(...pairs.map(([label,value])=>{
    const metric = element('div');
    metric.append(element('dt',label),element('dd',settingsNumbers.format(value)));
    return metric;
  }));
}

function renderSettingsMetrics() {
  const active = files.filter(file=>!file.trash);
  const chats = active.filter(file=>file.assistantChat);
  const library = active.filter(file=>!file.assistantChat && !isContainer(file));
  writeSettingsMetrics('settings-overview',[['Projects',active.filter(file=>file.type==='Project').length],['Files',library.length],['Scout chats',chats.length]]);
  writeSettingsMetrics('settings-storage-metrics',[
    ['Files',library.length],['Items in Trash',files.filter(file=>file.trash).length],
    ['File versions and archives',new Set(files.flatMap(officeBlobKeys)).size]
  ]);
}

let usageRequest=0;
async function loadSettingsUsage() {
  const request=++usageRequest;
  const status=$('settings-usage-status'), exportButton=$('settings-usage-export'), table=$('settings-usage-models');
  const daily=$('settings-usage-days');
  exportButton.hidden=table.hidden=daily.hidden=true;
  $('settings-usage-metrics').replaceChildren();
  if (!workspaceHasServer) {status.textContent='AI usage requires a workspace server.';return;}
  status.textContent='Loading AI usage…';
  const days=$('settings-usage-range').value;
  try {
    const response=await fetch('/api/assistant/usage?days='+days,{cache:'no-store',signal:AbortSignal.timeout(10000)});
    if(!response.ok)throw Error('Could not load AI usage.');
    const {rows,scope}=await response.json();
    if(request!==usageRequest)return;
    const fields=['requests','measured','input','output','cached','reasoning'];
    const totals=Object.fromEntries(fields.map(field=>[field,0])), models=new Map(), dates=new Map();
    const breakdownFields=['requests','input','output'];
    for(const row of rows){
      for(const field of fields)totals[field]+=row[field];
      for(const [group,key] of [[models,row.model],[dates,row.day]]){
        const entry=group.get(key) || {requests:0,input:0,output:0};
        for(const field of breakdownFields)entry[field]+=row[field];
        group.set(key,entry);
      }
    }
    writeSettingsMetrics('settings-usage-metrics',[
      ['Model requests',totals.requests],['Input tokens',totals.input],['Output tokens',totals.output],
      ['Cached input tokens',totals.cached],['Reasoning tokens',totals.reasoning]
    ]);
    const missing=totals.requests-totals.measured;
    const note=scope==='account'?'Completed provider responses for this account.':'Completed provider responses since the local server started.';
    status.textContent=(!totals.requests?'No AI usage recorded in this period. ':note+' ')+
      (missing ? settingsNumbers.format(missing)+' responses had no token counts. ' : '')+
      'Cached and reasoning tokens are included in the input and output totals.';
    const usageRow=([name,entry])=>{
      const row=element('tr');
      row.append(element('td',name),...breakdownFields.map(key=>element('td',settingsNumbers.format(entry[key]))));
      return row;
    };
    $('settings-usage-rows').replaceChildren(...[...models].sort(([,a],[,b])=>b.requests-a.requests).map(usageRow));
    $('settings-usage-day-rows').replaceChildren(...[...dates].sort(([a],[b])=>b.localeCompare(a)).map(usageRow));
    table.hidden=daily.hidden=exportButton.hidden=!rows.length;
    exportButton.onclick=()=>{
      const escape=value=>'"'+String(value).replace(/^[=+\-@\t\r]/,"'$&").replaceAll('"','""')+'"';
      const columns=['day','model',...fields];
      const data=[columns.join(','),...rows.map(row=>columns.map(key=>escape(row[key])).join(','))].join('\r\n');
      downloadFile('ai-usage-'+days+'-days.csv','text/csv',data);
    };
  }catch(error){if(request===usageRequest)status.textContent=error.message;}
}

function renderSettingsPlugins() {
  const list = $('settings-added-plugins');
  const added = pluginApps.filter(app=>addedPlugins.has(app.name));
  list.replaceChildren(...added.map(app=>{
    const row = element('div','','settings-provider settings-plugin');
    const remove = button('Remove',()=>{
      setPluginAdded(app,false);
      renderSettingsPlugins();
      (list.querySelector('button') || $('settings-browse-plugins')).focus();
    });
    remove.setAttribute('aria-label','Remove '+app.name);
    row.append(pluginIcon(app),pluginIdentity(app),remove);
    return row;
  }));
  if (!added.length) list.append(element('p','No plugins added yet.','settings-hint'));
}

let storageRequest=0;
async function loadSettingsStorage() {
  const request=++storageRequest;
  const status = $('settings-storage-quota');
  const meter=$('settings-storage-meter'), table=$('settings-storage-files');
  const percent=$('settings-storage-percent'),scope=$('settings-storage-scope');
  const refresh=$('settings-storage-refresh');
  meter.hidden=table.hidden=true;
  const hosted=Boolean(window.betaAccount);
  $('settings-storage-title').textContent=hosted?'Cloud storage':'Workspace storage';
  scope.textContent=hosted?'Includes saved versions and files in Trash.':'Files are stored on this device. Available space depends on your browser.';
  percent.textContent='';
  refresh.hidden=false;
  refresh.disabled=true;
  status.textContent='Checking storage…';
  try {
    if(hosted)await betaFlush();
    const {used,quota,revisions}=hosted
      ? await (await betaRequest('/beta/storage?details=1',{signal:AbortSignal.timeout(10000)})).json()
      : await localFileStorage();
    if(request!==storageRequest)return;
    const format=new Intl.NumberFormat(undefined,{maximumFractionDigits:2});
    const display=bytes=>{
      const units=['B','KB','MB','GB'];
      let unit=0;
      while(bytes>=1000 && unit<units.length-1){bytes/=1000;unit++;}
      return format.format(bytes)+' '+units[unit];
    };
    const tenths=Math.floor(used/quota*1000);
    percent.textContent=used>0 && tenths===0?'<0.1%':format.format(tenths/10)+'%';
    status.textContent=display(used)+' of '+display(quota)+' used';
    meter.max=quota;
    meter.value=used;
    meter.classList.toggle('has-usage',used>0);
    meter.setAttribute('aria-valuetext',status.textContent);
    meter.hidden=false;
    const sizes=new Map((revisions || []).map(({key,bytes})=>[key,bytes]));
    const largest=files.map(file=>({file,bytes:[...new Set(officeBlobKeys(file))].reduce((sum,key)=>sum+(sizes.get(key)||0),0)}))
      .filter(item=>item.bytes>0).sort((a,b)=>b.bytes-a.bytes || a.file.name.localeCompare(b.file.name)).slice(0,10);
    $('settings-storage-rows').replaceChildren(...largest.map(({file,bytes})=>{
      const row=element('tr'),name=element('td');
      name.append(button(file.name+(file.trash?' · Trash':''),()=>{
        $('settings-dialog').close();
        if(file.trash)navigate('Trash');else openWorkspaceFile(file);
      },'settings-text-button'));
      row.append(name,element('td',display(bytes)));
      return row;
    }));
    table.hidden=!largest.length;
  } catch {
    if(request===storageRequest)status.textContent='Storage usage is unavailable. Use Refresh storage to try again.';
  } finally {
    if(request===storageRequest)refresh.disabled=false;
  }
}

async function loadSettingsBilling() {
  const status=$('settings-billing-status'), portal=$('settings-billing-portal');
  portal.hidden=true;
  if(!window.betaAccount){status.textContent='Sign in to a hosted workspace to manage its subscription and invoices.';return;}
  status.textContent='Checking billing access…';
  try{
    const {configured}=await (await betaRequest('/beta/billing',{signal:AbortSignal.timeout(10000)})).json();
    portal.hidden=!configured;
    status.textContent=configured ? 'Manage your subscription, payment methods, and invoices in the billing portal.' :
      'Billing access has not been enabled for this account.';
  }catch(error){status.textContent=error.message;}
}

async function loadSettingsSessions() {
  const refresh=$('settings-refresh-sessions');
  if(!window.betaAccount || refresh.disabled)return;
  const status=$('settings-session-count'), revoke=$('settings-revoke-sessions');
  $('settings-sessions').hidden=false;
  refresh.disabled=revoke.disabled=true;
  status.textContent='Checking active sessions…';
  try {
    const {otherSessions}=await (await betaRequest('/beta/account/sessions',{signal:AbortSignal.timeout(10000)})).json();
    status.textContent=otherSessions===0?'No other active sessions.':settingsNumbers.format(otherSessions)+' other active '+(otherSessions===1?'session.':'sessions.');
    revoke.disabled=!otherSessions;
  } catch(error){status.textContent=error.message;}
  finally{refresh.disabled=false;}
}

function showSettingsSms({configured,number,enabled}) {
  const status=$('settings-sms-status'),controls=$('settings-sms-controls');
  $('settings-sms-start').hidden=!configured;
  controls.hidden=!number;
  $('settings-sms-enabled').checked=enabled;
  $('settings-sms-enabled').disabled=!configured;
  status.textContent=number ? 'Verified number: '+number+(configured?'':'. SMS delivery is unavailable.') :
    configured ? 'Verify a mobile number to receive optional security alerts.' :
      'SMS delivery has not been enabled for this workspace.';
}

async function loadSettingsSms() {
  const status=$('settings-sms-status');
  if(!window.betaAccount){status.textContent='Sign in to a hosted workspace to set up SMS security alerts.';return;}
  try{showSettingsSms(await (await betaRequest('/beta/sms',{signal:AbortSignal.timeout(10000)})).json());}
  catch(error){status.textContent=error.message;}
}

function initializeSettingsSms(dialog){
  const start=$('settings-sms-start'),verify=$('settings-sms-verify'),enabled=$('settings-sms-enabled'),status=$('settings-sms-status');
  async function change(control,path,method,data){
    control.disabled=true;
    try{return await (await betaRequest('/beta/sms'+path,{method,headers:{'Content-Type':'application/json'},
      body:JSON.stringify(data),signal:AbortSignal.timeout(10000)})).json();}
    catch(error){status.textContent=error.message;}
    finally{control.disabled=false;}
  }
  start.onsubmit=async event=>{
    event.preventDefault();
    const phone=start.elements.phone.value.replace(/[\s()-]/g,'');
    const result=await change(event.submitter,'/start','POST',{phone,consent:start.elements.consent.checked});
    if(result){
      verify.hidden=false;
      status.textContent='Enter the verification code sent to your phone.';
      verify.elements.code.focus();
    }
  };
  verify.onsubmit=async event=>{
    event.preventDefault();
    const result=await change(event.submitter,'/verify','POST',{code:verify.elements.code.value});
    if(result){verify.reset();verify.hidden=true;start.reset();showSettingsSms(result);enabled.focus();}
  };
  enabled.onchange=async()=>{
    const desired=enabled.checked;
    const result=await change(enabled,'','PATCH',{enabled:desired});
    if(result)showSettingsSms(result);else enabled.checked=!desired;
  };
  $('settings-sms-remove').onclick=async event=>{
    const control=event.currentTarget;
    if(!await workspaceConfirm('Remove this verified mobile number?','Remove number'))return;
    const result=await change(control,'','DELETE',{});
    if(result){start.reset();verify.reset();verify.hidden=true;showSettingsSms(result);start.elements.phone.focus();}
  };
  dialog.addEventListener('close',()=>{start.reset();verify.reset();verify.hidden=true;});
}

function initializeWorkspaceSettings(){
  const dialog=$('settings-dialog');
  initializeSettingsSms(dialog);
  const tabs=[...dialog.querySelectorAll('[role=tab]')];
  function selectTab(tab){
    for(const item of tabs){
      const selected=item===tab;
      item.setAttribute('aria-selected',String(selected));item.tabIndex=selected?0:-1;
      $(item.getAttribute('aria-controls')).hidden=!selected;
    }
    dialog.querySelector('.settings-panels').scrollTop=0;
    if (tab.id==='settings-tab-general' || tab.id==='settings-tab-storage')renderSettingsMetrics();
    if(tab.id==='settings-tab-account')loadSettingsSessions();
    if(tab.id==='settings-tab-billing')loadSettingsBilling();
    if(tab.id==='settings-tab-usage')loadSettingsUsage();
    if(tab.id==='settings-tab-connections')loadSettingsConnections();
    if(tab.id==='settings-tab-plugins')renderSettingsPlugins();
    if(tab.id==='settings-tab-storage')loadSettingsStorage();
    if(tab.id==='settings-tab-sms')loadSettingsSms();
    tab.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  for (const link of dialog.querySelectorAll('[data-settings-section]')) link.onclick=()=>{
    const tab = $('settings-tab-'+link.dataset.settingsSection);
    selectTab(tab);
    tab.focus();
  };
  $('settings-browse-plugins').onclick=()=>{dialog.close();navigate('Plugins');};
  $('settings-open-trash').onclick=()=>{dialog.close();navigate('Trash');};
  $('settings-usage-range').onchange=loadSettingsUsage;
  $('settings-refresh-sessions').onclick=loadSettingsSessions;
  $('settings-storage-refresh').onclick=()=>{renderSettingsMetrics();loadSettingsStorage();};
  $('settings-close').append(outlineIcon('close'));
  $('settings-timezone').textContent=Intl.DateTimeFormat().resolvedOptions().timeZone || 'Device default';
  const updateWorkspaceName=()=>{
    for(const label of document.querySelectorAll('.workspace-name'))label.textContent=workspaceTitle();
  };
  updateWorkspaceName();
  $('settings-workspace-form').onsubmit=event=>{
    event.preventDefault();
    const name=$('settings-workspace-name').value.trim(),status=$('settings-workspace-status');
    if(!name){status.textContent='Enter a workspace name.';return;}
    try{workspaceStorage.setItem(workspaceTitleKey,name);updateWorkspaceName();status.textContent='Workspace name saved.';}
    catch(error){status.textContent=error.message;}
  };
  $('settings-billing-portal').onclick=()=>{
    const portal=$('settings-billing-portal'),status=$('settings-billing-status');
    async function open(){
      portal.disabled=true;
      try{
        await betaFlush();
        const {url}=await (await betaRequest('/beta/billing',{method:'POST',signal:AbortSignal.timeout(12000)})).json();
        location.assign(url);
      }catch(error){status.textContent=error.message;}
      finally{portal.disabled=false;}
    }
    if(closeEditor(open))open();
  };
  $('settings-revoke-sessions').onclick=async()=>{
    if(!await workspaceConfirm('Sign out all other sessions?','Sign out'))return;
    async function revoke(){
      const control=$('settings-revoke-sessions'),status=$('settings-session-count'),refresh=$('settings-refresh-sessions');
      control.disabled=refresh.disabled=true;
      try {
        await betaRequest('/beta/account/sessions',{method:'DELETE',signal:AbortSignal.timeout(10000)});
        status.textContent='Other sessions signed out.';
      }catch(error){status.textContent=error.message;control.disabled=false;}
      finally{refresh.disabled=false;}
    }
    if(closeEditor(revoke))revoke();
  };
  for(const [i,tab] of tabs.entries()){
    tab.onclick=()=>selectTab(tab);
    tab.onkeydown=event=>{
      const next={ArrowRight:(i+1)%tabs.length,ArrowDown:(i+1)%tabs.length,
        ArrowLeft:(i+tabs.length-1)%tabs.length,ArrowUp:(i+tabs.length-1)%tabs.length,Home:0,End:tabs.length-1}[event.key];
      if(next===undefined)return;
      event.preventDefault();selectTab(tabs[next]);tabs[next].focus();
    };
  }
  for(const [name,[id]] of Object.entries(workspacePreferences)){
    const input=$(id);
    input.onchange=()=>setWorkspacePreference(name,input.type==='checkbox'?String(input.checked):input.value);
    if(name!=='defaultFileView')applyWorkspacePreference(name);
  }
  $('assistant-effort').oninput=renderAssistantEffort;
  $('settings-effort').onchange=event=>{
    const value=event.target.value;
    if(value!=='auto')setWorkspacePreference('assistantEffort',value);
    setWorkspacePreference('assistantEffortAuto',String(value==='auto'));
  };
  $('settings-view').value=workspacePreference('defaultFileView');
  window.addEventListener('storage',event=>{
    if(dialog.open && !$('settings-storage').hidden && ['synchronous.files','synchronous.records'].includes(event.key)){
      renderSettingsMetrics();loadSettingsStorage();
    }
    if(event.key===workspaceTitleKey)updateWorkspaceName();
    if(event.key===displayNameKey)renderAccountIdentity();
    const name=event.key?.replace(/^synchronous\./,'');
    if(Object.hasOwn(workspacePreferences,name))applyWorkspacePreference(name);
  });
  const personalForm=$('settings-model-form'),secret=$('settings-api-key');
  async function updateConnection(disconnect) {
    const controls=[...personalForm.querySelectorAll('button'),$('settings-open-assistant')],status=$('settings-connection-status');
    if(controls[0].disabled)return;
    controls.forEach(b=>b.disabled=true);status.textContent=disconnect?'Disconnecting…':'Checking model access…';
    const body=disconnect?'{}':JSON.stringify({model:$('settings-model-id').value,key:secret.value});
    secret.value='';
    try{
      const response=await fetch('/api/assistant/connection',{method:disconnect?'DELETE':'POST',headers:{'Content-Type':'application/json'},body});
      const result=await response.json();if(!response.ok)throw Error(result.error || 'Could not update the connection.');
      setPersonalModelOption(disconnect ? null : result.model);
      if(disconnect){if(workspacePreference('assistantModel').startsWith('personal:'))setWorkspacePreference('assistantModel','local');$('settings-model-id').value='';}
      if(!disconnect)setWorkspacePreference('assistantModel','personal:'+result.model);
      await loadAssistantModels();
      status.textContent=disconnect?'Disconnected.':result.model+' is connected.';
    }catch(error){status.textContent=error.message;}
    finally{controls.forEach(b=>b.disabled=false);}
  }
  personalForm.onsubmit=event=>{event.preventDefault();updateConnection(false);};
  $('settings-model-disconnect').onclick=()=>updateConnection(true);
  dialog.addEventListener('close',()=>{secret.value='';});
  $('settings-model-refresh').onclick=loadAssistantModels;
  $('settings-connections-refresh').onclick=loadSettingsConnections;
  const memory = $('settings-memory-text'),memoryStatus = $('settings-memory-status');
  function saveMemory(value, status) {
    try {
      workspaceStorage.setItem(assistantMemoryKey,value);
      memory.value=value;
      memoryStatus.textContent=status;
    } catch(error) {memoryStatus.textContent=error.message;}
  }
  $('settings-memory-form').onsubmit=event=>{
    event.preventDefault();
    saveMemory(memory.value.trim(),'Instructions saved.');
  };
  $('settings-memory-clear').onclick=()=>saveMemory('','Instructions cleared.');
  dialog.addEventListener('close',()=>{memoryStatus.textContent='';});
  function renderAccountIdentity(){
    const name=workspaceStorage.getItem(displayNameKey);
    const email=window.betaAccount?.email;
    const accountName=name || email || 'User';
    const accountMode=email ? 'Hosted beta' : workspaceStaticPreview ? 'Browser preview' : 'Free plan';
    const avatar=$('sidebar-profile-avatar');
    const initials=(name || email?.split('@')[0] || '').trim().split(/[\s._-]+/).filter(Boolean).slice(0,2)
      .map(part=>[...part][0].toLocaleUpperCase()).join('');
    avatar.replaceChildren(initials || outlineIcon('profile'));
    $('sidebar-profile-name').textContent=accountName;
    $('sidebar-profile-plan').textContent=accountMode;
    $('sidebar-profile').title=accountName+' · '+accountMode;
    $('sidebar-profile').setAttribute('aria-label',email?'Account settings':'Sign in or sign up');
    $('settings-account').textContent=name || email || 'Local workspace';
    $('settings-account-mode').textContent=email
      ? name ? 'Signed in as '+email : 'Signed in to the beta workspace.'
      : 'Local workspace. This profile is saved in this browser.';
  }
  renderAccountIdentity();
  const profile=$('settings-profile-form');
  profile.onsubmit=async event=>{
    event.preventDefault();
    const submit=profile.querySelector('button'), status=$('settings-profile-status'), input=$('settings-display-name');
    if(submit.disabled)return;
    submit.disabled=true;
    status.textContent='Saving profile…';
    try{
      const name=input.value.trim();
      if(name)workspaceStorage.setItem(displayNameKey,name);
      else workspaceStorage.removeItem(displayNameKey);
      if(window.betaAccount)await betaFlush();
      input.value=name;
      renderAccountIdentity();
      status.textContent='Profile saved.';
    }catch(error){status.textContent=error.message;}
    finally{submit.disabled=false;}
  };
  $('settings').onclick=()=>openWorkspaceSettings();
  const accountPanel=$('sidebar-account'),profileTrigger=$('sidebar-profile');
  function settingsOption(label,section){
    return button(label,()=>{
      closeProfilePanel();
      openWorkspaceSettings(section);
    },'sidebar-account-option');
  }
  function profileHelpLinks(){
    const repository='https://github.com/rahulpalle/synchronous-office-suite';
    return [['Help','#readme'],['Support','/issues']].map(([label,path])=>{
      const link=element('a',label,'sidebar-account-option');
      link.href=repository+path;
      link.target='_blank';
      link.rel='noopener noreferrer';
      return link;
    });
  }
  function showSignedInProfile(user){
    const now=new Date();
    const day=Date.UTC(now.getFullYear(),now.getMonth(),now.getDate())/86400000;
    const key='synchronous.profile-streak.'+user;
    let streak=1;
    try{
      const previous=JSON.parse(workspaceStorage.getItem(key));
      if(previous?.day===day)streak=previous.streak;
      if(previous?.day===day-1)streak=previous.streak+1;
      workspaceStorage.setItem(key,JSON.stringify({day,streak}));
    }catch{
      // The menu remains available when browser storage is restricted.
    }
    const name=workspaceStorage.getItem(displayNameKey) || user;
    const heading=element('strong',name,'sidebar-account-name');
    const profile=settingsOption('Profile','account');
    const streakLabel=element('small','','sidebar-account-indicator');
    const flame=new DOMParser().parseFromString('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22c-4 0-7-3-7-7 0-3 2-5 4-7 0 2 1 3 2 3 1-3 2-5 1-9 4 3 7 8 7 13 0 4-3 7-7 7Z"/></svg>','image/svg+xml').documentElement;
    flame.setAttribute('aria-hidden','true');
    streakLabel.append(flame,element('span',streak+'d'));
    streakLabel.setAttribute('aria-label',streak+' day streak');
    profile.append(streakLabel);
    function quotaOption(label,section,unavailable){
      const option=settingsOption(label,section);
      const indicator=element('small','','sidebar-account-indicator');
      const dial=section==='storage' ? outlineIcon('cloud') : element('span','','sidebar-quota-dial');
      if(section==='storage'){
        const fill=dial.firstElementChild.cloneNode();
        fill.setAttribute('class','sidebar-quota-cloud-fill');
        dial.prepend(fill);
      }
      const value=element('span','100%');
      dial.style.setProperty('--remaining','100%');
      dial.setAttribute('aria-hidden','true');
      indicator.title='Default display. '+unavailable;
      indicator.append(dial,value);
      option.append(indicator);
      return {option,indicator,dial,value};
    }
    const usage=quotaOption('Usage','usage','No AI usage allowance is available for this account.');
    const storage=quotaOption('Storage','storage','No cloud storage allowance is available for this account.');
    if(window.betaAccount){
      void (async()=>{
        try{
          const response=await betaRequest('/beta/storage',{signal:AbortSignal.timeout(10000)});
          const {used,quota}=await response.json();
          if(!Number.isFinite(used) || !Number.isFinite(quota) || quota<=0)return;
          const remaining=Math.max(0,Math.min(100,(1-used/quota)*100));
          storage.dial.style.setProperty('--remaining',remaining+'%');
          const percent=settingsNumbers.format(Math.floor(remaining*10)/10)+'%';
          storage.value.textContent=percent;
          storage.indicator.title=percent+' of cloud storage remaining';
        }catch{
          storage.indicator.title='Could not load cloud storage usage.';
        }
      })();
    }
    accountPanel.replaceChildren(heading,element('hr','','sidebar-account-divider'),
      profile,usage.option,storage.option,element('hr','','sidebar-account-divider'),
      settingsOption('Settings','general'),...profileHelpLinks());
    accountPanel.hidden=false;
    profileTrigger.setAttribute('aria-expanded','true');
    profileTrigger.setAttribute('aria-label','Account menu');
    $('sidebar-profile-name').textContent=name;
    $('sidebar-profile-plan').textContent='Signed in';
  }
  function closeProfilePanel(){
    accountPanel.hidden=true;
    accountPanel.replaceChildren();
    profileTrigger.setAttribute('aria-expanded','false');
  }
  $('sidebar-toggle').addEventListener('click',closeProfilePanel);
  $('sidebar-footer').addEventListener('keydown',event=>{
    if(event.key==='Escape' && !accountPanel.hidden){
      closeProfilePanel();
      profileTrigger.focus();
    }
  });
  $('sidebar-profile').onclick=async()=>{
    if(!accountPanel.hidden){
      closeProfilePanel();
      return;
    }
    const trigger=$('sidebar-profile');
    let user=window.betaAccount?.email;
    trigger.disabled=true;
    try{
      if(!user && workspaceStaticPreview)user=(await fileAccountRequest(null,'session')).user;
    }catch{
      // Keep the sign-in form available if the session check fails.
    }finally{
      trigger.disabled=false;
    }
    if(document.body.classList.contains('sidebar-collapsed'))$('sidebar-toggle').click();
    if(user){
      showSignedInProfile(user);
      return;
    }
    function showAccountForm(mode,title){
      if(!workspaceStaticPreview){
        window.location.assign('https://synchronousoffice.vercel.app/');
        return;
      }
      collabLogin(accountPanel,showSignedInProfile,title,
        (action,query,data)=>fileAccountRequest(null,action,query,data),mode);
      accountPanel.append(button('Back',showOptions,'sidebar-account-option'));
      accountPanel.querySelector('input').focus();
    }
    function showOptions(){
      accountPanel.replaceChildren(
        button('Log in',()=>showAccountForm('login','Log in'),'sidebar-account-option'),
        button('Sign up',()=>showAccountForm('signup','Sign up'),'sidebar-account-option'),
        element('hr','','sidebar-account-divider'));
      accountPanel.append(...profileHelpLinks());
      accountPanel.querySelector('button').focus();
    }
    accountPanel.hidden=false;
    profileTrigger.setAttribute('aria-expanded','true');
    showOptions();
  };
  $('settings-open-assistant').onclick=()=>{
    dialog.close();
    toggleAssistant(true);
  };
}
