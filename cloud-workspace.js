const cloudApps = {drive:'Google Drive',onedrive:'OneDrive',gmail:'Gmail',outlook:'Outlook'};
const driveService = key => key === 'drive' || key === 'onedrive';
const cloudEndpoint = (key,action) => '/api/accounts/' + key + '/' + action;
let activeMailbox = null;

async function accountRequest(key,action,data,signal) {
  const response = await fetch(cloudEndpoint(key,action),{method:data ? 'POST' : 'GET',cache:'no-store',signal,
    ...(data ? {headers:{'Content-Type':'application/json','X-Workspace-Calendar':'1'},body:JSON.stringify(data)} : {})});
  const result = await response.json();
  if (!response.ok) throw Error(result.error || 'Account request failed.');
  return result;
}
function accountSelect(label,choices,selected,onchange) {
  const select = element('select');
  select.setAttribute('aria-label',label);
  for (const [value,text] of Object.entries(choices)) select.add(new Option(text,value));
  select.value = selected;
  select.onchange = () => onchange(select.value);
  return select;
}
function providerLink(target,text) {
  try {
    const url = new URL(target);
    if (url.protocol!=='https:' || url.username || url.password) return null;
    const link=element('a',text,'join-meeting');
    link.href=url.href;link.target='_blank';link.rel='noopener noreferrer';
    return link;
  } catch {return null;}
}
async function modelAccount(key,container,connected) {
  const area=element('div','','cloud-account-state');
  container.append(area);
  const status=element('p','Checking account…');status.setAttribute('role','status');area.append(status);
  try {
    const state=await accountRequest(key,'status');
    if (!area.isConnected) return;
    if (state.connected) {area.remove();connected();return;}
    status.textContent = state.configured ? 'Connect '+cloudApps[key]+' to use your account here.' :
      'Set up '+cloudApps[key]+' on this server to connect an account.';
    if (state.configured) area.append(button('Connect '+cloudApps[key],()=>{
      sessionStorage.setItem('synchronous.cloudReturn',JSON.stringify({view,provider:key}));
      location.assign(cloudEndpoint(key,'connect'));
    },'primary'));
    else {
      const details=element('details');
      details.append(element('summary','Connection settings'));
      const vendor=['drive','gmail'].includes(key) ? 'GOOGLE' : 'MICROSOFT';
      details.append(element('p','Register the callback below. Set SYNCHRONOUS_'+vendor+'_CLIENT_ID and SYNCHRONOUS_'+vendor+'_CLIENT_SECRET on the workspace server, then restart it.'));
      details.append(element('code',location.origin+cloudEndpoint(key,'callback')));area.append(details);
    }
  } catch(error) {status.textContent=error.message;}
}
function accountSearch(label,update) {
  const form=element('form','','account-search');
  const search=element('input');search.type='search';search.placeholder=label;search.setAttribute('aria-label',label);
  const submit=ribbonTool(label,'find',()=>form.requestSubmit());form.append(search,submit);
  form.onsubmit=e=>{e.preventDefault();update(search.value.trim());};
  search.addEventListener('search',()=>{if (!search.value) update('');});
  return form;
}
function disconnectAccount(key,container,reload) {
  const control=ribbonTool('Disconnect '+cloudApps[key],'plug',async()=>{
    control.disabled=true;
    try {await accountRequest(key,'disconnect',{});if(container.isConnected)reload();}
    catch(error) {control.disabled=false;container.append(element('p',error.message));}
  });return control;
}
async function importCloudFile(key,item,dialog) {
  const response=await fetch(cloudEndpoint(key,'content?id='+encodeURIComponent(item.id)),{cache:'no-store'});
  if (!response.ok) throw Error((await response.json()).error || 'Import failed.');
  const extension=response.headers.get('X-Workspace-Extension');
  const source=new File([await response.blob()],item.name.toLowerCase().endsWith('.'+extension) ? item.name : item.name+'.'+extension);
  const name=source.name.slice(0,-extension.length-1);
  if (!dialog.open || !closeEditor(()=>importCloudFile(key,item,dialog).catch(e=>workspaceAlert(e.message)))) return;
  if (['svg','vsd','vdx','vsdx','csv'].includes(extension)) {
    const diagram=extension!=='csv';
    const file=create(diagram?'Drawing':'Sheet',name);
    file.cloudOriginal=item.web;
    dialog.close();
    openWorkspaceFile(file,true,diagram?{drawingSource:source}:{csv:source});
  } else {
    if (!Object.hasOwn(officeExtensions,extension)) throw Error('This file type cannot be imported.');
    const file=create(officeExtensions[extension],name);
    file.officeExtension=extension;
    file.cloudOriginal=item.web;
    const imported=await commitOfficeBlob(file,undefined,source);
    dialog.close(); openWorkspaceFile(imported);
  }
}
function browseCloudFiles(key='drive') {
  const dialog=$('file-action-dialog'),body=$('file-action-body');
  $('file-action-title').textContent='Cloud files';
  const root=element('section','','account-workspace');
  body.replaceChildren(root);
  if (!dialog.open) dialog.showModal();
  root.append(accountSelect('File account',{drive:'Google Drive',onedrive:'OneDrive'},key,browseCloudFiles));
  modelAccount(key,root,()=>{
    const trail=[{id:'root',name:cloudApps[key]}];
    const locationBar=element('nav','','account-path');locationBar.setAttribute('aria-label','Cloud folder');
    const results=element('div','','account-results');
    const search=accountSearch('Search files in '+cloudApps[key],value=>{term=value;load();});
    root.append(search,locationBar,results,disconnectAccount(key,root,()=>browseCloudFiles(key)));
    let term='',generation=0;
    async function load(cursor) {
      const request=++generation, parent=trail.at(-1);
      locationBar.replaceChildren(...trail.map((entry,index)=>button(entry.name,()=>{
        trail.splice(index+1);term='';search.reset();load();
      })));
      if (!cursor) results.replaceChildren();
      const progress=element('p','Loading files…');progress.setAttribute('role','status');results.append(progress);
      try {
        const page=await accountRequest(key,'list?'+new URLSearchParams({parent:parent.id,q:term,...(cursor?{cursor}:{})}));
        if (!results.isConnected || request!==generation) return;
        progress.remove();
        for (const item of page.items) {
          const row=element('div','','account-entry');
          if (item.folder) {
            const folderButton=button('',()=>{if(term)trail.splice(1);trail.push(item);term='';search.reset();load();},'flat');
            folderButton.append(outlineIcon('folder'),document.createTextNode(item.name));row.append(folderButton);
          } else {
            row.append(element('span',item.name));
            if (item.ext && canRunOffice) {
              const copy=button('Import copy',async()=>{
                copy.disabled=true;
                try {await importCloudFile(key,item,dialog);}
                catch(error) {copy.disabled=false;row.append(element('small',error.message));}
              });
              row.append(copy);
            }
            const link=providerLink(item.web,'Open original');if(link)row.append(link);
          }
          results.append(row);
        }
        if (!results.children.length && !page.next) results.append(element('p','No matching files.'));
        if (page.next) {const more=button('More files',()=>{more.remove();load(page.next);});results.append(more);}
      } catch(error) {if(request===generation)progress.textContent=error.message;}
    }
    load();
  });
}
function mailboxSelector(key) {
  return accountSelect('Mailbox',{local:'Local drafts',gmail:'Gmail',outlook:'Outlook'},key || 'local',value=>{
    activeMailbox=value==='local'?null:value;render();
  });
}
function renderMailbox(key,host) {
  const root=element('section','','account-workspace');
  root.append(mailboxSelector(key));host.append(root);
  modelAccount(key,root,()=>{
    const toolbar=element('div','','mailbox-toolbar library-toolbar'),list=element('div','','account-results');
    let folder='inbox',term='',generation=0;
    let loaded=[], nextPage=null, readFilter=0, subjectOrder=0;
    function visibleMail() {
      const shown=loaded.filter(item=>!readFilter || Boolean(item.unread)===(readFilter===1));
      if(subjectOrder) shown.sort((a,b)=>(subjectOrder===1?1:-1)*libraryCollator.compare(a.subject || '',b.subject || ''));
      return shown;
    }
    function drawMail() {
      const shown=visibleMail();
      list.replaceChildren();
      for (const item of shown) {
        const row=button('',()=>readCloudMail(key,item,load),'mailbox-row');
        row.classList.toggle('unread-message',!!item.unread);
        row.append(element('span',item.subject),element('small',folder==='sent'||folder==='drafts'?item.to:item.from),
          element('time',item.date && !isNaN(Date.parse(item.date)) ? new Date(item.date).toLocaleString() : ''));
        list.append(row);
      }
      if (!shown.length) list.append(element('p',nextPage?'No matches in loaded messages.':'No messages found.'));
      if (nextPage) list.append(button('More messages',()=>load(nextPage)));
    }
    const folders=accountSelect('Mail folder',{inbox:'Inbox',sent:'Sent',drafts:'Drafts',trash:'Trash'},folder,v=>{folder=v;load();});
    const search=accountSearch('Search '+cloudApps[key],q=>{term=q;load();});
    toolbar.append(search,pageCreate('New email','mail',()=>composeCloudMail(key,{},load)),emailImportButton(mail=>composeCloudMail(key,mail,load),true),ribbonTool('Refresh mailbox','recent',()=>load()),disconnectAccount(key,root,render),folders,
      ...toolbarChoiceMenu('Filter email','filter',['All loaded messages','Unread','Read'],index=>{readFilter=index;drawMail();}),
      ...toolbarChoiceMenu('Sort email','sort',['Mailbox order','Subject A–Z','Subject Z–A'],index=>{subjectOrder=index;drawMail();}),
      ...toolbarMore('More email actions', [['Export loaded list',()=>chartExportCsv(cloudApps[key]+' '+folder,[['Subject','From','To','Date'],...visibleMail().map(m=>[m.subject,m.from,m.to,m.date])])],['Manage accounts',()=>openWorkspaceSettings('connections')]]));
    root.append(toolbar,list);
    placePageSearch(toolbar);
    async function load(cursor) {
      const request=++generation;
      if (!cursor) {loaded=[];list.replaceChildren();}
      nextPage=null;
      if(cursor) drawMail();
      const progress=element('p','Loading messages…');progress.setAttribute('role','status');list.append(progress);
      try {
        const page=await accountRequest(key,'list?'+new URLSearchParams({folder,q:term,...(cursor?{cursor}:{})}));
        if (request!==generation || !list.isConnected) return;
        loaded.push(...page.items);
        nextPage=page.next;
        drawMail();
      } catch(error) {if(request===generation) {nextPage=cursor;drawMail();progress.textContent=error.message;list.append(progress);}}
    }
    load();
  });
}
function mailDialog(title) {
  const dialog=$('file-action-dialog');
  $('file-action-title').textContent=title;
  const body=element('div','','mail-detail');$('file-action-body').replaceChildren(body);
  if (!dialog.open) dialog.showModal();
  return {dialog,body};
}
function plainMail(message) {
  if (!message.html) return message.body || '';
  const template=document.createElement('template'); template.innerHTML=message.body || '';
  template.content.querySelectorAll('style,script,template,iframe').forEach(node=>node.remove());
  template.content.querySelectorAll('br,p,div,tr,li').forEach(node=>node.append(document.createTextNode('\n')));
  return template.content.textContent.trim();
}
async function readCloudMail(key,item,refresh) {
  const {dialog,body}=mailDialog(item.subject);
  const status=element('p');status.setAttribute('role','status');body.append(status);
  body.setAttribute('aria-busy','true');
  try {
    const message=await accountRequest(key,'message?id='+encodeURIComponent(item.id));
    if (!body.isConnected || !dialog.open) return;
    const text=plainMail(message);
    body.replaceChildren(element('small','From '+message.from),element('small','To '+message.to),element('p',text,'mail-text'),status);
    status.textContent='';
    for(const part of message.attachments || []) {
      const download=ribbonTool('Download '+part.name,'export',async()=>{
        download.disabled=true;
        try {
          const params=new URLSearchParams({message:message.id,...(part.id?{id:part.id}:{part:part.part})});
          const response=await fetch(cloudEndpoint(key,'attachment?'+params));
          if(!response.ok) throw Error((await response.json()).error || 'Download failed.');
          downloadFile(part.name,'application/octet-stream',await response.blob());
        } catch(e) {status.textContent=e.message;}finally{download.disabled=false;}
      },true);
      body.append(download);
    }
    const actions=element('div','','actions');
    if (item.draftId) {
      const send=button('Send saved draft',async()=>{
        if (!await workspaceConfirm('Send this saved draft to '+(message.to || 'its recipients')+'?', 'Send')) return;
        send.disabled=true;
        try {await accountRequest(key,'send',{id:item.draftId});dialog.close();refresh();}
        catch(error) {status.textContent=error.message+' Check Sent and Drafts before trying again.';}
      });
      actions.append(send,button('Use as new draft',()=>composeCloudMail(key,{to:message.to,subject:message.subject,body:text},refresh)));
    } else {
      const replyTo=message.from.match(/<([^<>]+)>\s*$/)?.[1] || message.from;
      actions.append(button('Reply',()=>composeCloudMail(key,{to:replyTo,subject:/^re:/i.test(message.subject)?message.subject:'Re: '+message.subject,replyTo:item.id},refresh)));
    }
    const mark=button(message.unread?'Mark as read':'Mark as unread',async()=>{
      mark.disabled=true;
      try {await accountRequest(key,'mark',{id:item.id,unread:!message.unread});dialog.close();refresh();}
      catch(error) {status.textContent=error.message;mark.disabled=false;}
    });
    actions.append(mark);
    const link=providerLink(message.web,'Open original');if(link)actions.append(link);
    body.append(actions);
  } catch(error) {status.textContent=error.message;}
  finally {body.removeAttribute('aria-busy');}
}
function composeCloudMail(key,initial,refresh) {
  const {body}=mailDialog('Compose in '+cloudApps[key]);
  const form=element('form');body.append(form);
  const to=field('To','input',initial.to || '',form);to.type='email';to.multiple=true;
  const subject=field('Subject','input',initial.subject || '',form);
  const message=field('Message','textarea',initial.body || '',form);
  const attachments=[];
  const attachmentsUI=element('div','','mail-attachments');
  const upload=element('input');upload.type='file';upload.multiple=true;upload.hidden=true;upload.setAttribute('aria-label','Attachment files');
  const attach=button('Attach files',()=>upload.click());
  const list=element('div');
  function drawAttachments() {
    list.replaceChildren(...attachments.map((file,index)=>button(file.name+' ×',()=>{
      attachments.splice(index,1);drawAttachments();
    })));
  }
  function add(files) {
    if(files.some(f=>!f.name || f.name.length>200 || /[\x00-\x1f\x7f/\\]/.test(f.name)) ||
      attachments.length+files.length>8 || [...attachments,...files].reduce((n,f)=>n+f.size,0)>2*1024*1024) {
      status.textContent='Choose up to eight files, 2 MiB total, with filenames under 201 characters.';return;
    }
    attachments.push(...files);status.textContent='';drawAttachments();
  }
  upload.onchange=()=>{add([...upload.files]);upload.value='';};
  const workspace=element('select');workspace.setAttribute('aria-label','Attach workspace file');
  workspace.add(new Option('Attach workspace file…',''));
  for(const f of files.filter(f=>!f.trash && !isContainer(f)))workspace.add(new Option(f.name+' · '+f.type,f.id));
  workspace.onchange=async()=>{
    const f=files.find(f=>f.id===workspace.value);workspace.value='';if(!f)return;
    workspace.disabled=save.disabled=send.disabled=true;
    try {
      let blob,ext;
      if(f.officeBlob){blob=await savedOfficeBlob(f);ext=f.officeExtension;}
      else if(nativeExport[f.type]){const format=nativeExport[f.type];blob=format[3](f);ext=format[1];}
      else {const format=exportFormat(f);blob=new Blob([format[3]],{type:format[2]});ext=format[1];}
      add([new File([blob],f.name.replace(/[/\\]/g,'_')+'.'+ext)]);
    } catch(e){status.textContent=e.message;} finally{workspace.disabled=save.disabled=send.disabled=false;}
  };
  attachmentsUI.append(attach,upload,workspace,list);form.append(attachmentsUI);
  const status=element('p');status.setAttribute('role','status');
  const actions=element('div','','actions');
  const save=button('Save to drafts',()=>submit(false));
  const send=button('Send message',()=>submit(true),'primary');
  form.onsubmit=e=>e.preventDefault();
  actions.append(save,send);form.append(actions,status);
  if (initial.attachments?.length) add(initial.attachments);
  async function submit(deliver) {
    if (save.disabled || send.disabled) return;
    to.required=deliver;
    if (!form.reportValidity()) return;
    save.disabled=send.disabled=true;
    try {
      const parts=await Promise.all(attachments.map(async file=>({name:file.name,base64:await fileBase64(file)})));
      const draft=await accountRequest(key,'draft',{attachments:parts,to:to.value.split(',').map(s=>s.trim()).filter(Boolean),subject:subject.value,body:message.value,replyTo:initial.replyTo});
      if (deliver) await accountRequest(key,'send',{id:draft.id});
      if(body.isConnected) body.replaceChildren(element('p',deliver?'Message sent.':'Draft saved in '+cloudApps[key]+'.'));
      refresh();
    } catch(error) {
      status.textContent=error.message+' Check Drafts and Sent before retrying.';
      // An interrupted write may have reached the provider. Reopen the mailbox to resolve it.
      actions.replaceChildren(button('Return to mailbox',()=>{$('file-action-dialog').close();refresh();}));
    }
  }
}
