function collabUrl(action,query={}) {
  return '/api/collab?'+new URLSearchParams({action,...query});
}
async function collabRequest(action,query={},data,signal) {
  const response=await fetch(collabUrl(action,query),{method:data?'POST':'GET',credentials:'same-origin',cache:'no-store',signal,
    headers:data?{'Content-Type':'application/json'}:{},body:data?JSON.stringify(data):undefined});
  const result=await response.json();
  if(!response.ok)throw Object.assign(Error(result.error || 'Request failed.'),{status:response.status});
  return result;
}
function collabLogin(host,done,title='Messages account',request=collabRequest,mode) {
  const form=element('form','','messages-compose collab-auth');
  form.append(element('h2',title));
  const user=field('Username','input','',form),password=field('Password','input','',form);
  user.autocomplete='username';user.required=true;password.autocomplete='current-password';password.type='password';password.required=true;
  const status=element('p','','messages-status');status.setAttribute('role','status');
  const actions=element('div','','messages-compose-actions'),login=element('button','Sign in'),signup=element('button','Create account');
  signup.value='signup';login.value='login';
  if(mode==='signup'){
    signup.textContent='Sign up';
    password.autocomplete='new-password';
    actions.append(signup);
  }else if(mode==='login'){
    login.textContent='Log in';
    actions.append(login);
  }else actions.append(login,signup);
  form.append(actions,status);host.replaceChildren(form);
  form.onsubmit=async e=>{
    e.preventDefault();login.disabled=signup.disabled=true;
    try{const result=await request(e.submitter?.value || mode || 'login',{}, {user:user.value,password:password.value});if(form.isConnected)done(result.user);}
    catch(error){status.textContent=error.message;}finally{login.disabled=signup.disabled=false;}
  };
}
function collabRoomForm(host,kind,complete,cancel) {
  const form=element('form','','messages-compose collab-auth'),group=kind!=='direct';
  form.append(element('h2',kind==='board'?'New whiteboard':group?'New group':'New message'));
  const name=group?field(kind==='board'?'Board name':'Group name','input','',form):null;
  if(name){name.required=true;name.maxLength=100;}
  const manager=kind==='group'?field('Group manager','select','',form):null;
  if(manager){manager.add(new Option('Group creator','creator'));manager.add(new Option('Chosen by member vote','vote'));}
  const members=field(group?'Member usernames':'Recipient username','input','',form);
  members.placeholder=group?'alex, sam':'alex';members.required=kind!=='board';
  const status=element('p');status.setAttribute('role','status');
  const submit=element('button',kind==='board'?'Create board':group?'Create group':'Open conversation'),actions=element('div','','messages-compose-actions');
  actions.append(button('Cancel',cancel),submit);form.append(actions,status);host.replaceChildren(form);
  const id=crypto.randomUUID();
  form.onsubmit=async e=>{e.preventDefault();submit.disabled=true;
    try{const room=await collabRequest('create',{}, {id,kind,name:name?.value,manager:manager?.value,members:members.value.split(/[\s,;]+/).filter(Boolean)});
      if(form.isConnected)complete(room);}
    catch(error){status.textContent=error.message;}finally{submit.disabled=false;}
  };
}
function renderPublicMessages(host){
  const lifetime=new AbortController(),signal=lifetime.signal;
  const panel=element('section','','messages-workspace'),toolbar=element('div','','library-toolbar');
  const status=element('p','','messages-status');status.setAttribute('role','status');
  toolbar.setAttribute('aria-label','Message controls');
  host.append(toolbar,panel,status);
  let user,rooms=[],mode='loading',room=null,timer,generation=0,query='',filter=0,sort=0,threadPaint,lastList='';
  const drafts=new Map();
  messageCleanup=()=>{clearTimeout(timer);lifetime.abort();};
  const request=(action,params,data)=>collabRequest(action,params,data,signal);
  function localDrafts(){disposeMessages();host.replaceChildren();renderMessages(host,true);}
  function errorText(error){if(!signal.aborted && error.name!=='AbortError')status.textContent=error.message;}
  function reset(next){mode=next;room=null;threadPaint=null;generation++;lastList='';status.textContent='';panel.replaceChildren();}
  function showLogin(){reset('login');host.querySelector('.page-search-row')?.remove();query='';toolbar.replaceChildren(button('Local drafts',localDrafts));collabLogin(panel,enter);}
  function enter(handle){user=handle;const search=element('input');search.type='search';search.placeholder='Search messages';search.setAttribute('aria-label',search.placeholder);
    search.oninput=()=>{query=search.value.toLowerCase();if(mode!=='inbox')inbox();else paintList();};
    const contacts=libraryPopup('Contacts','profile');
    contacts.panel.addEventListener('beforetoggle',event=>{if(event.newState!=='open')return;contacts.panel.replaceChildren();
      const names=[...new Set(rooms.flatMap(item=>item.members))].filter(name=>name!==user).sort();
      if(!names.length)contacts.panel.append(element('p','No recent contacts.'));
      for(const name of names)contacts.panel.append(button('@'+name,async()=>{
        contacts.panel.hidePopover();try{open(await request('create',{}, {id:crypto.randomUUID(),kind:'direct',members:[name]}));}catch(e){errorText(e);}
      }));
    });
    const more=libraryPopup('More message actions','more');
    const menu=(label,action)=>button(label,()=>{more.panel.hidePopover();action();});
    more.panel.append(menu('New group',()=>compose('group')),menu('Local drafts and imports',localDrafts),menu('Export conversations',()=>chartExportCsv('Messages',[['Conversation','Members','Latest message'],...rooms.map(r=>[r.name,r.members.join(', '),r.last])])),menu('Sign out @'+user,async()=>{try{await request('logout',{},{});drafts.clear();rooms=[];showLogin();}catch(e){errorText(e);}}));
    toolbar.replaceChildren(toolbarSearch(search),pageCreate('New message','message',()=>compose('direct')),ribbonTool('New group','people',()=>compose('group')),contacts.trigger,contacts.panel,
      ...toolbarChoiceMenu('Filter messages','filter',['All conversations','Direct messages','Groups'],i=>{filter=i;inbox();}),
      ...toolbarChoiceMenu('Sort messages','sort',['Newest first','Oldest first','Name A–Z'],i=>{sort=i;inbox();}),more.trigger,more.panel);
    placePageSearch(toolbar);
    inbox();
  }
  function compose(kind){reset('compose');collabRoomForm(panel,kind,open,inbox);}
  function inbox(){reset('inbox');paintList();sync();}
  function paintList(){
    const entries=rooms.filter(r=>(!filter || r.kind===(filter===1?'direct':'group')) && (r.name+' '+r.last+' '+r.members.join(' ')).toLowerCase().includes(query));
    if(sort===1)entries.reverse();if(sort===2)entries.sort((a,b)=>a.name.localeCompare(b.name));
    const key=JSON.stringify(entries);if(key===lastList)return;lastList=key;
    const list=element('ul','','messages-conversations');
    for(const item of entries){const row=element('li'),pick=button('',()=>open(item),'messages-conversation');
      pick.append(element('strong',item.name),element('span',item.last || item.members.map(m=>'@'+m).join(', ')),element('time',messageDate.format(item.updated)));row.append(pick);list.append(row);}
    panel.replaceChildren(entries.length?list:element('p',rooms.length?'No matching conversations.':'No conversations yet.','messages-empty'));
  }
  function open(item){
    reset('thread');room=item;
    const heading=element('header','','messages-thread-header');heading.append(ribbonTool('Back to messages','previous',inbox),element('h2',item.name));
    const info=element('p',item.members.map(m=>'@'+m).join(', '),'messages-note');
    let members=item.members;
    const manage=element('details');
    if(item.kind==='group' && item.owner===user){
      manage.append(element('summary','Manage members'));
      const entry=element('form'),name=field('Member username','input','',entry);name.required=true;
      const add=element('button','Add member'),remove=element('button','Remove member');entry.append(add,remove);
      entry.onsubmit=async e=>{e.preventDefault();const change=e.submitter===remove?'remove':'add';add.disabled=remove.disabled=true;
        try{const next=await request('member',{room:item.id},{id:crypto.randomUUID(),member:name.value,change});name.value='';members=next.members;info.textContent=members.map(m=>'@'+m).join(', ');await sync();}
        catch(error){errorText(error);}finally{add.disabled=remove.disabled=false;}};
      manage.append(entry);
    }else if(item.kind==='group' && !item.owner){
      manage.append(element('summary','Choose group manager'));
      const form=element('form'),candidate=field('Proposed manager','select','',form);
      for(const m of members)candidate.add(new Option('@'+m,m));
      const submit=element('button','Endorse manager'),feedback=element('p');feedback.setAttribute('role','status');
      form.append(submit,feedback);manage.append(form);
      form.onsubmit=async e=>{e.preventDefault();submit.disabled=true;try{
        const result=await request('manager-vote',{room:item.id},{member:candidate.value});
        if(result.owner){open({...item,owner:result.owner});return;}
        feedback.textContent=result.count+' of '+result.needed+' endorsements received.';
      }catch(e){errorText(e);}finally{submit.disabled=false;}};
    }else manage.hidden=true;
    const history=element('div','','messages-history'),log=element('ol','','messages-log');log.setAttribute('role','log');
    let threadRoot=null;
    const allMessages=button('Show all messages',()=>{threadRoot=null;painted='';update([]);allMessages.hidden=true;draft.id=crypto.randomUUID();});
    allMessages.hidden=true;heading.append(allMessages);
    const rows=new Map();let before,oldestPage,painted='',olderLoaded=false;
    const earlier=button('Load earlier messages',async()=>{earlier.disabled=true;try{
      const page=await request('history',{room:item.id,before:oldestPage});olderLoaded=true;oldestPage=page.before;update(page.items);
    }catch(e){errorText(e);}finally{earlier.disabled=false;}});earlier.hidden=true;history.append(earlier,log);
    const form=element('form','','messages-compose'),reply=element('div','','messages-reply-preview');
    const draft=drafts.get(item.id) || {text:'',files:[],reply:null,id:crypto.randomUUID()};drafts.set(item.id,draft);
    const content=field('Message','textarea',draft.text,form);content.maxLength=4000;content.placeholder='Write a message…';
    form.prepend(reply);
    const file=field('Attach files (64 MB total)','input','',form);file.type='file';file.multiple=true;
    const fileInfo=element('span'),submit=element('button','Send'),actions=element('div','','messages-compose-actions');
    actions.append(fileInfo,submit);form.append(actions);
    function renderReply(){reply.replaceChildren();reply.hidden=!draft.reply;if(draft.reply)reply.append(element('span','Reply to @'+draft.reply.author+' · '+(draft.reply.message || draft.reply.file?.name)),button('Cancel reply',()=>{draft.reply=null;draft.id=crypto.randomUUID();renderReply();}));}
    renderReply();fileInfo.textContent=draft.files.map(f=>f.name).join(', ');
    file.onchange=()=>{draft.files=[...file.files];draft.id=crypto.randomUUID();fileInfo.textContent=draft.files.map(f=>f.name).join(', ');};
    content.oninput=()=>{draft.text=content.value;draft.id=crypto.randomUUID();};
    function update(items){
      for(const row of items)rows.set(row.id,row);
      earlier.hidden=!(olderLoaded?oldestPage:before);
      const sorted=[...rows.values()].filter(m=>!threadRoot || m.id===threadRoot || m.threadId===threadRoot).sort((a,b)=>a.sent-b.sent || a.id.localeCompare(b.id)),key=sorted.map(r=>r.id).join(' ');
      if(key===painted)return;const atEnd=history.scrollHeight-history.clientHeight-history.scrollTop<30;painted=key;
      log.replaceChildren(...sorted.map(m=>{const li=element('li','','messages-bubble');li.classList.toggle('outgoing',m.author===user);
        const meta=element('div','','messages-bubble-meta');meta.append(element('strong','@'+m.author),element('time',messageDate.format(m.sent)),button('Reply',()=>{draft.reply=m;draft.id=crypto.randomUUID();renderReply();content.focus();},'messages-reply'));li.append(meta);
        if(item.kind==='group' && !threadRoot)meta.append(button('View thread',()=>{threadRoot=m.threadId || m.id;draft.id=crypto.randomUUID();draft.reply=null;renderReply();allMessages.hidden=false;painted='';update([]);},'messages-reply'));
        if(m.quote)li.append(element('blockquote','@'+m.quote.author+' · '+m.quote.message,'messages-quote'));
        if(m.message)li.append(element('p',m.message));
        for(const f of m.files || (m.file?[m.file]:[])){const a=element('a',f.name);a.href=collabUrl('file',{room:item.id,key:f.key,name:f.name});a.download=f.name;li.append(a);}
        return li;}));if(atEnd)history.scrollTop=history.scrollHeight;
    }
    threadPaint=page=>{if((page.room.owner || null)!==(item.owner || null)){open(page.room);return;}members=page.room.members;info.textContent=members.map(m=>'@'+m).join(', ');before=page.before;if(!olderLoaded)oldestPage=before;update(page.items);};
    const section=element('section','','messages-thread');section.append(heading,info,manage,history,form);panel.replaceChildren(section);
    form.onsubmit=async event=>{event.preventDefault();if(submit.disabled)return;
      if(!draft.text.trim()&&!draft.files.length){content.focus();return;}
      if(draft.files.length>8 || draft.files.reduce((sum,f)=>sum+f.size,0)>64*1024*1024){status.textContent='Choose up to eight files totaling 64 MB.';return;}
      submit.disabled=content.disabled=file.disabled=true;
      try{
        let payload={};
        if(draft.files.length){
          const descriptors=[];
          for(const f of draft.files){const hash=await crypto.subtle.digest('SHA-256',await f.arrayBuffer());
            descriptors.push({name:f.name,size:f.size,digest:Array.from(new Uint8Array(hash),b=>b.toString(16).padStart(2,'0')).join('')});}
          const {uploads}=await request('prepare-files',{room:item.id},{id:draft.id,files:descriptors});
          const {put}=await import('/upload-client.js');
          for(const [index,upload] of uploads.entries())if(!upload.ready){
            const f=draft.files[index];fileInfo.textContent='Uploading '+f.name;
            await put(upload.pathname,f,{access:'private',token:upload.token,contentType:'application/octet-stream',multipart:f.size>8*1024*1024,abortSignal:signal});
          }
          payload={uploaded:true};
        }
        await request('send',{room:item.id},{id:draft.id,message:draft.text,...payload,replyTo:draft.reply?.id || threadRoot});
        Object.assign(draft,{text:'',files:[],reply:null,id:crypto.randomUUID()});content.value=file.value=fileInfo.textContent='';renderReply();if(room?.id===item.id)await sync();
      }catch(e){errorText(e);}finally{submit.disabled=content.disabled=file.disabled=false;}
    };
    sync();
  }
  let syncIndex=0,unchanged=0,lastSnapshot='';
  document.addEventListener('visibilitychange',()=>{
    clearTimeout(timer);
    if(!document.hidden && ['inbox','thread'].includes(mode)){unchanged=0;void sync();}
  },{signal});
  async function sync(){
    clearTimeout(timer);const version=generation,ticket=++syncIndex;
    let snapshot;
    try{if(mode==='inbox'){const response=await request('inbox');if(version===generation && ticket===syncIndex){rooms=response.rooms.filter(r=>r.kind!=='board');paintList();snapshot=JSON.stringify(rooms);}}
      else if(mode==='thread'){const page=await request('history',{room:room.id});if(version===generation && ticket===syncIndex){threadPaint(page);snapshot=JSON.stringify([page.room.id,page.room.members,page.room.owner,page.items.at(-1)?.id]);}}
      if(snapshot!==undefined){unchanged=snapshot===lastSnapshot?Math.min(unchanged+1,4):0;lastSnapshot=snapshot;}
    }catch(e){if(version===generation){if(e.status===401)showLogin();else if(e.status===404 && mode==='thread'){inbox();errorText(e);}else {unchanged=Math.min(unchanged+1,4);errorText(e);}}}
    finally{if(!signal.aborted && !document.hidden && ticket===syncIndex && ['inbox','thread'].includes(mode))timer=setTimeout(sync,Math.min(mode==='thread'?20000:45000,3500*2**unchanged));}
  }
  request('session').then(result=>{if(!signal.aborted){if(result.user)enter(result.user);else showLogin();}}).catch(errorText);
}
