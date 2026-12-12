const messageDraftsKey='synchronous.messageDrafts';
let messageCleanup, pendingMessageRequest;
const unsentMessages=new Map();
const messageDate=new Intl.DateTimeFormat(undefined,{month:'short',day:'numeric',hour:'numeric',minute:'2-digit'});

function disposeMessages(){
  messageCleanup?.();
  messageCleanup=null;
}

function renderMessages(host,localOnly=false){
  if(workspaceStaticPreview && !localOnly)return renderPublicMessages(host);
  if(workspaceStaticPreview)host.append(button('Online messages',()=>{disposeMessages();host.replaceChildren();renderMessages(host);}));
  const hosted=Boolean(window.betaAccount);
  const lifetime=new AbortController();
  let poll,refreshVersion=0,conversations=[],older=[],recent=[],cursor=null,loaded=false,sending=false;
  let inboxKey, messageRecipient='';
  messageCleanup=()=>{clearTimeout(poll);lifetime.abort();};
  const drafts=()=>JSON.parse(workspaceStorage.getItem(messageDraftsKey) || '[]');
  const historyKey='synchronous.importedMessageHistory';
  const readImports=()=>JSON.parse(workspaceStorage.getItem(historyKey) || '[]');
  let imported=readImports();
  function inboxItems(){
    const latest=new Map(conversations.map(item=>[item.email,item]));
    for(const item of imported){
      if(!latest.has(item.email) || latest.get(item.email).sent<item.sent)latest.set(item.email,item);
    }
    return Array.from(latest.values());
  }
  function importHistory(){
    more.panel.hidePopover();
    importCsvDialog('Import message history',
      'Include Contact and Message. Date and Direction are optional. Imported history stays in your workspace and sends no messages.',
      [['Contact','Message','Date','Direction'],['alex@example.com','See you Monday','2026-12-01T09:00:00Z','incoming']], rows=>{
        const address=document.createElement('input');address.type='email';
        const now=Date.now();
        const batch=rows.map((row,i)=>{
          const email=(row.contact || row.email || '').toLowerCase(), message=row.message || row['latest message'];
          address.value=email;
          if(!email || !address.validity.valid || !message)throw Error('Row '+(i+2)+' needs a contact email and a message.');
          const direction=(row.direction || 'incoming').toLowerCase();
          if(!['incoming','outgoing'].includes(direction))throw Error('Row '+(i+2)+' needs incoming or outgoing as its direction.');
          const sent=row.date?Date.parse(row.date):now;
          if(!Number.isFinite(sent))throw Error('Row '+(i+2)+' has an invalid date.');
          return {email,message,sent,outgoing:direction==='outgoing',undated:!row.date,imported:true};
        });
        return ()=>{
          const next=readImports();
          const identity=item=>JSON.stringify([item.email,item.message,item.outgoing,item.undated?null:item.sent]);
          const seen=new Set(next.map(identity));
          for(const item of batch){
            const key=identity(item);
            if(!seen.has(key)){next.push(item);seen.add(key);}
          }
          workspaceStorage.setItem(historyKey,JSON.stringify(next));
          imported=next;showInbox();
        };
      });
  }
  const layout=element('section','','messages-workspace');
  layout.setAttribute('aria-label','Messages');
  const sidebar=element('aside','','messages-inbox');
  const search=element('input');
  search.type='search';search.placeholder='Search messages';
  search.setAttribute('aria-label',search.placeholder);
  const results=element('ul','','messages-conversations');
  const empty=element('p','','messages-empty');
  sidebar.append(results,empty);

  const thread=element('section','','messages-thread');
  const heading=element('h2');
  const history=element('div','','messages-history');
  const olderButton=button('Load earlier messages',loadOlder);
  const log=element('ol','','messages-log');
  log.setAttribute('role','log');
  log.setAttribute('aria-label','Conversation');
  history.append(olderButton,log);
  const form=element('form','','messages-compose');
  const replyDrafts=new Map();
  const quotePreview=element('div','','messages-reply-preview');
  const recipient=field('To','input','',form);
  recipient.type='email';recipient.required=true;recipient.maxLength=254;
  recipient.placeholder='name@example.com';
  const content=field('Message','textarea','',form);
  content.placeholder='Write a message…';
  content.required=true;content.maxLength=4000;content.rows=3;
  form.insertBefore(quotePreview,content.parentElement);
  const actions=element('div','','messages-compose-actions');
  const remove=button('Delete draft',deleteDraft);
  const status=element('p','','messages-status');status.setAttribute('role','status');
  const submit=element('button',hosted?'Send':'Save draft');submit.type='submit';
  actions.append(status,remove,submit);
  form.append(actions);
  const back=ribbonTool('Back to messages','previous',()=>showInbox(true));
  const threadHeader=element('header','','messages-thread-header');
  threadHeader.append(back,heading);
  thread.append(threadHeader,history,form);
  if(!hosted)thread.append(element('p','Drafts are saved in this browser. Delivery is available in the signed-in workspace.','messages-note'));
  const toolbar=element('div','','library-toolbar');
  toolbar.setAttribute('role','group');toolbar.setAttribute('aria-label','Message controls');
  toolbar.append(toolbarSearch(search),pageCreate('New message','message',()=>open('',true)));
  let days=0, sort=0;
  const contacts=libraryPopup('Contacts','profile');
  contacts.panel.addEventListener('beforetoggle',event=>{
    if(event.newState!=='open')return;
    const picker=element('form');
    const address=field('Email address','input','',picker);
    address.type='email';address.required=true;
    picker.append(element('button','Write message'));
    picker.onsubmit=e=>{e.preventDefault();contacts.panel.hidePopover();open(address.value.trim().toLowerCase(),true);};
    contacts.panel.replaceChildren(picker);
    const known=new Set(inboxItems().map(item=>item.email));
    for(const record of workspaceRecords) {
      for(const email of [...(record.guests || []),...(record.recipient || '').split(',')]) {
        if(email.trim())known.add(email.trim().toLowerCase());
      }
    }
    for(const email of [...known].sort(libraryCollator.compare))contacts.panel.append(button(email,()=>{
      contacts.panel.hidePopover();open(email,true);
    }));
  });
  const more=libraryPopup('More message actions','more');
  more.panel.append(button('Import history from CSV',importHistory),button('Refresh',()=>{
    more.panel.hidePopover();
    if(hosted)refresh();else {conversations=drafts();drawInbox(true);}
  }),button('Export list',()=>{
    more.panel.hidePopover();
    chartExportCsv('Conversations',[['Contact','Latest message'],...inboxItems().map(item=>[item.email,item.message])]);
  }),button('Copy recipient address',async()=>{
    more.panel.hidePopover();
    try {await navigator.clipboard.writeText(recipient.value);status.textContent='Address copied.';}
    catch {status.textContent='Could not copy the address.';}
  }));
  more.panel.addEventListener('beforetoggle',()=>{more.panel.lastElementChild.disabled=thread.hidden || !recipient.value.trim();});
  toolbar.append(contacts.trigger,contacts.panel,...toolbarChoiceMenu('Filter messages','filter',['All dates','Last 7 days','Last 30 days'],index=>{days=[0,7,30][index];showInbox();}),
    ...toolbarChoiceMenu('Sort messages','sort',['Newest first','Oldest first','Recipient A–Z'],index=>{sort=index;showInbox();}),
    more.trigger,more.panel);
  layout.append(sidebar,thread);host.append(toolbar,layout);
  placePageSearch(toolbar);
  search.oninput=()=>showInbox();
  content.oninput=()=>unsentMessages.set(messageRecipient,content.value);
  form.onsubmit=event=>{event.preventDefault();sendMessage();};

  function drawInbox(force=false){
    const query=search.value.trim().toLowerCase();
    const shown=inboxItems().filter(item=>(!days || item.sent>=Date.now()-days*86400000) &&
      [item.email,item.message].some(value=>value.toLowerCase().includes(query)));
    shown.sort((a,b)=>sort===2?libraryCollator.compare(a.email,b.email):sort===1?a.sent-b.sent:b.sent-a.sent);
    const key=JSON.stringify([messageRecipient,shown]);
    if(!force && inboxKey===key)return;
    inboxKey=key;
    results.replaceChildren(...shown.map(item=>{
      const row=element('li');
      const choice=button('',()=>open(item.email,true),'messages-conversation');
      if(item.email===messageRecipient)choice.setAttribute('aria-current','true');
      choice.append(element('strong',item.email),element('span',item.message));
      const timestamp=element('time',messageDate.format(item.sent));
      timestamp.dateTime=new Date(item.sent).toISOString();
      choice.append(timestamp);
      row.append(choice);return row;
    }));
    empty.hidden=shown.length>0;
    empty.textContent=query || days?'No matching conversations.':hosted?'No conversations yet.':'No saved drafts.';
  }
  function drawHistory(scroll=false){
    olderButton.hidden=!hosted || cursor===null;
    const entries=[...older,...recent,...imported.filter(item=>item.email===messageRecipient)].sort((a,b)=>a.sent-b.sent);
    history.hidden=!entries.length;
    log.replaceChildren(...entries.map(item=>{
      const row=element('li','','messages-bubble');
      row.classList.toggle('outgoing',Boolean(item.outgoing));
      const meta=element('div','','messages-bubble-meta');
      const time=element('time',messageDate.format(item.sent));
      time.dateTime=new Date(item.sent).toISOString();
      meta.append(element('span',item.outgoing?'You':messageRecipient),time);
      if(item.imported)meta.append(element('small','Imported'));
      if(hosted && !item.imported){
        meta.append(button('Reply',()=>{
          if(sending)return;
          replyDrafts.set(messageRecipient,item);
          drawQuotePreview();
          content.focus();
        },'messages-reply'));
      }
      row.append(meta);
      if(item.replyTo)row.append(quoteBlock(item.quoteOutgoing,item.quoteMessage));
      row.append(element('p',item.message));return row;
    }));
    if(scroll)history.scrollTop=history.scrollHeight;
  }
  function quoteBlock(outgoing,message){
    const block=element('blockquote','','messages-quote');
    block.append(element('strong',outgoing?'You':messageRecipient),element('span',message));
    return block;
  }
  function drawQuotePreview(){
    const quoted=replyDrafts.get(messageRecipient);
    quotePreview.hidden=!quoted;
    quotePreview.replaceChildren();
    if(!quoted)return;
    const cancel=button('Remove quote',()=>{
      if(sending)return;
      replyDrafts.delete(messageRecipient);drawQuotePreview();content.focus();
    },'messages-reply');
    quotePreview.append(quoteBlock(quoted.outgoing,quoted.message),cancel);
  }
  function showInbox(focus=false){
    if(sending)return;
    const wasOpen=!thread.hidden;
    thread.hidden=true;sidebar.hidden=false;
    messageRecipient='';
    sidebar.append(status);status.textContent='';
    drawInbox(true);
    if(hosted && wasOpen)refresh();
    if(focus)toolbar.querySelector('.page-create').focus();
  }
  function open(email,focus=false){
    if(sending)return;
    sidebar.hidden=true;thread.hidden=false;actions.prepend(status);
    messageRecipient=email;
    older=[];recent=[];cursor=null;loaded=false;
    heading.textContent=email || 'New message';
    recipient.value=email;recipient.readOnly=Boolean(email);
    recipient.parentElement.hidden=Boolean(email);
    content.value=unsentMessages.get(email) ?? (!hosted?drafts().find(draft=>draft.email===email)?.message:'') ?? '';
    remove.hidden=hosted || !conversations.some(item=>item.email===email);
    status.textContent='';
    drawInbox();drawHistory();drawQuotePreview();
    if(hosted)refresh();
    if(focus)(email?content:recipient).focus();
  }
  async function fetchMessages(suffix='',options={}){
    const response=await betaRequest('/beta/messages'+suffix,{signal:lifetime.signal,...options});
    return response.json();
  }
  async function refresh(){
    clearTimeout(poll);
    const version=++refreshVersion,email=messageRecipient;
    try{
      const [inbox,detail]=await Promise.all([fetchMessages(),email?fetchMessages('?with='+encodeURIComponent(email)):null]);
      if(version!==refreshVersion || lifetime.signal.aborted)return;
      conversations=inbox.conversations;drawInbox();
      if(detail){
        const firstLoad=!loaded;
        const changed=recent.at(-1)?.id!==detail.messages.at(-1)?.id;
        if(changed || firstLoad){
          if(older.length){
            const first=detail.messages[0]?.id || Infinity;
            older=[...older,...recent].filter(item=>item.id<first);
          }else cursor=detail.next;
          const atBottom=history.scrollHeight-history.scrollTop-history.clientHeight<32;
          recent=detail.messages;
          drawHistory(firstLoad || atBottom);
        }
      }
      loaded=true;
      if(status.dataset.refreshError){status.textContent='';delete status.dataset.refreshError;}
    }catch(error){
      if(!lifetime.signal.aborted && version===refreshVersion){status.textContent=error.message;status.dataset.refreshError='true';}
    }finally{
      if(!lifetime.signal.aborted && version===refreshVersion)poll=setTimeout(refresh,5000);
    }
  }
  async function loadOlder(){
    if(cursor===null || olderButton.disabled)return;
    const email=messageRecipient,before=cursor;
    olderButton.disabled=true;
    try{
      const result=await fetchMessages('?with='+encodeURIComponent(email)+'&before='+before);
      if(messageRecipient!==email || lifetime.signal.aborted)return;
      const height=history.scrollHeight;
      older=[...result.messages,...older];cursor=result.next;
      drawHistory();
      history.scrollTop+=history.scrollHeight-height;
    }catch(error){if(!lifetime.signal.aborted)status.textContent=error.message;}
    finally{olderButton.disabled=false;}
  }
  function deleteDraft(){
    if(!messageRecipient)return;
    try{
      const saved=drafts().filter(item=>item.email!==messageRecipient);
      workspaceStorage.setItem(messageDraftsKey,JSON.stringify(saved));
      unsentMessages.delete(messageRecipient);
      conversations=saved;showInbox(true);
    }catch(error){status.textContent=error.message;}
  }
  async function sendMessage(){
    if(sending)return;
    const email=recipient.value.trim().toLowerCase(),message=content.value.trim();
    if(!message){content.focus();return;}
    const previous=messageRecipient;
    sending=true;submit.disabled=true;content.readOnly=true;
    status.textContent='';delete status.dataset.refreshError;
    try{
      if(hosted){
        const replyTo=replyDrafts.get(previous)?.id ?? null;
        if(pendingMessageRequest?.email!==email || pendingMessageRequest?.message!==message || pendingMessageRequest?.replyTo!==replyTo){
          pendingMessageRequest={email,message,replyTo,id:crypto.randomUUID()};
        }
        const request=pendingMessageRequest;
        await fetchMessages('',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(request)});
        if(pendingMessageRequest===request){
          pendingMessageRequest=null;unsentMessages.delete(previous);replyDrafts.delete(previous);
        }
      }else{
        const next=[{email,message,sent:Date.now()},...drafts().filter(item=>item.email!==email && item.email!==previous)];
        workspaceStorage.setItem(messageDraftsKey,JSON.stringify(next));
        conversations=next;unsentMessages.delete(previous);unsentMessages.delete(email);
      }
      sending=false;
      if(lifetime.signal.aborted)return;
      if(hosted)open(email,true);else showInbox(true);
      status.textContent=hosted?'Sent.':'Draft saved.';
    }catch(error){if(!lifetime.signal.aborted)status.textContent=error.message;}
    finally{sending=false;submit.disabled=false;content.readOnly=false;}
  }
  window.addEventListener('storage',event=>{
    if(event.key!==historyKey)return;
    imported=readImports();drawInbox(true);drawHistory();
  },{signal:lifetime.signal});
  if(!hosted)conversations=drafts();
  showInbox();
}
