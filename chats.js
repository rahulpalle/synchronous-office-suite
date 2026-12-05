function messageText(message) {
  if (typeof message === 'string') return message;
  return [message.text,...(message.links || []).map(link=>link.name)].filter(Boolean).join(' · ');
}
function chatEditor(file,surface,form) {
  const messages=element('ol','','chat-messages');
  const list=[...file.content];
  let attached=structuredClone(file.chatDraft?.links || []);
  let posting=false;
  function messageRow(message) {
    const row=element('li',typeof message==='string'?message:message.text);
    for(const link of message.links || []) {
      const target=files.find(f=>f.id===link.id && !f.trash);
      if (target) row.append(ribbonTool('Open '+target.name,types[target.type][0],()=>openWorkspaceFile(target),true));
      else row.append(element('small',link.name+' · unavailable'));
    }
    return row;
  }
  messages.replaceChildren(...list.map(messageRow));
  const tools=element('div','','app-ribbon');
  surface.append(tools,messages);
  const draft=field('Message','textarea',file.chatDraft?.text || '',surface);draft.placeholder='Write a message';
  const chips=element('div','','chat-attachments');surface.append(chips);
  function showAttachments() {
    chips.replaceChildren(...attached.map(link=>ribbonTool('Remove '+link.name,'close',()=>{
      attached=attached.filter(a=>a.id!==link.id);showAttachments();
    },true)));
    form.dispatchEvent(new Event('input',{bubbles:true}));
  }
  function chooseFile() {
    pickWorkspaceFile('Attach workspace file',new Set([file.id,...attached.map(l=>l.id)]),f=>{
      attached.push({id:f.id,name:f.name});showAttachments();draft.focus();
    });
  }
  showAttachments();
  const post=ribbonTool('Post message','send',()=>{
    if(!draft.value.trim() && !attached.length) return draft.focus();
    posting=true;
    try { form.requestSubmit(); } finally { posting=false; }
  },true);
  tools.append(ribbonGroup('Conversation',post,ribbonTool('Attach workspace file','link',chooseFile)));
  let stopLive=()=>{};
  if(location.protocol!=='file:') {
    const live=element('details','','chat-live');live.hidden=!workspaceStorage.getItem(shareKey(file));
    const title=element('summary','Shared conversation');live.append(title);
    const history=element('ol','','shared-messages'),feedback=element('p');feedback.setAttribute('role','status');
    live.append(history);
    const name=field('Display name','input','',live);name.maxLength=100;
    const message=field('Shared message','textarea','',live);message.maxLength=4000;
    let stopWatching,accepting=false,sending=false;
    let pendingPost;
    const paused='The owner has paused messages.';
    async function request(path,data) {
      const keys=JSON.parse(workspaceStorage.getItem(shareKey(file)) || 'null');
      if(!keys) throw Error('This link is unavailable.');
      const response=await fetch('/shared/'+path,{method:data?'POST':'GET',cache:'no-store',headers:{Authorization:'Bearer '+keys.id,...(data?{'Content-Type':'application/json'}:{})},body:data?JSON.stringify(data):undefined});
      const result=await response.json();if(!response.ok) throw Error(result.error);return result;
    }
    function watch() {
      stopWatching?.();
      const keys=JSON.parse(workspaceStorage.getItem(shareKey(file)) || 'null');
      if (!keys || !live.open) return;
      stopWatching=watchShareActivity(keys.id,data=>{
        history.replaceChildren(...data.messages.map(m=>element('li',m.name+' · '+m.text)));
        accepting=data.accepting;
        if(!accepting) feedback.textContent=paused;
        else if(feedback.textContent===paused) feedback.textContent='';
        send.disabled=sending || !accepting;
      },error=>{accepting=false;feedback.textContent=error;send.disabled=true;});
    }
    const send=ribbonTool('Send to shared chat','send',async()=>{
      if(sending || !accepting) return;
      if(!name.value.trim())return name.focus();
      if(!message.value.trim())return message.focus();
      if(!pendingPost || pendingPost.name!==name.value || pendingPost.text!==message.value){
        pendingPost={id:crypto.randomUUID(),name:name.value,text:message.value};
      }
      sending=true;send.disabled=true;
      try {
        await request('messages',pendingPost);
        if(message.value===pendingPost.text) message.value='';
        pendingPost=undefined;feedback.textContent='Message sent.';
      } catch(e){feedback.textContent=e.message;}
      finally{sending=false;send.disabled=!accepting;}
    },true);
    send.disabled=true;
    live.append(send,feedback);surface.append(live);
    live.ontoggle=watch;
    const show=()=>{live.hidden=!workspaceStorage.getItem(shareKey(file));};
    window.addEventListener('workspace-share-change',show);
    stopLive=()=>{
      stopWatching?.();
      window.removeEventListener('workspace-share-change',show);
    };
  }
  function pending() {
    const text=draft.value.trim();return attached.length?{text,links:attached.map(link=>({...link}))}:text;
  }
  return {
    dispose:stopLive,
    metadata:()=>({chatDraft:!posting && (draft.value || attached.length) ? {text:draft.value,links:attached} : null}),
    content:()=>{const next=posting && pending();return next ? [...list,next] : [...list];},
    afterSave:()=>{
      if(!posting) return;
      const next=pending();list.push(next);messages.append(messageRow(next));
      draft.value='';attached=[];showAttachments();draft.focus();
    }
  };
}
