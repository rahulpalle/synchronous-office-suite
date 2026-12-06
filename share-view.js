'use strict';
const access = location.hash.slice(1);
const content = document.getElementById('content');
const statusLine = document.getElementById('status');
function node(tag,text) {const el=document.createElement(tag); el.textContent=text || ''; return el;}
function action(text,handler) {
  const el=node('button',text); el.type='button';
  el.onclick=async () => {
    el.disabled=true;
    try {await handler();} catch(e) {statusLine.textContent=e.message;}
    finally {el.disabled=false;}
  };
  return el;
}
async function api(path,data) {
  const headers={Authorization:'Bearer '+access};
  if (data) headers['Content-Type']='application/json';
  const res=await fetch('/shared/'+path,{method:data?'POST':'GET',headers,body:data?JSON.stringify(data):undefined,cache:'no-store'});
  if (!res.ok) throw Object.assign(Error((await res.json()).error || 'Request failed.'),{status:res.status});
  return path==='file'?res.blob():res.json();
}
function field(label,tag,value,host) {
  const box=node('label',label); const input=node(tag); input.value=value || '';
  box.append(input); host.append(box); return input;
}
function showForm(item, closesAt, schemaRevision) {
  content.append(node('p',item.description));
  if(closesAt)content.append(node('p','Responses close '+new Date(closesAt).toLocaleString()+'.'));
  const controls=formAnswerControls(item.fields,content);
  const id=crypto.randomUUID();
  const send=action('Submit response',async () => {
    const values=[];
    for (const {question,read,valid,visible} of controls) {
      if(!visible) {values.push(question.type==='checkbox'?[]:'');continue;}
      const value=read();
      if (!valid(value)) return;
      values.push(value);
    }
    await api('answers',{id,values,schemaRevision});
    content.replaceChildren(node('p','Your response was submitted.'));
    statusLine.textContent='';
  });
  content.append(send);controls.setSubmit(send);
}
async function showSharedReport(pages) {
  const host=node('section'),tabs=node('nav'),cards=node('div');cards.className='shared-report-cards';
  tabs.setAttribute('aria-label','Report pages');host.append(tabs,cards);content.append(host);
  async function script(path) {
    await new Promise((resolve,reject)=>{const el=node('script');el.src=path;el.onload=resolve;el.onerror=reject;document.head.append(el);});
  }
  let engine;
  try {await script('/shared/chart-data.js');await script('/shared/plot.js');engine=window.echarts;} catch {}
  let plots=[],watch=new ResizeObserver(entries=>{for(const {target} of entries)engine?.getInstanceByDom(target)?.resize();});
  function dispose(){watch.disconnect();for(const chart of plots)chart.dispose();plots=[];}
  let pageIndex=0,selection;
  function draw(){
    dispose();cards.replaceChildren();tabs.replaceChildren();
    for(const [i,page] of pages.entries()){
      const tab=node('button',page.name);tab.setAttribute('aria-pressed',String(i===pageIndex));
      tab.onclick=()=>{pageIndex=i;selection=null;draw();};tabs.append(tab);
    }
    if(selection)tabs.append(action('Clear '+selection.value,()=>{selection=null;draw();}));
    for(const v of pages[pageIndex]?.visuals || []){
      const card=node('article');card.append(node('h2',v.title));cards.append(card);
      const breakdown=v.kind==='kpi'?v.breakdown:v.points;
      const points=selection?.field===v.x && breakdown?breakdown.filter(pt=>pt.x===selection.value):v.points;
      const plot=node('div');plot.className='shared-plot';
      const choose=value=>{selection=selection?.field===v.x && selection.value===value?null:{field:v.x,value};draw();};
      const interactive=typeof reportCategoryInteractive==='function' && reportCategoryInteractive(v.kind);
      const canPlot=engine && !['table','kpi'].includes(v.kind) && !reportPlotIssue(v,points);
      if(canPlot){
        card.append(plot);const chart=engine.init(plot,null,{renderer:'svg'});plots.push(chart);watch.observe(plot);
        chart.setOption(reportPlotOption(v,points));chart.on('click',event=>{if(interactive && v.x && event.data?.category!==undefined)choose(event.data.category);});
      }
      if(v.kind==='kpi')card.append(node('strong',typeof chartFormat==='function'?chartFormat(points[0]?.value,v.format):String(points[0]?.value ?? '—')));
      const detail=node('details');detail.open=!canPlot && v.kind!=='kpi';detail.append(node('summary','View values'));
      const table=node('table'),header=table.createTHead().insertRow();
      for(const title of [v.x || 'Category',...(v.series?[v.series]:[]),v.y || 'Value']) header.append(node('th',title));
      const body=table.createTBody();let shown=0;
      const more=action('Show more values',moreRows);
      function moreRows(){
        for(const pt of points.slice(shown,shown+100)){
          const row=body.insertRow();
          row.insertCell().append(v.x && interactive?action(pt.x || '(blank)',()=>choose(pt.x)):node('span',pt.x || 'Total'));
          if(v.series)row.insertCell().textContent=pt.series;
          row.insertCell().textContent=typeof chartFormat==='function'?chartFormat(pt.value,v.format):String(pt.value ?? '—');
        }
        shown+=100;more.hidden=shown>=points.length;
      }
      moreRows();detail.append(table,more);card.append(detail);
    }
  }
  draw();window.addEventListener('pagehide',()=>{watch.disconnect();});
  window.addEventListener('pageshow',event=>{if(event.persisted)draw();});
}
function sharedNote(data) {
  const area=node('section');
  const autosave=node('input');autosave.type='checkbox';autosave.setAttribute('role','switch');
  const toggle=node('label','Autosave');toggle.className='note-autosave';toggle.append(autosave);
  const pref='synchronous.officeAutosave';
  autosave.checked=true;
  try {autosave.checked=localStorage.getItem(pref)!=='false';} catch {}
  let timer,writing,conflict=false;
  function schedule() {
    clearTimeout(timer);
    if(accepting && autosave.checked && !writing && !conflict && dirty()) timer=setTimeout(()=>saveNote().catch(error=>{statusLine.textContent=error.message;}),1500);
  }
  autosave.onchange=()=>{try{localStorage.setItem(pref,String(autosave.checked));}catch{} schedule();};
  window.addEventListener('storage',event=>{if(event.key===pref){autosave.checked=event.newValue!=='false';schedule();}});
  area.append(toggle);
  const body=field('Note','textarea',data.note.body,area); body.className='body-input'; body.maxLength=60000;
  const checklist=node('div'); area.append(checklist);
  function row(item) {
    const label=node('div'); label.className='check'; label.dataset.id=item.id;
    const box=node('input'); box.type='checkbox'; box.checked=item.done; box.setAttribute('aria-label','Completed');
    const text=node('input'); text.type='text'; text.value=item.text; text.maxLength=1000; text.setAttribute('aria-label','Checklist item');
    label.append(box,text,action('Remove',()=>{label.remove();schedule();})); checklist.append(label);
    return text;
  }
  function load(d) {body.value=d.note.body; checklist.replaceChildren(); d.note.items.forEach(row); data.revision=d.revision;}
  load(data);
  const compare=node('div'); compare.className='compare';
  let base=JSON.stringify(data.note),accepting=true;
  function read() {return {body:body.value,items:[...checklist.children].map(el=>({id:el.dataset.id,text:el.querySelector('[type=text]').value,done:el.querySelector('[type=checkbox]').checked})).filter(item=>item.text.trim())};}
  const dirty=()=>JSON.stringify(read())!==base;
  area.addEventListener('input',event=>{if(event.target!==autosave)schedule();});
  window.addEventListener('beforeunload',ev=>{if(dirty()) ev.preventDefault();});
  async function latest(quiet=false) {
    const next=await api('item');
    if (next.revision<=data.revision) {if(!quiet)statusLine.textContent='You have the latest version.'; return;}
    if (!dirty()) {load(next); base=JSON.stringify(next.note); conflict=false; statusLine.textContent='Loaded the latest note.'; return;}
    conflict=true;clearTimeout(timer);
    compare.replaceChildren(node('h2','Latest saved note'),node('pre',[next.note.body,...next.note.items.map(i=>(i.done?'☑ ':'☐ ')+i.text)].join('\n')),
      action('Use latest version',()=>{load(next);base=JSON.stringify(next.note);conflict=false;compare.replaceChildren();statusLine.textContent='Loaded the latest note.';}),
      action('Keep my draft for merging',()=>{data.revision=next.revision;base=JSON.stringify(next.note);statusLine.textContent='Merge the changes above into your draft, then save.';}));
  }
  async function saveNote() {
    clearTimeout(timer);
    if(!accepting)throw Error('The owner has paused shared edits.');
    if(writing) await writing;
    if(!dirty()) return;
    const note=read();
    writing=api('note',{revision:data.revision,note}).then(result=>{
      data.revision=result.revision;base=JSON.stringify(note);compare.replaceChildren();
      conflict=false;statusLine.textContent='Shared note saved.';
    });
    try {await writing;}
    catch(error){if(error.status===409) await latest();throw error;}
    finally {writing=undefined;}
    schedule();
  }
  area.append(action('Add checklist item',()=>row({id:crypto.randomUUID(),text:'',done:false}).focus()),
    action('Save shared note',saveNote),action('Refresh note',async()=>{if(writing)await writing;await latest();}),compare);
  content.append(area);
  const subscribe=()=>watchShareActivity(access,update=>{
    if(update.changed)return;
    if(accepting!==update.accepting){
      accepting=update.accepting;
      schedule();
      if(!accepting)statusLine.textContent='The owner has paused shared edits.';
    }
    if(update.revision<=data.revision)return;
    // A save may notify viewers before the sender has received its own response.
    Promise.resolve(writing).catch(()=>{}).then(()=>{
      if(update.revision>data.revision)return latest(true);
    }).catch(error=>{statusLine.textContent=error.message;});
  },message=>{statusLine.textContent=message;});
  let stop=subscribe();
  window.addEventListener('pagehide',()=>stop());
  window.addEventListener('pageshow',event=>{if(event.persisted)stop=subscribe();});
}
function discussion(data, preview) {
  let point=null;
  const pinLabel=node('span');pinLabel.className='meta';
  function pin(x,y,text) {
    const marker=node('span',text);marker.className='review-pin';
    marker.style.left=(x*100)+'%';marker.style.top=(y*100)+'%';
    preview.append(marker);
  }
  if(preview && !data.readOnly) {
    preview.addEventListener('click',event=>{
      if(!accepting)return;
      const rect=preview.getBoundingClientRect();
      point={x:Math.max(0,Math.min(1,(event.clientX-rect.left)/rect.width)),y:Math.max(0,Math.min(1,(event.clientY-rect.top)/rect.height))};
      pinLabel.textContent='Location selected';preview.querySelector('.pending-pin')?.remove();
      pin(point.x,point.y,'+');preview.lastChild.classList.add('pending-pin');
    });
  }
  const section=node('section'); const list=node('ol');
  const isChat=data.item.type==='Chat';
  const heading=node('h2',isChat?'Conversation':'Review comments');
  function draw(messages) {
    preview?.querySelectorAll('.review-pin:not(.pending-pin)').forEach(el=>el.remove());
    list.replaceChildren(...messages.map((m,index)=>{
      const line=node('li');const by=node('span',m.name+' · '+new Date(m.at).toLocaleString());by.className='meta';
      if(m.point && preview){pin(m.point.x,m.point.y,String(index+1));by.prepend('#'+(index+1)+' · ');}
      line.append(by,node('p',m.text));return line;
    }));
  }
  draw(data.messages);section.append(heading,list);
  const accessNote=node('p');
  let accepting=data.accepting,posting=false;
  let post;
  function updateAccess(){
    if(post)post.disabled=posting || !accepting;
    accessNote.textContent=data.readOnly?'View only':accepting?'':isChat?'The owner has paused messages.':'The owner has paused comments.';
    accessNote.hidden=!accessNote.textContent;
  }
  if(!data.readOnly){
    const name=field('Display name','input','',section);name.maxLength=100;
    const text=field(isChat?'Message':'Comment','textarea','',section);text.maxLength=4000;
    if(preview)section.append(pinLabel);
    let pending;
    post=node('button',isChat?'Send message':'Post comment');post.type='button';
    post.onclick=async()=>{
      if(posting || !accepting)return;
      if(!name.value.trim())return name.focus();
      if(!text.value.trim())return text.focus();
      if(!pending || pending.name!==name.value || pending.text!==text.value || pending.point!==point){
        pending={id:crypto.randomUUID(),name:name.value,text:text.value,point};
      }
      posting=true;updateAccess();
      try{
        await api('messages',pending);
        if(text.value===pending.text)text.value='';
        if(point===pending.point){point=null;pinLabel.textContent='';preview?.querySelector('.pending-pin')?.remove();}
        pending=undefined;statusLine.textContent=isChat?'Message sent.':'Comment posted.';
      }catch(e){statusLine.textContent=e.message;}
      finally{posting=false;updateAccess();}
    };
    section.append(post);
  }
  updateAccess();section.append(accessNote);content.append(section);
  const subscribe=()=>watchShareActivity(access,update=>{
    draw(update.messages);accepting=update.accepting;updateAccess();
  },message=>{accepting=false;statusLine.textContent=message;updateAccess();});
  let stop=subscribe();
  window.addEventListener('pagehide',()=>stop());
  window.addEventListener('pageshow',event=>{if(event.persisted)stop=subscribe();});
}
(async()=>{
  try {
    const data=await api('item'); const item=data.item;
    document.getElementById('title').textContent=item.name;document.title=item.name+' · Synchronous';
    if (item.type==='Form') {
      if(data.accepting) showForm(item,data.closesAt,data.schemaRevision);
      else content.append(node('p','The owner has closed this form to responses.'));
      return;
    }
    let preview;
      if(item.image){const img=node('img');img.src='data:image/png;base64,'+item.image;img.alt=item.name+' preview';preview=node('div');preview.className='shared-preview';preview.append(img);content.append(preview);if(data.accepting) content.append(node('p','Click the preview to attach a comment to a location.'));}
    if (item.type==='Note') {
      if(data.accepting) sharedNote(data);
      else content.append(node('pre',[data.note.body,...data.note.items.map(i=>(i.done?'☑ ':'☐ ')+i.text)].join('\n')));
    }
    else {

      if(item.dashboard)await showSharedReport(item.dashboard);
      if(item.preview) content.append(node('pre',item.preview));
      if(item.ext) content.append(action('Download '+item.ext.toUpperCase(),async ()=>{
        const blob=await api('file');const url=URL.createObjectURL(blob);const a=node('a');
        a.href=url;a.download=item.name+'.'+item.ext;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
      }));
    }
    discussion(data,preview);
  } catch(e){document.getElementById('title').textContent='Unable to open shared file';statusLine.textContent=e.message;}
  finally {content.removeAttribute('aria-busy');document.getElementById('file-loading').remove();}
})();
window.addEventListener('hashchange',()=>location.reload());
