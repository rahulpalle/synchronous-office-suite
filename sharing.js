// Access keys stay in the publisher's browser, separate from exports and file copies.
function shareKey(file) { return 'synchronous.share.'+file.id; }
function fileBase64(blob) {
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(reader.result.split(',')[1]);
    reader.onerror=()=>reject(Error('Could not read the saved file.'));
    reader.readAsDataURL(blob);
  });
}
// OpenDocument files may contain a first-page preview. Read only that ZIP entry.
async function packagePreview(blob) {
  const archive=await readOfficeArchive(blob);
  for(const path of ['Thumbnails/thumbnail.png','docProps/thumbnail.png']){
    const image=await archive.read(path,1024*1024);
    if(image)return fileBase64(image);
  }
}
function shareNoteValue(file) {
  return {body:file.content || '',items:(file.note?.items || []).map(({id,text,done})=>({id,text,done:Boolean(done)}))};
}
async function sketchImage(strokes) {
        const svg=drawingSvg(strokes);svg.setAttribute('xmlns','http://www.w3.org/2000/svg');svg.setAttribute('width','720');svg.setAttribute('height','420');
        const url=URL.createObjectURL(new Blob([svg.outerHTML],{type:'image/svg+xml'}));
        try {const img=new Image();img.src=url;await img.decode();const canvas=document.createElement('canvas');canvas.width=720;canvas.height=420;
          const ctx=canvas.getContext('2d');ctx.fillStyle='#000';ctx.fillRect(0,0,720,420);ctx.drawImage(img,0,0);
          return canvas.toDataURL('image/png').split(',')[1];} finally {URL.revokeObjectURL(url);}
}
async function publishedFile(file) {
  const item={type:file.type,name:file.name};
  if(file.type==='Form') {
    item.description=file.content.description || '';
    if(validFormBrand(file.content.brand))item.brand=file.content.brand;
    item.fields=file.content.fields || (file.content.questions || []).map((label,index)=>({id:'question-'+index,label,type:'text',options:[]}));
  } else if(file.type==='Note') {item.note=shareNoteValue(file);if(file.note?.sketch?.length)item.image=await sketchImage(file.note.sketch);}
  else if(nativeExport[file.type]) {
    const [,ext,,build]=nativeExport[file.type];
    const blob=file.officeBlob?await savedOfficeBlob(file):build(file);
    if(blob.size>16*1024*1024) throw Error('Share files up to 16 MiB.');
    item.ext=file.officeExtension || ext;item.bytes=await fileBase64(blob);
    item.preview=file.officeExcerpt || '';
    if (!file.officeBlob) {
      if(file.type==='Doc') item.preview=documentContent(file).textContent;
      if(file.type==='Sheet') item.preview=workbookSheets(file.content)[0].rows.map(row=>row.join('\t')).join('\n');
      if(file.type==='Slide') item.preview=file.content.map(([title,body,,right])=>[title,body,right].filter(Boolean).join('\n')).join('\n\n');
    }
    if(file.type==='Drawing' || file.type==='Slide'){
      try {const png=await packagePreview(blob);if(png?.startsWith('iVBORw0KGgo')) item.image=png;} catch {}
      if (file.type==='Drawing' && !file.officeBlob && !item.image) {
        item.image=await sketchImage(file.content || []);
      }
    }
  } else if(file.type==='Chat') item.preview=file.content.map(messageText).join('\n');
  else if(file.type==='Chart') {
    const report=file.content;
    item.dashboard=report.pages.map(page=>{
      const rows=chartFilteredRows(report,page);
      return {name:page.name,visuals:page.visuals.map(v=>{
        const measure=report.measures?.find(measure=>measure.id===v.measure);
        const panels=chartFacets(report,v,rows);
        const visual={title:chartTitle(v,report),kind:v.kind,x:v.x,y:measure?.name || v.y,series:reportUsesSeries(v.kind)?v.series:'',
          ...(v.kind==='gauge' && v.target?{target:v.target}:{}),
          format:v.format || 'Number',palette:v.palette,points:panels?[]:chartGroups(report,v,rows)};
        if(reportSecondary(v.kind))visual.secondary=v.secondary || '';
        if(v.kind==='candlestick' && v.ohlc)visual.ohlc={...v.ohlc};
        if(v.appearance)visual.appearance=v.appearance;
        if(v.analytics)visual.analytics=v.analytics;
        if(panels)visual.panels=panels;
        if(v.kind==='kpi' && v.x && page.visuals.some(other=>other.kind!=='kpi' && other.x===v.x))
          visual.breakdown=chartGroups(report,{...v,kind:'table',series:''},rows);
        return visual;
      })};
    });
  }
  else if(isContainer(file)) {
    item.preview=[...(file.tasks || []).map(t=>[t.status,t.title,t.assignee,t.due].filter(Boolean).join(' · ')),
      ...files.filter(f=>f.parent===file.id && !f.trash).map(f=>f.type+' · '+f.name)].join('\n');
  }
  if(item.preview) item.preview=item.preview.slice(0,100000);
  return item;
}
async function shareRequest(keys,method='GET',body,{signal}={}) {
  const res=await fetch('/api/shares/'+keys.id,{method,signal,headers:{Authorization:'Bearer '+keys.owner,...(body?{'Content-Type':'application/json'}:{})},body:body?JSON.stringify(body):undefined});
  const result=await res.json();
  if(!res.ok) throw Object.assign(Error(result.error || 'Sharing failed.'),{status:res.status});
  return result;
}
function managePublishedShare(file) {
  const dialog=$('file-action-dialog'), body=$('file-action-body');
  $('file-action-title').textContent='Share · '+file.name;
  const area=element('div','','share-manager');
  const info=element('p');info.setAttribute('role','status');
  body.replaceChildren(area,info);dialog.showModal();
  const key=shareKey(file);
  let keys=JSON.parse(workspaceStorage.getItem(key) || 'null');
  function run(label,fn) {
    const action=button(label,async ()=>{
      action.disabled=true;info.textContent='';
      try {await fn();} catch(e){info.textContent=e.message;}
      finally {action.disabled=false;}
    });
    area.append(action);
  }
  function apply(fn) {
    const current=files.find(f=>f.id===file.id && !f.trash);
    if(!current) throw Error('Reopen the saved file.');
    if(activeEditor?.readFile().id===current.id && activeEditor.dirty()) throw Error('Save your open edits before applying shared changes.');
    const next={...fn(current),updated:Date.now()};
    if(!save(withResponseTasks(current,next,files.map(f=>f.id===current.id?next:f)))) throw Error('Changes could not be saved.');
    if(activeEditor?.readFile().id===current.id) {closeEditor();openWorkspaceFile(files.find(f=>f.id===current.id));}
  }
  function createControls() {
    const explanation={Chart:'Publish an interactive snapshot of the report pages and their filtered chart values. Readers can explore the figures and tables.',Note:'Anyone with the link can edit the shared note and checklist. You can bring those changes back here.',Form:'Anyone with the link can submit this version of the form. Responses are visible to you.',Chat:'Anyone with the link can read this saved conversation and post new messages.',Folder:'Share the names of the items in this folder and collect review comments.',Project:'Share the current task board and file names and collect review comments.'};
    area.replaceChildren(element('p',explanation[file.type] || 'Anyone with the link can download this saved version and leave review comments.'));
    run('Create share link',async()=>{
      const current=files.find(f=>f.id===file.id && !f.trash);
      if(!current) throw Error('Save this file first.');
      const data=await publishedFile(current);
      // Claim the management key synchronously before the network round trip so retries use the same link.
      const claim=()=>{
        keys=JSON.parse(workspaceStorage.getItem(key) || 'null') || {id:crypto.randomUUID(),owner:crypto.randomUUID()};
        workspaceStorage.setItem(key,JSON.stringify(keys));
      };
      if(navigator.locks) await navigator.locks.request(key,claim);else claim();
      await shareRequest(keys,'PUT',data);window.dispatchEvent(new Event('workspace-share-change'));await refresh();
    });
  }
  async function refresh() {
    if(!keys) return createControls();
    let remote;
    try {remote=await shareRequest(keys);} catch(e) {
      if(e.status!==404) throw e;
      createControls();return;
    }
    area.replaceChildren();
    const link=field('Recipient link','input',remote.url,area);link.readOnly=true;link.onclick=()=>link.select();
    if (['localhost','127.0.0.1'].includes(new URL(remote.url).hostname)) area.append(element('p','This link opens on this computer. A hosted sharing origin enables access from other devices.'));
    run('Copy link',async()=>{link.select();await navigator.clipboard.writeText(remote.url);info.textContent='Link copied.';});
    const open=element('a','Open shared '+file.type.toLowerCase());open.href=remote.url;open.target='_blank';open.rel='noopener noreferrer';area.append(open);
    if(remote.viewUrl) {
      const viewer=field('View-only link','input',remote.viewUrl,area);viewer.readOnly=true;viewer.onclick=()=>viewer.select();
      run('Copy view-only link',async()=>{viewer.select();await navigator.clipboard.writeText(remote.viewUrl);info.textContent='View-only link copied.';});
    }
    run('Refresh activity',refresh);
    if(file.type==='Chart')run('Publish updated report',async()=>{
      const latest=files.find(item=>item.id===file.id && !item.trash);
      if(!latest)throw Error('Save the report before publishing updates.');
      if(activeEditor?.readFile().id===latest.id && activeEditor.dirty())throw Error('Save report changes before publishing.');
      const {dashboard}=await publishedFile(latest);
      await shareRequest(keys,'POST',{dashboard});
      info.textContent='Updated report published to the same links.';
    });
    const changeLabel=file.type==='Form'?'responses':file.type==='Note'?'edits and comments':file.type==='Chat'?'messages':'comments';
    run((remote.paused?'Resume ':'Pause ')+changeLabel,async()=>{
      await shareRequest(keys,'POST',{accepting:remote.paused});await refresh();
    });
    if(file.type==='Form') {
      run('Publish updated form',async()=>{
        const latest=files.find(item=>item.id===file.id && !item.trash);
        if(!latest)throw Error('Save the form before publishing updates.');
        if(activeEditor?.readFile().id===latest.id && activeEditor.dirty())throw Error('Save form changes before publishing.');
        const {fields,description,brand}=await publishedFile(latest);
        await shareRequest(keys,'POST',{form:{fields,description,brand:brand ?? null}});await refresh();
        info.textContent='Updated form published to the same link.';
      });
      const closes=field('Close responses at','input','',area);
      closes.type='datetime-local';
      if(remote.closesAt)closes.value=calendarTime(new Date(remote.closesAt),false);
      run('Save closing time',async()=>{
        const date=new Date(closes.value).getTime();
        if(!Number.isFinite(date) || date<=Date.now())throw Error('Choose a future closing time.');
        await shareRequest(keys,'POST',{closesAt:date});
        await refresh();info.textContent='Closing time saved.';
      });
      if(remote.closesAt) {
        area.append(element('p',(remote.closesAt<=Date.now()?'Collection ended ':'Collection closes ')+new Date(remote.closesAt).toLocaleString()+'.'));
        run('Remove closing time',async()=>{
          await shareRequest(keys,'POST',{closesAt:null});await refresh();info.textContent='Closing time removed.';
        });
      }
      area.append(element('p',remote.responses.length+' shared responses'));
      if(remote.responses.length) run('Import shared responses',()=>{
        let count=0;
        apply(f=>{
          const existing=f.content.responses || [], ids=new Set(existing.map(r=>r.id));
          const fresh=remote.responses.filter(r=>!ids.has(r.id));count=fresh.length;
          return {...f,content:{...f.content,responses:[...existing,...fresh]}};
        });
        info.textContent=count+' new responses imported.';
      });
    } else {
      if(file.type==='Note') {
        run('Bring shared note into Notes',async()=>{
          const f=files.find(f=>f.id===file.id);if(!f || f.trash) throw Error('Restore the note before applying edits.');
          const local=JSON.stringify(shareNoteValue(f));
          if(local===JSON.stringify(remote.note)) {info.textContent='Notes already match.';return;}
          const fingerprint=async text=>archiveHex(await archiveHash(new Blob([text])));
          const replace=local===JSON.stringify(remote.item.note) || await fingerprint(local)===keys.syncedNote;
          const patch={content:remote.note.body,note:{...f.note,items:remote.note.items}};
          if(replace) {
            apply(cur=>{if(JSON.stringify(shareNoteValue(cur))!==local) throw Error('The note changed. Refresh and try again.');return {...cur,...patch};});
            keys.syncedNote=await fingerprint(JSON.stringify(remote.note));workspaceStorage.setItem(key,JSON.stringify(keys));
          }
          else {
            const copy={...create('Note',f.name+' · shared revision '+remote.revision),...patch,parent:f.parent};
            copy.id='shared-note-'+keys.id+'-'+remote.revision;
            if(!files.some(item=>item.id===copy.id) && !save([...files,copy])) throw Error('Could not save the shared copy.');
          }
          info.textContent=replace?'Shared changes saved to Notes.':'Your local edits were preserved. The shared version was saved as a new note.';
        });
        if(remote.noteHistory?.length) {
          const revision=field('Shared note history','select','',area);
          for(const {revision:number,at} of [...remote.noteHistory].reverse()){
            revision.add(new Option('Revision '+number+(at?' · '+new Date(at).toLocaleString():''),String(number)));
          }
          run('Restore shared revision',async()=>{
            const number=Number(revision.value);
            if(!await workspaceConfirm('Restore revision '+number+' to the shared note?', 'Restore revision'))return;
            await shareRequest(keys,'POST',{restoreNoteRevision:number,baseRevision:remote.revision});
            await refresh();
            info.textContent='Shared note restored.';
          });
        }
      }
      const messages=element('ol','','review-comments');
      for(const m of remote.messages) messages.append(element('li',m.name+' · '+m.text));
      area.append(element('h3',file.type==='Chat'?'Messages':'Review comments'),messages);
      if(file.type==='Chat' && remote.messages.length) run('Import new messages',()=>{
        let count=0;
        apply(f=>{const used=new Set(f.sharedMessageIds || []),fresh=remote.messages.filter(m=>!used.has(m.id));count=fresh.length;
          return {...f,content:[...f.content,...fresh.map(m=>m.name+' · '+m.text)],sharedMessageIds:[...used,...fresh.map(m=>m.id)]};});
        info.textContent=count+' messages imported.';
      });
    }
    run('Revoke link',async()=>{
      if(!await workspaceConfirm('Revoke this link and delete its shared copy, comments and collected responses?', 'Revoke link')) return;
      await shareRequest(keys,'DELETE');workspaceStorage.removeItem(key);window.dispatchEvent(new Event('workspace-share-change'));keys=null;createControls();info.textContent='Link revoked.';
    });
  }
  refresh().catch(e=>{info.textContent=e.message;run('Retry',refresh);});
}

async function revokeDeletedShares(items) {
  for (const item of items) {
    const key=shareKey(item);
    const keys=JSON.parse(workspaceStorage.getItem(key) || 'null');
    if (!keys) continue;
    try {await shareRequest(keys,'DELETE');}
    catch(e) {if(e.status!==404) throw e;}
    workspaceStorage.removeItem(key);
  }
}
