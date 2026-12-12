let meetingOrigin = null;
function isLocalRoom(url) {
  return url.protocol === 'http:' && ['localhost','127.0.0.1'].includes(url.hostname) && url.pathname === '/call.html' &&
    /^#[a-f0-9-]{36}$/i.test(url.hash);
}
function newMeetingLink() {
  return new URL('/call.html#' + crypto.randomUUID(),meetingOrigin || location.origin).href;
}
async function loadSynchronousMeetingOrigin(cancel) {
  const timeout=AbortSignal.timeout(8000);
  const signal=cancel?AbortSignal.any([cancel,timeout]):timeout;
  const response=await fetch('/api/meeting-settings',{cache:'no-store',signal});
  if(!response.ok)throw Error('Meeting service unavailable. Try again or enter a meeting URL.');
  const config=await response.json();
  meetingOrigin=config.origin || location.origin;
  if(!safeMeetingUrl(newMeetingLink()))throw Error('The meeting service needs a secure address.');
}
async function createSynchronousRoom() {
  await loadSynchronousMeetingOrigin();
  return newMeetingLink();
}
function meetingRoomId(link) {
  try{
    const target=new URL(link);
    if(target.pathname==='/call.html' &&
      /^#[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i.test(target.hash))return target.hash.slice(1);
  }catch{}
}
async function reserveScheduledRoom(record, signal) {
  const room=meetingRoomId(record.url);
  if(!room || record.meetingArchiveAccess)return;
  const target=new URL(record.url);
  if(!meetingOrigin)await loadSynchronousMeetingOrigin(signal);
  if(target.origin===location.origin && target.origin!==meetingOrigin){
    throw Error('This invite points to the workspace. Create a new Synchronous meeting link to use the configured meeting server.');
  }
  if(target.origin!==(meetingOrigin || location.origin))return;
  const secret=crypto.randomUUID();
  const response=await fetch('/api/meetings/'+room+'/reserve',{
    method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({secret}),signal:signal?AbortSignal.any([signal,AbortSignal.timeout(8000)]):AbortSignal.timeout(8000)
  });
  const result=await response.json().catch(()=>({}));
  if(!response.ok)throw Error(result.error || 'Could not reserve the meeting archive.');
  record.meetingArchiveAccess=secret;
}
function organizerMeetingLink(record) {
  return meetingRoomId(record.url) && record.meetingArchiveAccess
    ? record.url+'~'+record.meetingArchiveAccess
    : record.url;
}
function showAutomaticMeetingArchives(record,area) {
  const room=meetingRoomId(record.url);
  if(!room || !record.meetingArchiveAccess)return;
  const section=element('section','','meeting-archives');
  const status=element('p');status.setAttribute('role','status');
  const items=element('div','','record-actions');
  const refresh=button('Refresh meeting materials',load);
  section.append(element('h3','Saved meeting materials'),refresh,status,items);
  area.append(section);
  const address='/api/meetings/'+room+'/archive';
  const previews=[];
  let lifetime=new AbortController();
  const dialog=area.closest('dialog');
  dialog?.addEventListener('close',clearPreviews,{once:true});
  function clearPreviews(){
    lifetime.abort();
    for(const clear of previews.splice(0))clear();
  }
  async function read(suffix='',signal=lifetime.signal,timeout=30000){
    const response=await fetch(address+suffix,{headers:{'X-Meeting-Archive':record.meetingArchiveAccess},
      cache:'no-store',signal:AbortSignal.any([signal,AbortSignal.timeout(timeout)])});
    if(!response.ok)throw Error('Could not open saved meeting materials.');
    return response;
  }
  async function download(suffix,name){
    try{
      const blob=await (await read(suffix)).blob();
      downloadFile(name,blob.type,blob);
    }catch(error){status.textContent=error.message;}
  }
  async function load(){
    if(refresh.disabled)return;
    clearPreviews();
    lifetime=new AbortController();
    refresh.disabled=true;
    status.textContent='Checking meeting materials…';
    try{
      const {sessions}=await (await read()).json();
      status.textContent=sessions.length?'':'Materials appear here after a call ends.';
      items.replaceChildren();
      for(const session of sessions){
        const entry=element('details');
        const date=new Date(session.created);
        entry.append(element('summary',date.toLocaleString()));
        entry.append(button('Download notes, transcript, chat and files',()=>download('/'+session.id,record.title+' '+date.toISOString().slice(0,10)+'.zip')));
        const sessionPath='/'+session.id;
        const videoPane=element('div','','meeting-recording-preview');
        if(session.recordings.length){
          const controls=element('div','','meeting-preview-actions');
          const player=element('div');
          const show=meetingPreviewSlot(player,previews);
          controls.append(element('h4','Recordings'));
          for(const [index,recording] of session.recordings.entries()){
            const name='Recording '+(index+1);
            const play=button('Play '+name.toLowerCase(),()=>show(play,'Loading recording…',async(region,signal,setSource)=>{
              const content=await (await read(sessionPath+'/'+recording.file,signal,120000)).blob();
              const video=element('video');
              video.controls=true;video.playsInline=true;video.preload='metadata';
              video.setAttribute('aria-label',name);
              video.addEventListener('error',()=>{
                if(!signal.aborted)region.replaceChildren(element('p','This recording could not be played in this browser.'));
              },{once:true});
              setSource(video,content.slice(0,content.size,recording.extension==='mp4'?'video/mp4':'video/webm'));
              if(entry.open)video.play().catch(()=>{}); // Native controls are still available if autoplay is blocked.
            }));
            controls.append(play,button('Download '+name.toLowerCase(),()=>download(sessionPath+'/'+recording.file,
              record.title+' recording '+(index+1)+'.'+recording.extension)));
          }
          videoPane.append(controls,player);
        }
        const notes=element('div'), attachments=element('div','','meeting-attachment-pane');
        const discussion=element('div');
        const layout=element('div','','meeting-review-layout');
        layout.append(discussion,attachments);
        const view=button('Retry meeting details',async()=>{
          if(view.disabled)return;
          view.disabled=true;
          try{
            const saved=await (await read(sessionPath+'/summary')).json();
            notes.replaceChildren(element('h4','Notes'),element('pre',saved.notes || 'No notes'),
              element('h4','Transcript'),element('pre',saved.transcript || 'No transcript'),
              element('h4','Chat'),element('pre',saved.chat || 'No messages'));
            if(saved.files?.length){
              const list=element('div','','meeting-preview-actions'),viewer=element('div');
              const show=meetingPreviewSlot(viewer,previews);
              let archive;
              for(const file of saved.files){
                const open=button(file.name,()=>show(open,'Opening '+file.name+'…',async(region,signal,setSource)=>{
                  archive ||= await (await read(sessionPath,signal)).blob();
                  const zip=await readOfficeArchive(archive,{onlyMember:file.path});
                  const asset=await zip.read(file.path,file.size);
                  if(!asset)throw Error('Could not open '+file.name+'.');
                  await previewMeetingFile(file.name,asset,region,signal,setSource);
                }));
                list.append(open);
              }
              attachments.replaceChildren(element('h4','Assets'),list,viewer);
            }
            view.hidden=true;
          }catch(error){status.textContent=error.message;view.hidden=false;}
          finally{view.disabled=false;}
        });
        view.hidden=true;
        discussion.append(videoPane,view,notes);
        entry.addEventListener('toggle',()=>{
          if(!entry.open)videoPane.querySelector('video')?.pause();
          else if(!notes.childElementCount)view.click();
        });
        entry.append(layout);items.append(entry);
      }
    }catch(error){status.textContent=error.message;}
    finally{refresh.disabled=false;}
  }
  load();
}
function meetingPreviewSlot(host,cleanups){
  let current, selected;
  function clear(){
    host.querySelector('video')?.pause();
    current?.abort();
    if(selected){
      selected.setAttribute('aria-pressed','false');
      selected=null;
    }
    host.replaceChildren();
  }
  cleanups.push(clear);
  return async (trigger,message,render)=>{
    clear();
    selected=trigger;trigger.setAttribute('aria-pressed','true');
    current=new AbortController();
    const signal=current.signal;
    const status=element('p',message);status.setAttribute('role','status');
    host.replaceChildren(status);
    function setSource(view,blob,fragment=''){
      signal.throwIfAborted();
      const url=URL.createObjectURL(blob);
      signal.addEventListener('abort',()=>URL.revokeObjectURL(url),{once:true});
      view.src=url+fragment;
      host.replaceChildren(view);
    }
    try{await render(host,signal,setSource);}
    catch(error){
      if(!signal.aborted)host.replaceChildren(element('p',error.message || 'Preview unavailable.'));
    }
  };
}
async function previewMeetingFile(name,asset,region,signal,setSource){
  const extension=name.split('.').at(-1).toLowerCase();
  if(['txt','md','csv'].includes(extension)){
    const text=await asset.text();
    signal.throwIfAborted();
    const preview=extension==='csv'?meetingCsvPreview(text):element('pre',text || 'Empty file');
    region.replaceChildren(element('h5',name),preview);
    return;
  }
  const pdf=extension==='pdf'?asset:await officePreviewPdf(asset,extension,AbortSignal.any([signal,AbortSignal.timeout(90000)]));
  if(await pdf.slice(0,5).text()!=='%PDF-')throw Error('This file could not be rendered as a PDF.');
  const frame=element('iframe','','meeting-file-preview');
  frame.title=name+' preview';
  setSource(frame,pdf.slice(0,pdf.size,'application/pdf'),'#navpanes=0&view=FitH');
}
function meetingCsvPreview(text){
  try{
    const [columns,...rows]=parseCSV(text);
    const region=element('div');
    region.append(reportTable(columns.slice(0,40),rows.slice(0,200).map(row=>row.slice(0,40))));
    if(rows.length>200 || [columns,...rows].some(row=>row.length>40))region.append(element('p','Showing the first 200 rows and 40 columns.'));
    return region;
  }catch{return element('pre',text || 'Empty file');}
}
function meetingDestination(value) {
  const raw = value.trim();
  if (/^[a-z]{3}-[a-z]{4}-[a-z]{3}$/i.test(raw)) return 'https://meet.google.com/' + raw.toLowerCase();
  try {
    const url = new URL(raw);
    return safeMeetingUrl(url.href) && !url.username && !url.password ? url.href : '';
  } catch { return ''; }
}
function meetingAnchor(name,url) {
  const link = element('a',name,'join-meeting'); link.href = url; link.target = '_blank'; link.rel = 'noopener noreferrer';
  return link;
}
function renderMeetingLobby(host, toolbar, meetingSaved) {
  const {trigger,panel:options}=libraryPopup('New meeting',creationIcon('video'));
  trigger.classList.add('meeting-launch-trigger','page-create');
  options.classList.add('meeting-launch-options');
  const closeOptions=()=>{if(options.matches(':popover-open'))options.hidePopover();};
  const invite = element('div','','meeting-invite'); invite.hidden = true;
  const launch = ribbonTool('Start meeting','video',() => saveRoom(true),true);
  const later = ribbonTool('Create invite link','link',() => saveRoom(false),true);
  async function saveRoom(startNow) {
    const tab=startNow?window.open('','_blank'):null;
    if(tab)tab.opener=null;
    launch.disabled=later.disabled=true;
    try{
      const now=new Date(), end=new Date(now.getTime()+3600000);
      const record={id:crypto.randomUUID(),type:'meeting',title:'Instant meeting',
        when:calendarTime(now,false),end:calendarTime(end,false),allDay:false,url:await createSynchronousRoom()};
      await reserveScheduledRoom(record);
      const saved=persistRecords(recordsKey,workspaceRecords,[...workspaceRecords,record]);
      if(!saved){tab?.close();return;}
      workspaceRecords=saved;
      meetingSaved();
      closeOptions();
      trigger.focus({preventScroll:true});
      const organizer=organizerMeetingLink(record);
      if(tab && !tab.closed){tab.location.replace(organizer);return;}
      invite.hidden=false;invite.replaceChildren();
      const address=field('Meeting link','input',record.url,invite);address.readOnly=true;
      invite.append(button('Copy link',async()=>{
        try{await navigator.clipboard.writeText(record.url);}catch{address.select();}
      }),meetingAnchor('Start as host',organizer));
      if(isLocalRoom(new URL(record.url)))invite.append(element('p','This room is accessible on this computer.'));
    }catch(error){tab?.close();workspaceAlert(error.message || 'Could not create the meeting.');}
    finally{launch.disabled=later.disabled=false;}
  }
  if (workspaceHasServer) {
    options.append(launch,later);
  } else if (location.protocol === 'file:') {
    options.append(meetingAnchor('Open Synchronous Meetings','http://127.0.0.1:8080/#meetings'));
  }
  const google=meetingAnchor('Start in Google Meet','https://meet.new/');
  google.onclick=closeOptions;
  options.append(google);
  const providers = element('details','','meeting-providers');
  providers.append(element('summary','Other providers'),meetingAnchor('Google Meet','https://meet.google.com/'),meetingAnchor('Microsoft Teams','https://teams.microsoft.com/'),meetingAnchor('Zoom','https://zoom.us/join'));

  const join = element('form','','meeting-join');
  const address = element('input'); address.required = true; address.placeholder = 'Meeting link or Google Meet code'; address.setAttribute('aria-label',address.placeholder);
  address.oninput = () => address.setCustomValidity('');
  const submit = element('button','Join'); submit.type = 'submit';
  const joinMenu=libraryPopup('Join a meeting','link');
  join.append(address,submit);
  join.onsubmit = e => { e.preventDefault(); const link = meetingDestination(address.value); if (link) {
      meetingAnchor('Join meeting',link).click();joinMenu.panel.hidePopover();
    }
    else {address.setCustomValidity('Enter a valid meeting link or Google Meet code.');address.reportValidity();} };
  if (workspaceHasProviderAPI) providers.append(button('Calendar accounts',calendarAccounts));
  joinMenu.panel.append(join,providers);
  toolbar.append(trigger,options,joinMenu.trigger,joinMenu.panel);
  host.append(invite);
  if (workspaceStaticPreview) host.append(element('p','Live Synchronous meetings will be available when the meeting server is connected.'));
  return providers;
}
function openMeetingNote(record, title, body) {
  const previous = files.find(file => file.meetingId === record.id && !file.trash && file.type === 'Note' && !file.meetingArchiveKey);
  if (previous) { $('file-action-dialog').close(); openWorkspaceFile(previous); return; }
  const note = create('Note',title + ' · Meeting notes',body);
  note.meetingId = record.id;
  note.note = {labels:['Meetings'],items:[]};
  if (save([...files,note])) { $('file-action-dialog').close(); openWorkspaceFile(note); }
}

async function saveMeetingArchive(record,blob) {
  if(blob.size>30*1024*1024)throw Error('Choose a Synchronous meeting archive up to 30 MB.');
  const archive=await readOfficeArchive(blob);
  const metadata=await archive.read('meeting.json',4096);
  const notes=await archive.read('notes.txt',64000);
  if(!metadata || !notes)throw Error('Choose a ZIP downloaded with Download meeting archive.');
  let details;
  try{details=JSON.parse(await metadata.text());}catch{throw Error('Invalid meeting archive.');}
  const {version,room,created}=details || {};
  if(version!==1 || typeof room!=='string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i.test(room) ||
    typeof created!=='string' || !Number.isFinite(Date.parse(created))){
    throw Error('Invalid meeting archive.');
  }
  if(record.url){
    const link=new URL(record.url);
    if(link.pathname!=='/call.html' || link.hash.slice(1)!==room)throw Error('This archive belongs to a different meeting room.');
  }
  const digest=archiveHex(await archiveHash(blob));
  const existing=()=>files.find(file=>!file.trash && file.meetingId===record.id && file.meetingArchiveDigest===digest);
  const saved=existing();
  if(saved)return saved;
  const note=create('Note',record.title+' · Archive · '+new Date(created).toLocaleString(),await notes.text());
  const key=crypto.randomUUID();
  Object.assign(note,{meetingId:record.id,meetingArchiveKey:key,meetingArchiveDigest:digest,
    note:{labels:['Meetings'],items:[]}});
  await writeOfficeRevision(key,blob);
  let committed=false;
  try{
    const duplicate=existing();
    if(duplicate)return duplicate;
    if(!workspaceRecords.some(item=>item.id===record.id))throw Error('This meeting was removed.');
    if(!save([...files,note]))throw Error('The meeting archive could not be saved.');
    committed=true;
    if(window.betaAccount)await betaFlush();
    return note;
  }finally{if(!committed)await removeUnusedOfficeBlob(key).catch(()=>{});}
}

async function downloadMeetingArchive(file) {
  const blob=await readOfficeRevision(file.meetingArchiveKey);
  const url=URL.createObjectURL(blob), link=element('a');
  link.href=url;
  link.download=file.name+'.zip';
  link.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}

function renderMeetings(host) {
  const sources = new Map();
  let requestNumber = 0;
  const status = element('div','','calendar-warning');status.setAttribute('role','status');
  const bar = element('div','','library-toolbar');
  bar.setAttribute('role','group');bar.setAttribute('aria-label','Meeting controls');
  const periods=libraryPopup('Filter meetings','filter');
  const upcoming = button('Upcoming',() => { period = 'upcoming';periods.panel.hidePopover();refresh(); });
  const past = button('Past',() => { period = 'past';periods.panel.hidePopover();refresh(); });
  periods.panel.append(upcoming,past);
  const search = element('input');
  search.type = 'search';search.placeholder = 'Search meetings';search.setAttribute('aria-label',search.placeholder);
  let period = 'upcoming', sort=0;
  const schedule = ribbonTool('Schedule meeting','calendar',() => editRecord({type:'meeting'}));
  bar.append(toolbarSearch(search));
  host.append(bar);
  placePageSearch(bar);
  const providers=renderMeetingLobby(host,bar,draw);
  bar.append(schedule,ribbonTool('Refresh meetings','refresh',refresh),periods.trigger,periods.panel,
    ...toolbarChoiceMenu('Sort meetings','sort',['By period','Earliest first','Latest first','Title A–Z'],index=>{sort=index;draw();}),
    ...toolbarMore('More meeting actions', [
      ['Export agenda',()=>chartExportCsv('Meeting agenda',[
        ['Meeting','Start','End','Location'],...visibleMeetings().map(r=>[r.title,r.when,r.end,r.location])])],
      ['Open calendar',()=>navigate('Calendar')]
    ]));
  const list = element('div','','meeting-list');host.append(status,list);
  async function refresh() {
    const generation = ++requestNumber;
    sources.clear();status.replaceChildren();draw();
    if (!workspaceHasServer) return;
    try {
      const accounts = await cloudCalendarRequest('status');
      if (!list.isConnected || requestNumber !== generation) return;
      providers.querySelectorAll('[data-schedule-provider]').forEach(node => node.remove());
      const start = new Date(), end = new Date();
      if (period === 'upcoming') end.setDate(end.getDate() + 90); else start.setDate(start.getDate() - 90);
      const params = new URLSearchParams({start:start.toISOString(),end:end.toISOString()});
      await Promise.all(Object.keys(calendarNames).filter(p => accounts[p]?.connected).map(async provider => {
        const scheduleCloud = button(provider === 'google' ? 'Schedule Google Meet' : 'Schedule Teams meeting',() => {
          editCloudEvent(provider,null,new Date(),null,false,true);
        });
        scheduleCloud.dataset.scheduleProvider = provider;providers.append(scheduleCloud);
        try {
          const result = await cloudCalendarRequest(provider + '/events?' + params);
          if (!list.isConnected || requestNumber !== generation) return;
          sources.set(provider,result.events.filter(event => safeMeetingUrl(event.join)).map(event => ({
            provider,remote:event,title:event.title,when:event.start,end:event.end,allDay:event.allDay,guests:event.guests,url:event.join,location:event.location
          })));
          draw();
        } catch(error) {if (list.isConnected && requestNumber === generation) status.append(element('p',calendarNames[provider] + ' · ' + error.message));}
      }));
    } catch(error) {if (list.isConnected && requestNumber === generation) status.textContent = error.message;}
  }
  function visibleMeetings() {
    const now = new Date();
    const records = period === 'upcoming' ? localRecordsFor('Scheduled').filter(r => r.type === 'meeting') :
      localRecordsFor('Meetings').filter(r => calendarDate(r.end || r.when) < now).reverse();
    const query = search.value.trim().toLowerCase();
    return [...records,...[...sources.values()].flat()].sort((a,b) => sort===3 ? libraryCollator.compare(a.title,b.title) : (sort===1 || (!sort && period==='upcoming') ? 1 : -1) * (calendarDate(a.when) - calendarDate(b.when))).filter(record => [record.title,record.location,record.body,...(record.guests || [])].some(value => value?.toLowerCase().includes(query)));
  }
  function draw() {
    list.replaceChildren();
    upcoming.setAttribute('aria-pressed',String(period === 'upcoming'));past.setAttribute('aria-pressed',String(period === 'past'));
    const found=visibleMeetings(), query=search.value.trim();
    for (const record of found) {
      const row = element('div','','meeting-entry');
      const date = calendarDate(record.when);
      const stamp = element('time','','meeting-date');stamp.dateTime = record.when;
      stamp.append(element('small',date.toLocaleDateString(undefined,{month:'short'})),element('strong',String(date.getDate())));
      const open = button('',() => record.provider ? editCloudEvent(record.provider,record.remote) : editRecord(record),'meeting-entry-title');
      open.append(element('strong',record.title),element('small',record.allDay ? 'All day' : date.toLocaleTimeString(undefined,{hour:'numeric',minute:'2-digit'})));
      if (record.provider) open.append(element('small',calendarNames[record.provider]));
      row.append(stamp,open);
      if (safeMeetingUrl(record.url)) row.append(meetingAnchor(record.meetingArchiveAccess?'Start as host':'Join',organizerMeetingLink(record)));
      list.append(row);
    }
    if (!found.length) {
      const empty = element('div','','meeting-empty');
      empty.append(outlineIcon(query ? 'find' : 'calendar'),element('p',query ? 'No matching meetings.' : period === 'upcoming' ? 'No upcoming meetings' : 'No past meetings'));
      list.append(empty);
    }
  }
  search.oninput = draw;refresh();
}
