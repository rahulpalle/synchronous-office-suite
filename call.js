'use strict';
const byId = id => document.getElementById(id);
const [room,linkHostKey] = location.hash.slice(1).split('~');
const hostKey=linkHostKey || (history.state?.room===room ? history.state.hostKey : undefined);
if(linkHostKey)history.replaceState({room,hostKey:linkHostKey},'','#'+room);
const validRoom = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i.test(room);
let session, sharing, polling, generation = 0, hand = false, selectedPanel = '';
const peers = new Map();
const blockedPlayback = new Set();
const assets = new Map();
let roomInfo = {}, recording, waitingTicket, waitingGuests=[];
let recordingStopped, pendingRecording, savingRecording;
let recognition, captionTimer, latestCaption;
let savedNotes={text:'',revision:0}, notesConflict=false;
const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
const local = new MediaStream();
const preview = byId('preview');
const localVideo = byId('local-video');

const badge = document.createElement('span'); badge.className = 'badge'; preview.append(badge);
const say = message => {
  const inLobby=!byId('lobby').hidden;
  byId('status').textContent=inLobby?'':message;
  byId('join-status').textContent=inLobby?message:'';
  byId('join-status').hidden=!inLobby || !message;
};
let organizer=Boolean(hostKey);
function showJoinRole(){
  byId('join-title').textContent=organizer?'Start as host':'Join meeting';
  byId('join-submit').textContent=organizer?'Start meeting':'Join now';
  byId('meeting-access-option').hidden=byId('meeting-access-help').hidden=!organizer;
  byId('meeting-access-help').textContent=byId('meeting-access').value==='private'
    ? 'Guests wait for you to admit them.' : 'Anyone with the invite link can join once you start.';
}
byId('meeting-access').onchange=showJoinRole;
const glyphs = {
  lobby:'M3 21h15M6 21V3l10 2v16m-4-8h1m5-6 3 3-3 3m-2-3h5',
  lock:'M5 10h14v11H5zM8 10V7a4 4 0 0 1 8 0v3m-4 4v3',
  record:'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zM16 12a4 4 0 1 1-8 0 4 4 0 0 1 8 0z',
  audio:'M9 7a3 3 0 0 1 6 0v5a3 3 0 0 1-6 0zM5 12a7 7 0 0 0 14 0m-7 7v3m-4 0h8',
  video:'M3 6h12v12H3zM15 9l6-3v12l-6-3',screen:'M2 4h20v14H2zM8 21h8m-4-3v3m0-7V7m-3 3 3-3 3 3',
  hand:'M8 13V6a1.5 1.5 0 0 1 3 0v6-8a1.5 1.5 0 0 1 3 0v8-6a1.5 1.5 0 0 1 3 0v7-4a1.5 1.5 0 0 1 3 0v6a7 7 0 0 1-12 5l-5-6a1.6 1.6 0 0 1 2-2l3 2',
  people:'M15 8a3 3 0 1 1-6 0 3 3 0 0 1 6 0zM4 20v-2a6 6 0 0 1 12 0v2zm13-8a5 5 0 0 1 4 5',
  chat:'M21 11.5a9 9 0 0 1-13 8L3 21l1.3-5A9 9 0 1 1 21 11.5Z M8 11.5h.1m3.8 0h.1m3.8 0h.1',
  transcript:'M3 5h18v14H3zM10 10H6v4h4m8-4h-4v4h4',
  notes:'M5 3h14v18H5zM8 8h8m-8 4h8m-8 4h5',
  assets:'M3 7V5h7l2 2h9v12H3zM3 10h18',
  pin:'M8 3h8l-1 6 3 4v2H6v-2l3-4zM12 15v6',
  leave:'M2 15c4-9 16-9 20 0l-4 3-3-4H9l-3 4z'
};
function meetingIcon(key, slash=false) {
  const svg = document.createElementNS('http://www.w3.org/2000/svg','svg');
  svg.setAttribute('viewBox','0 0 24 24'); svg.setAttribute('aria-hidden','true');
  const path = document.createElementNS(svg.namespaceURI,'path'); path.setAttribute('d',glyphs[key]); svg.append(path);
  if(slash){
    const line=document.createElementNS(svg.namespaceURI,'path');
    line.setAttribute('d','M3 3l18 18');
    line.setAttribute('class','device-slash');
    svg.append(line);
  }
  return svg;
}
function control(key,label,action,group) {
  const button = document.createElement('button'); button.type = 'button'; button.id = key==='lobby'?'lobby-mode':key;
  button.setAttribute('aria-label',label); button.title = label;
  button.append(meetingIcon(key,key==='audio' || key==='video'));
  button.onclick = async () => { button.disabled = true; try { await action(); } catch (e) { say(e.message); } finally { button.disabled = false; } };
  byId(group).append(button); return button;
}
async function meetingResponse(action,owner,{headers={},...options}={}) {
  const response = await fetch('/api/meetings/' + room + '/' + action,{
    cache:'no-store',...options,
    headers:{...headers,...(owner ? {'X-Participant':owner.id,Authorization:'Bearer ' + owner.token} : {})}
  });
  if (!response.ok) {
    const result=await response.json().catch(()=>({}));
    throw Object.assign(Error(result.error || 'Meeting request failed.'),{status:response.status});
  }
  return response;
}
async function request(action,data,owner=session,options={}) {
  const response=await meetingResponse(action,owner,{
    method:data === undefined ? 'GET' : 'POST',headers:{'Content-Type':'application/json'},
    body:data === undefined ? undefined : JSON.stringify(data),...options
  });
  return response.json();
}
function localTrack(kind) { return local.getTracks().find(track => track.kind === kind); }
function state() { return {audio:!!localTrack('audio'),video:!!localTrack('video'),screen:!!sharing,hand}; }
function appearance(tile,name,flags) {
  tile.querySelector('video').classList.toggle('on',flags.video || flags.screen);
  tile.querySelector('.badge').textContent = name+(flags.screen ? ' · Presenting' : '');
  let indicators=tile.querySelector('.tile-indicators');
  if(!indicators){
    indicators=document.createElement('div');
    indicators.className='tile-indicators';
    for(const [kind,label] of [['audio','Microphone off'],['video','Camera off'],['hand','Hand raised']]){
      const mark=document.createElement('span');
      mark.dataset.indicator=kind;
      mark.title=label;
      mark.setAttribute('role','img');
      mark.setAttribute('aria-label',label);
      mark.append(meetingIcon(kind,kind!=='hand'));
      indicators.append(mark);
    }
    tile.append(indicators);
  }
  indicators.querySelector('[data-indicator=audio]').hidden=flags.audio;
  indicators.querySelector('[data-indicator=video]').hidden=flags.video;
  indicators.querySelector('[data-indicator=hand]').hidden=!flags.hand;
}
function people() {
  const names = session ? [[session.id,byId('name').value + ' (you)',state()], ...[...peers.values()].map(p => [p.id,p.name,p.state])] : [];
  byId('people').replaceChildren(...names.map(([id,name,flags]) => {
    const row = document.createElement('li'); row.textContent = name + (flags.hand ? ' · Hand raised' : '') + (roomInfo.host === id ? ' · Host' : ' · Participant');
    if (roomInfo.host === session?.id && id !== session.id) {
      const remove = document.createElement('button');remove.type='button';remove.textContent='Remove';
      remove.setAttribute('aria-label','Remove ' + name);
      remove.onclick = async () => { if (await workspaceConfirm('Remove ' + name + ' from this meeting?', 'Remove')) request('remove',{id}).catch(e => say(e.message)); };
      if(flags.audio) {
        const mute=document.createElement('button');mute.type='button';mute.textContent='Mute';mute.setAttribute('aria-label','Mute '+name);
        mute.onclick=()=>request('mute',{id}).catch(e=>say(e.message));row.append(mute);
      }
      row.append(remove);
    }
    return row;
  }));
}
async function syncState() {
  const flags = state();
  if (!flags.audio) stopSharingCaptions();
  renderTranscriptControls();
  appearance(preview,session ? byId('name').value + ' (you)' : 'You',flags);
  for (const key of Object.keys(flags)) byId(key).setAttribute('aria-pressed',String(flags[key]));
  byId('audio').title=flags.audio?'Mute microphone':'Unmute microphone';
  byId('video').title=flags.video?'Turn camera off':'Turn camera on';
  byId('hand').title=flags.hand?'Lower hand':'Raise hand';
  localVideo.srcObject = sharing ? new MediaStream([sharing]) : local.getTracks().length ? local : null;
  people();
  if (session) await request('state',flags);
}
async function refreshDevices() {
  if (!navigator.mediaDevices?.enumerateDevices) return;
  const list = await navigator.mediaDevices.enumerateDevices();
  for (const [id,kind] of [['mics','audioinput'],['cameras','videoinput']]) {
    const select = byId(id), selected = select.value;
    select.replaceChildren(new Option('System default',''));
    for (const item of list.filter(d => d.kind === kind && d.deviceId)) select.add(new Option(item.label || (id === 'mics' ? 'Microphone ' : 'Camera ') + select.length,item.deviceId));
    if ([...select.options].some(option => option.value === selected)) select.value = selected;
  }
}
async function broadcastTrack(kind) {
  const track = kind === 'video' && sharing ? sharing : localTrack(kind) || null;
  await Promise.all([...peers.values()].map(p => p.senders[kind]?.replaceTrack(track)));
}
async function toggleDevice(kind,change=false) {
  const old = localTrack(kind);
  if (!old || change) {
    const media = navigator.mediaDevices;
    if (!media?.getUserMedia) throw Error('A secure browser connection is required for this device.');
    const select = byId(kind === 'audio' ? 'mics' : 'cameras'), before = generation;
    const stream = await media.getUserMedia({[kind]:select.value ? {deviceId:{exact:select.value}} : true});
    if (generation !== before) { stream.getTracks().forEach(t => t.stop()); return; }
    const track = stream.getTracks()[0]; local.addTrack(track);
    track.onended = async () => { local.removeTrack(track); try { await broadcastTrack(kind); await syncState(); } catch(e) { say(e.message); } };
  }
  if (old) { local.removeTrack(old); old.stop(); }
  await broadcastTrack(kind); await syncState(); await refreshDevices();
}
async function toggleScreen() {
  if (sharing) { sharing.stop(); sharing = null; }
  else {
    if (!navigator.mediaDevices?.getDisplayMedia) throw Error('Screen sharing is unavailable in this browser.');
    const before = generation;
    const capture = await navigator.mediaDevices.getDisplayMedia({video:true});
    if (generation !== before) { capture.getTracks().forEach(t => t.stop()); return; }
    sharing = capture.getVideoTracks()[0];
    sharing.onended = () => { if (sharing) toggleScreen().catch(e => say(e.message)); };
  }
  await broadcastTrack('video'); await syncState();
}
function panel(which) {
  selectedPanel = selectedPanel === which ? '' : which;
  byId('waiting-list').hidden=selectedPanel!=='people' || !waitingGuests.length;
  byId('end-meeting').hidden=selectedPanel!=='people' || !session || roomInfo.host!==session.id;
  byId('side').hidden = !selectedPanel;
  byId('side-title').textContent = {chat:'Meeting chat',people:'Participants',transcript:'Transcript',notes:'Meeting notes',assets:'Assets'}[selectedPanel] || '';
  for (const name of ['chat','people','transcript','notes','assets']) {
    byId(name).hidden = selectedPanel !== name;
    byId(name+'-button').setAttribute('aria-pressed',String(selectedPanel === name));
  }
  if(selectedPanel==='chat'){
    byId('chat-button').removeAttribute('data-unread');
    const messages=byId('messages');
    messages.scrollTop=messages.scrollHeight;
  }
}

const logTime = new Intl.DateTimeFormat(undefined,{hour:'numeric',minute:'2-digit',second:'2-digit'});
function appendMeetingEntry(entry, live=false) {
  const chat=entry.type==='chat', log=byId(chat?'messages':'transcript-lines');
  const line=document.createElement('li'), speaker=document.createElement('strong'), time=document.createElement('time');
  const at=new Date(entry.at);
  time.dateTime=at.toISOString();
  time.textContent=logTime.format(at);
  speaker.textContent=entry.name;
  const text=document.createElement('div');
  text.textContent=entry.text;
  line.append(speaker,time,text);
  const atBottom=log.scrollHeight-log.scrollTop-log.clientHeight<44;
  log.append(line);
  if(log.childElementCount>(chat?100:500))log.firstElementChild.remove();
  if(atBottom)log.scrollTop=log.scrollHeight;
  byId(chat?'export-chat':'export-transcript').hidden=false;
  if(!live)return;
  if(chat && selectedPanel!=='chat' && entry.id!==session?.id)byId('chat-button').dataset.unread='';
  if(!chat){
    latestCaption=entry.name+': '+entry.text;
    renderLiveCaption();
    clearTimeout(captionTimer);
    captionTimer=setTimeout(()=>{latestCaption='';renderLiveCaption();},6500);
  }
}

function renderLiveCaption() {
  byId('live-caption').textContent=latestCaption || '';
  byId('live-caption').hidden=!latestCaption || !byId('show-live-captions').checked || !roomInfo.transcribing;
}

function renderTranscriptControls() {
  const hostControl=byId('transcription-host'), share=byId('transcription-share');
  hostControl.hidden=!session || roomInfo.host!==session.id;
  hostControl.textContent=roomInfo.transcribing?'Stop transcription':'Enable transcription';
  share.disabled=!roomInfo.transcribing || !SpeechRecognition || !localTrack('audio');
  share.setAttribute('aria-pressed',String(Boolean(recognition)));
  share.textContent=recognition?'Stop sharing my captions':'Share my captions';
  byId('transcript-indicator').hidden=!roomInfo.transcribing;
  byId('transcription-feedback').textContent=!roomInfo.transcribing?'The host can enable transcription.':
    !SpeechRecognition?'This browser can display shared captions. Speech recognition is unavailable here.':
    !localTrack('audio')?'Turn on your microphone to share your captions.':
    recognition?'You are sharing captions.':'Ready to share your captions.';
  renderLiveCaption();
}

function stopSharingCaptions() {
  const active=recognition;
  recognition=null;
  active?.abort();
}

function toggleCaptionSharing() {
  if(recognition){
    stopSharingCaptions();
    renderTranscriptControls();
    return;
  }
  if(!session || !roomInfo.transcribing || !localTrack('audio') || !SpeechRecognition)return;
  const owner=session, recognizer=new SpeechRecognition();
  recognizer.continuous=true;
  recognizer.lang=navigator.language;
  recognizer.onresult=event=>{
    if(session!==owner || recognition!==recognizer || !roomInfo.transcribing || !localTrack('audio'))return;
    for(let index=event.resultIndex;index<event.results.length;index++){
      const result=event.results[index];
      const text=result[0]?.transcript.trim().slice(0,1000);
      if(result.isFinal && text)request('caption',{text},owner).catch(error=>{
        if(session===owner && recognition===recognizer)say(error.message);
      });
    }
  };
  recognizer.onerror=()=>{
    if(recognition!==recognizer)return;
    stopSharingCaptions();
    renderTranscriptControls();
    byId('transcription-feedback').textContent='Speech recognition stopped. Check microphone permissions and try again.';
  };
  recognizer.onend=()=>{
    if(recognition!==recognizer)return;
    recognition=null;
    renderTranscriptControls();
  };
  recognizer.start();
  recognition=recognizer;
  renderTranscriptControls();
}

function receiveNotes(next) {
  if(next.revision<savedNotes.revision)return;
  const editor=byId('notes-text');
  const dirty=editor.value!==savedNotes.text;
  savedNotes={text:next.text,revision:next.revision};
  notesConflict=dirty && editor.value!==next.text;
  if(!notesConflict)editor.value=next.text;
  byId('notes-conflict').hidden=!notesConflict;
  byId('notes-latest').textContent=next.text || 'The saved notes are empty.';
  byId('notes-status').textContent=notesConflict?'Someone saved changes. Your draft is still here. Review and merge the latest notes before saving.':'';
  updateNotesActions();
}

function updateNotesActions() {
  byId('notes-save').disabled=!session || byId('notes-text').disabled || byId('notes-text').value===savedNotes.text;
  byId('notes-save').textContent=notesConflict?'Save merged notes':'Save notes';
  byId('export-notes').hidden=!byId('notes-text').value.trim() && !savedNotes.text.trim();
}

function exportMeetingText(name,text) {
  downloadMeetingBlob(name+'.txt',new Blob([text],{type:'text/plain;charset=utf-8'}));
}
function downloadMeetingBlob(name,blob) {
  const url=URL.createObjectURL(blob);
  const link=document.createElement('a');
  link.href=url;
  link.download=name;
  link.click();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function showAsset(asset) {
  if(assets.has(asset.id))return;
  assets.set(asset.id,asset);
  const item=document.createElement('li'), title=document.createElement('strong'), details=document.createElement('small');
  const download=document.createElement('button');
  title.textContent=asset.name;
  details.textContent=asset.by+' · '+Math.max(1,Math.round(asset.size/1024))+' KB';
  download.type='button';
  download.textContent='Download';
  download.setAttribute('aria-label','Download '+asset.name);
  download.onclick=async()=>{
    if(!session || download.disabled)return;
    download.disabled=true;
    const owner=session;
    try{
      const response=await meetingResponse('assets/'+asset.id,owner);
      const file=await response.blob();
      if(session===owner)downloadMeetingBlob(asset.name,file);
    }catch(error){byId('asset-status').textContent=error.message;}
    finally{download.disabled=false;}
  };
  item.append(title,details,download);
  byId('asset-list').append(item);
}
async function playRemoteMedia(member) {
  try {
    await member.tile.querySelector('video').play();
    blockedPlayback.delete(member.id);
  } catch(error) {
    if(error.name==='NotAllowedError' && peers.get(member.id)===member)blockedPlayback.add(member.id);
  }
  byId('enable-meeting-audio').hidden=!blockedPlayback.size;
}
byId('enable-meeting-audio').onclick=()=>{
  for(const id of blockedPlayback){
    const member=peers.get(id);
    if(member)playRemoteMedia(member);
  }
};
function addPeer(info,offering=false) {
  if (peers.has(info.id)) return peers.get(info.id);
  const pc = new RTCPeerConnection({iceServers:session.iceServers});
  const remote = new MediaStream(), tile = document.createElement('div'); tile.className = 'tile';
  const video = document.createElement('video'); video.autoplay = true; video.playsInline = true; video.srcObject = remote;
  const initial = document.createElement('span'); initial.className = 'initial'; initial.textContent = info.name.slice(0,1).toUpperCase();
  const caption = document.createElement('span'); caption.className = 'badge'; tile.append(video,initial,caption); byId('tiles').append(tile);
  const pin=document.createElement('button');
  pin.type='button';
  pin.className='tile-pin';
  pin.setAttribute('aria-pressed','false');
  pin.setAttribute('aria-label','Pin '+info.name+' in your view');
  pin.title='Pin in your view';
  pin.append(meetingIcon('pin'));
  pin.onclick=()=>{
    const pinned=pin.getAttribute('aria-pressed')==='true';
    pin.setAttribute('aria-pressed',String(!pinned));
    pin.title=pinned?'Pin in your view':'Return to gallery';
  };
  tile.append(pin);
  const member = {...info, pc, tile,offering,senders:{},pending:[],restartCount:0};
  for (const kind of offering ? ['audio','video'] : []) {
    const track = kind === 'video' && sharing ? sharing : localTrack(kind);
    const transceiver = pc.addTransceiver(track || kind,{direction:'sendrecv'});
    member.senders[kind] = transceiver.sender;
  }
  pc.ontrack = e => { remote.addTrack(e.track); playRemoteMedia(member); };
  pc.onicecandidate = e => { if (e.candidate && session) request('signal',{to:info.id,kind:'ice',value:e.candidate.toJSON()}).catch(e => say(e.message)); };
  pc.onconnectionstatechange = () => {
    tile.dataset.connection = pc.connectionState;
    if(pc.connectionState==='connected'){clearTimeout(member.restartTimer);member.restartTimer=null;member.restartCount=0;}
    else if(['disconnected','failed'].includes(pc.connectionState))scheduleIceRecovery(member);
  };
  peers.set(info.id,member); appearance(tile,info.name,info.state); people();
  return member;
}
// Only the peer that originated this connection reoffers, avoiding offer collisions.
function scheduleIceRecovery(member){
  if(!member.offering || member.restartTimer || !session || !navigator.onLine)return;
  if(member.restartCount>=3){say('Media connection to '+member.name+' was interrupted. Leave and rejoin to retry.');return;}
  const owner=session;
  member.restartTimer=setTimeout(async()=>{
    member.restartTimer=null;
    if(session!==owner || peers.get(member.id)!==member || !navigator.onLine)return;
    const pc=member.pc;
    try{
      member.restartCount++;
      if(pc.signalingState==='have-local-offer')await pc.setLocalDescription({type:'rollback'});
      if(pc.signalingState!=='stable')return;
      await pc.setLocalDescription(await pc.createOffer({iceRestart:true}));
      await request('signal',{to:member.id,kind:'offer',value:pc.localDescription},owner);
    }catch(e){if(session===owner)say('Reconnecting to '+member.name+'…');}
    finally{if(peers.get(member.id)===member && pc.connectionState!=='connected')scheduleIceRecovery(member);}
  },member.restartCount?5000*member.restartCount:2000);
}
window.addEventListener('online',()=>{
  for(const member of peers.values()){member.restartCount=0;scheduleIceRecovery(member);}
});
function removePeer(id) {
  const member = peers.get(id);
  blockedPlayback.delete(id);
  byId('enable-meeting-audio').hidden=!blockedPlayback.size;
  if (member) { clearTimeout(member.restartTimer);member.pc.close(); member.tile.remove(); peers.delete(id); people(); }
}
function roomControls(info) {
  roomInfo = info;
  const host = Boolean(session && info.host === session.id);
  const access=byId('meeting-access-status');
  access.hidden=!session;
  access.textContent=info.waitingRoom?'Private · Host approval':'Public link';
  if(host){byId('meeting-access').value=info.waitingRoom?'private':'public';showJoinRole();}
  byId('end-meeting').hidden=!host || selectedPanel!=='people';
  byId('lobby-mode').hidden=!host;
  byId('lobby-mode').setAttribute('aria-pressed',String(!!info.waitingRoom));
  byId('lock').hidden = !host;
  byId('lock').setAttribute('aria-pressed',String(!!info.locked));
  byId('record').hidden = !host || !window.MediaRecorder || !window.AudioContext;
  byId('record').setAttribute('aria-pressed',String(!!info.recording));
  byId('record-indicator').hidden = !info.recording;
  if(!info.transcribing){
    stopSharingCaptions();
    latestCaption='';
  }
  renderTranscriptControls();
  people();
}
async function toggleRecording() {
  if(recording || pendingRecording){await saveStoppedRecording();return;}
  const owner = session;
  await request('recording',{enabled:true});
  let stopped;
  recordingStopped=new Promise(resolve=>{stopped=resolve;});
  try {
    if(session!==owner){stopped();return;}
    recording = await captureMeeting(() => [...byId('tiles').querySelectorAll('.tile')],
      () => [...local.getAudioTracks(), ...[...peers.values()].flatMap(peer => peer.tile.querySelector('video').srcObject.getAudioTracks())],
      blob => {
        recording = null;
        if (session === owner) request('recording',{enabled:false}).catch(e => say(e.message));
        if(blob && owner.archiveEnabled)pendingRecording={owner,blob,id:crypto.randomUUID()};
        stopped();
        recordingStopped=null;
        say(blob ? 'Recording ready to download.' : 'No recording data was captured.');
      });
    if (session !== owner) recording.stop();
  } catch(error) {
    stopped();recordingStopped=null;
    if (session === owner) await request('recording',{enabled:false});
    throw error;
  }
}
async function saveStoppedRecording() {
  if (recording && recording.state!=='inactive')recording.stop();
  if(recordingStopped)await recordingStopped;
  if(savingRecording)return savingRecording;
  const item=pendingRecording;
  if(!item || session!==item.owner)return;
  say('Saving recording to the meeting…');
  savingRecording=meetingResponse('recording-file/'+item.id,item.owner,{
    method:'POST',headers:{'Content-Type':item.blob.type.split(';')[0]},body:item.blob,signal:AbortSignal.timeout(120000)
  }).then(()=>{
    pendingRecording=null;
    say('Recording saved to the meeting.');
  }).finally(()=>{savingRecording=null;});
  return savingRecording;
}
async function handleEvent(event) {
  if(event.type==='lobby') {
    waitingGuests=event.guests;
    const list=byId('waiting-list');
    list.replaceChildren();list.hidden=selectedPanel!=='people' || !waitingGuests.length;
    if(waitingGuests.length) {
      const title=document.createElement('h3');title.textContent='Waiting room';list.append(title);
      say(waitingGuests.length+' waiting to join');if(selectedPanel!=='people')panel('people');
    } else say('');
    for(const guest of waitingGuests) {
      const line=document.createElement('div');line.textContent=guest.name;
      for(const action of ['Admit','Decline']) {
        const b=document.createElement('button');b.type='button';b.textContent=action;b.setAttribute('aria-label',action+' '+guest.name);
        b.onclick=()=>request(action.toLowerCase(),{id:guest.id}).catch(e=>say(e.message));line.append(b);
      }
      list.append(line);
    }
    return;
  }
  if(event.type==='mute') {
    const track=localTrack('audio');
    if(track) {local.removeTrack(track);track.stop();await broadcastTrack('audio');await syncState();say('The host muted your microphone.');}
    return;
  }
  if (event.type === 'room') {roomControls(event);return;}
  if (event.type === 'ended') {
    leave();
    say(event.archived?'Meeting ended. Materials were saved to the organizer’s meeting.':'The host ended the meeting.');
    return;
  }
  if (event.type === 'removed') {leave();say('The host removed you from the meeting.');return;}
  if (event.type === 'joined') { addPeer(event.peer); return; }
  if (event.type === 'left') { removePeer(event.id); return; }
  if (event.type === 'chat' || event.type === 'caption') {appendMeetingEntry(event,true);return;}
  if (event.type === 'notes') {receiveNotes(event);return;}
  if (event.type === 'asset') {showAsset(event.asset);return;}
  const member = peers.get(event.id); if (!member) return;
  if (event.type === 'state') { member.state = event.state; appearance(member.tile,member.name,member.state); people(); return; }
  if (event.type !== 'signal') return;
  const pc = member.pc;
  if (event.kind === 'ice') {
    const fragment=event.value.usernameFragment;
    if(pc.remoteDescription && (!fragment || pc.remoteDescription.sdp.includes('a=ice-ufrag:'+fragment+'\r\n')))await pc.addIceCandidate(event.value);
    else if(member.pending.length<128)member.pending.push(event.value);
  } else {
    await pc.setRemoteDescription(event.value);
    for(const candidate of member.pending.splice(0)){
      if(!candidate.usernameFragment || pc.remoteDescription.sdp.includes('a=ice-ufrag:'+candidate.usernameFragment+'\r\n'))await pc.addIceCandidate(candidate);
    }
    if (event.kind === 'offer') {
      // Attach to the transceivers negotiated by the offer, including when both devices are off.
      for (const transceiver of pc.getTransceivers()) {
        const kind = transceiver.receiver.track.kind;
        member.senders[kind] = transceiver.sender;
        transceiver.direction = 'sendrecv';
        await transceiver.sender.replaceTrack(kind === 'video' && sharing ? sharing : localTrack(kind) || null);
      }
      await pc.setLocalDescription(await pc.createAnswer());
      await request('signal',{to:event.id,kind:'answer',value:pc.localDescription});
    }
  }
}
async function listen(owner) {
  polling = new AbortController();
  const signal = polling.signal;
  while (session === owner) {
    try {
      const batch = await request('events',undefined,owner,{signal});
      for (const item of batch) { if (session !== owner) return; try { await handleEvent(item); } catch(e) { say(e.message); } }
    } catch (e) {
      if (signal.aborted || session !== owner) return;
      if (e.status === 403) { leave(); say(e.message); return; }
      say('Connection interrupted. Reconnecting…'); await new Promise(resolve => setTimeout(resolve,1500));
    }
  }
}
function leave() {
  generation++;
  if(waitingTicket)request('cancel-admission',{},waitingTicket,{keepalive:true}).catch(()=>{});
  waitingTicket=null;byId('cancel-wait').hidden=true;
  waitingGuests=[];byId('waiting-list').hidden=true;byId('waiting-list').replaceChildren();
  if (recording && recording.state !== 'inactive') recording.stop();
  const previous = session; session = null; polling?.abort();
  if (previous) request('leave',{},previous,{keepalive:true}).catch(() => {});
  for (const id of [...peers.keys()]) removePeer(id);
  for (const track of local.getTracks()) { track.stop(); local.removeTrack(track); }
  sharing?.stop(); sharing = null; hand = false;
  byId('stage').hidden = true; byId('lobby').hidden = false; byId('room-controls').hidden = true;
  byId('lobby').prepend(preview); byId('side').hidden = true; selectedPanel = '';
  roomControls({});
  byId('message').value = '';
  byId('export-meeting').hidden=true;
  byId('asset-upload').reset();
  byId('chat-button').removeAttribute('data-unread');
  updateNotesActions();
  syncState().catch(e => say(e.message));
  say('You left the meeting.');
}
control('audio','Microphone',() => toggleDevice('audio'),'media-controls');
control('video','Camera',() => toggleDevice('video'),'media-controls');
control('screen','Share screen',toggleScreen,'room-controls');
control('hand','Raise hand',async () => { hand = !hand; await syncState(); },'room-controls');
control('people','Participants',() => panel('people'),'room-controls').id = 'people-button';
control('chat','Meeting chat',() => panel('chat'),'room-controls').id = 'chat-button';
control('transcript','Transcript and captions',() => panel('transcript'),'room-controls').id = 'transcript-button';
control('notes','Meeting notes',() => panel('notes'),'room-controls').id = 'notes-button';
control('assets','Assets',() => panel('assets'),'room-controls').id = 'assets-button';
control('lobby','Waiting room',()=>request('waiting-room',{enabled:!roomInfo.waitingRoom}),'room-controls').id='lobby-mode';
control('lock','Lock meeting',() => request('lock',{enabled:!roomInfo.locked}),'room-controls');
control('record','Record meeting',toggleRecording,'room-controls');
control('leave','Leave meeting',async()=>{
  const owner=session;
  if(!owner || !await saveNotesBeforeExit(owner) || session!==owner)return;
  try{await saveStoppedRecording();}
  catch(error){if(!await workspaceConfirm(error.message+' Leave with the recording available as a download?', 'Leave meeting'))return;}
  leave();
},'room-controls').className = 'leave';
byId('join').onsubmit = async event => {
  event.preventDefault();
  const button = byId('join').querySelector('button'); button.disabled = true;
  try {
    if (!validRoom || !window.RTCPeerConnection) throw Error('Use a valid meeting link and a browser with WebRTC.');
    const epoch=generation;
    say(organizer?'Starting meeting…':'Joining meeting…');
    let joined=await request('join',{name:byId('name').value,hostKey,start:organizer,access:byId('meeting-access').value},undefined,{signal:AbortSignal.timeout(15000)});
    if(generation!==epoch && joined.waiting){
      await request('cancel-admission',{},joined);
      return;
    }
    if(joined.waiting) {
      waitingTicket=joined;byId('cancel-wait').hidden=false;say('Waiting for the host to admit you…');
      while(joined.waiting && generation===epoch) {
        await new Promise(resolve=>setTimeout(resolve,900));
        if(generation!==epoch)return;
        joined=await request('admission',undefined,waitingTicket);
      }
    }
    if(generation!==epoch) {
      if(joined.id && !joined.waiting)await request('leave',{},joined);
      return;
    }
    session=joined;waitingTicket=null;byId('cancel-wait').hidden=true;
    if(pendingRecording?.owner!==joined)pendingRecording=null;
    byId('export-meeting').hidden=false;
    byId('messages').replaceChildren();
    byId('transcript-lines').replaceChildren();
    assets.clear();
    byId('asset-list').replaceChildren();
    byId('asset-status').textContent='';
    for(const asset of joined.assets || [])showAsset(asset);
    byId('export-chat').hidden=byId('export-transcript').hidden=true;
    byId('notes-text').value='';
    savedNotes={text:'',revision:0};
    for(const entry of joined.chat || [])appendMeetingEntry(entry);
    for(const entry of joined.transcript || [])appendMeetingEntry(entry);
    receiveNotes(joined.notes || savedNotes);
    byId('tiles').prepend(preview); byId('stage').hidden = false; byId('room-controls').hidden = false; byId('lobby').hidden = true;
    roomControls(session.room); say(''); await syncState();
    for (const info of session.peers) {
      const {pc} = addPeer(info,true); await pc.setLocalDescription(await pc.createOffer());
      await request('signal',{to:info.id,kind:'offer',value:pc.localDescription});
    }
    listen(session);
  } catch (error) { if (session) leave(); say(error.message); } finally { waitingTicket=null;byId('cancel-wait').hidden=true;button.disabled=false; }
};
byId('cancel-wait').onclick=()=>{leave();say('Join request cancelled.');};
byId('write').onsubmit = async event => {
  event.preventDefault();
  const input=byId('message'), submit=event.submitter, message=input.value;
  if (!message.trim() || submit.disabled)return;
  submit.disabled=true;
  try {await request('chat',{text:message});if(input.value===message)input.value='';}
  catch(error){say(error.message);}
  finally{submit.disabled=false;}
};
byId('close-panel').onclick=()=>{
  const trigger=byId(selectedPanel+'-button');
  panel('');
  trigger?.focus();
};
byId('end-meeting').onclick=async event=>{
  const control=event.currentTarget, owner=session;
  if(!owner || control.disabled || !await workspaceConfirm('End the meeting for everyone?','End meeting') || owner!==session)return;
  control.disabled=true;
  try{
    if(!await saveNotesBeforeExit(owner) || session!==owner)return;
    try{await saveStoppedRecording();}
    catch(error){
      if(!await workspaceConfirm(error.message+' End with the recording available as a download?', 'End without saving recording'))return;
    }
    const result=await request('end',{},owner);
    if(session===owner){leave();say(result.archived?'Meeting ended. Materials saved.':'Meeting ended.');}
  }catch(error){if(session===owner)say(error.message);}
  finally{control.disabled=false;}
};
byId('side').onkeydown=event=>{
  if(event.key==='Escape'){event.preventDefault();byId('close-panel').click();}
};
byId('show-live-captions').onchange=renderLiveCaption;
byId('asset-upload').onsubmit=async event=>{
  event.preventDefault();
  const form=event.currentTarget, submit=event.submitter, owner=session;
  const file=byId('asset-file').files[0], status=byId('asset-status');
  if(!owner || !file || submit.disabled)return;
  if(!file.size || file.size>8*1024*1024){
    status.textContent='Choose a non-empty document up to 8 MB.';
    return;
  }
  submit.disabled=true;
  status.textContent='Uploading document…';
  try{
    const response=await meetingResponse('assets',owner,{method:'POST',body:file,
      headers:{'Content-Type':'application/octet-stream','X-Asset-Name':encodeURIComponent(file.name)}});
    const asset=await response.json();
    if(session!==owner)return;
    showAsset(asset);
    form.reset();
    status.textContent='Document added to Assets.';
  }catch(error){if(session===owner)status.textContent=error.message;}
  finally{submit.disabled=false;}
};
byId('transcription-host').onclick=async event=>{
  const button=event.currentTarget;
  button.disabled=true;
  try{await request('transcribing',{enabled:!roomInfo.transcribing});}
  catch(error){say(error.message);}
  finally{button.disabled=false;}
};
byId('transcription-share').onclick=()=>{
  try{toggleCaptionSharing();}
  catch(error){byId('transcription-feedback').textContent=error.message;}
};
byId('notes-text').oninput=updateNotesActions;
byId('notes-use-latest').onclick=()=>{
  byId('notes-text').value=savedNotes.text;
  receiveNotes(savedNotes);
  byId('notes-text').focus();
};
let notesSaving;
function saveMeetingNotes(owner) {
  const editor=byId('notes-text');
  if(notesSaving)return notesSaving;
  if(!owner || editor.value===savedNotes.text)return Promise.resolve();
  editor.disabled=true;
  updateNotesActions();
  notesSaving=request('notes',{text:editor.value,revision:savedNotes.revision},owner).then(next=>{
    if(session!==owner)return;
    receiveNotes(next);
    if(!notesConflict)byId('notes-status').textContent='Notes saved.';
  }).finally(()=>{
    notesSaving=null;editor.disabled=false;updateNotesActions();
  });
  return notesSaving;
}
async function saveNotesBeforeExit(owner){
  try{
    if(notesConflict)throw Error('Review and merge the latest meeting notes before leaving.');
    await saveMeetingNotes(owner);
    return true;
  }catch(error){
    if(session===owner){
      if(selectedPanel!=='notes')panel('notes');
      byId('notes-status').textContent=error.message;
    }
    return false;
  }
}
byId('notes-form').onsubmit=async event=>{
  event.preventDefault();
  const owner=session;
  try{await saveMeetingNotes(owner);}
  catch(error){if(session===owner)byId('notes-status').textContent=error.message;}
};
for(const [action,log] of [['chat','messages'],['transcript','transcript-lines']]){
  byId('export-'+action).onclick=()=>exportMeetingText('meeting-'+action,[...byId(log).children].map(line=>{
    const [speaker,time,text]=line.children;
    return '['+time.dateTime+'] '+speaker.textContent+': '+text.textContent;
  }).join('\n'));
}
byId('export-notes').onclick=()=>exportMeetingText('meeting-notes',byId('notes-text').value || savedNotes.text);
byId('export-meeting').onclick=async event=>{
  const control=event.currentTarget, owner=session;
  if(!owner || control.disabled)return;
  control.disabled=true;
  say('Preparing meeting archive…');
  try{
    const {notes,chat,transcript,assets:documents}=await request('materials',undefined,owner);
    const created=new Date().toISOString();
    const log=entries=>entries.map(entry=>'['+new Date(entry.at).toISOString()+'] '+entry.name+': '+entry.text).join('\n');
    const parts={
      'meeting.json':JSON.stringify({version:1,room,created}),
      'notes.txt':notes,'chat.txt':log(chat),'transcript.txt':log(transcript)
    };
    for(const [index,document] of documents.entries()){
      const response=await meetingResponse('assets/'+document.id,owner,{signal:AbortSignal.timeout(30000)});
      const bytes=new Uint8Array(await response.arrayBuffer());
      if(bytes.length!==document.size)throw Error('Could not download '+document.name+'. Try again before leaving.');
      const filename=document.name.replace(/[<>:"/\\|?*]/g,'_');
      parts['assets/'+(index+1)+'-'+filename]=bytes;
    }
    downloadMeetingBlob('Meeting archive '+created.slice(0,10)+'.zip',writeStoredZip(parts,'application/zip'));
    say('Meeting archive downloaded.');
  }catch(error){say(error.message);}
  finally{control.disabled=false;}
};
byId('invite').onclick = async () => {
  const invite=new URL(location.href);invite.hash=room;
  const localInvite=['localhost','127.0.0.1'].includes(invite.hostname);
  const message=localInvite?'Local invite copied. It opens on this device only.':'Invite link copied.';
  try { await navigator.clipboard.writeText(invite.href); say(message); } catch {
    workspacePrompt(localInvite?'Copy local invite for this device':'Copy meeting link',invite.href);
  }
};
for (const [id,kind] of [['mics','audio'],['cameras','video']]) byId(id).onchange = () => {
  if (localTrack(kind)) toggleDevice(kind,true).catch(e => say(e.message));
};
byId('devices').ontoggle = () => { if (byId('devices').open) refreshDevices().catch(e => say(e.message)); };
addEventListener('beforeunload',e => {if (recording?.state === 'recording' || pendingRecording) e.preventDefault();});
addEventListener('pagehide',leave);
showJoinRole();
if(validRoom){
  const code=byId('meeting-code');
  code.textContent='Meeting '+room.slice(-8).toUpperCase();
  code.title=location.host;
  code.hidden=false;
}
if (!validRoom || location.protocol==='file:') {
  byId('join-submit').disabled=byId('invite').disabled=true;
  byId('open-local-meetings').hidden=location.protocol!=='file:';
  say('Open Meetings from the running Synchronous workspace, then use Start meeting or an invite link.');
} else if(!organizer) {
  request('role',undefined,undefined,{signal:AbortSignal.timeout(5000)}).then(info=>{
    if(info.host && !session){organizer=true;showJoinRole();}
  }).catch(()=>{});
}
syncState();
