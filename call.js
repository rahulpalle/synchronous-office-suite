'use strict';
const byId = id => document.getElementById(id);
const room = location.hash.slice(1);
const validRoom = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i.test(room);
let session, sharing, polling, generation = 0, hand = false, selectedPanel = '';
const peers = new Map();
let roomInfo = {}, recording;
const local = new MediaStream();
const preview = byId('preview');
const localVideo = byId('local-video');

const badge = document.createElement('span'); badge.className = 'badge'; preview.append(badge);
const say = message => { byId('status').textContent = message; };
const glyphs = {
  lock:'M5 10h14v11H5zM8 10V7a4 4 0 0 1 8 0v3m-4 4v3',
  record:'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zM16 12a4 4 0 1 1-8 0 4 4 0 0 1 8 0z',
  audio:'M9 7a3 3 0 0 1 6 0v5a3 3 0 0 1-6 0zM5 12a7 7 0 0 0 14 0m-7 7v3m-4 0h8',
  video:'M3 6h12v12H3zM15 9l6-3v12l-6-3',screen:'M2 4h20v14H2zM8 21h8m-4-3v3m0-7V7m-3 3 3-3 3 3',
  hand:'M8 13V6a1.5 1.5 0 0 1 3 0v6-8a1.5 1.5 0 0 1 3 0v8-6a1.5 1.5 0 0 1 3 0v7-4a1.5 1.5 0 0 1 3 0v6a7 7 0 0 1-12 5l-5-6a1.6 1.6 0 0 1 2-2l3 2',
  people:'M15 8a3 3 0 1 1-6 0 3 3 0 0 1 6 0zM4 20v-2a6 6 0 0 1 12 0v2zm13-8a5 5 0 0 1 4 5',
  chat:'M3 4h18v13H9l-6 4zM7 9h10m-10 4h7',leave:'M2 15c4-9 16-9 20 0l-4 3-3-4H9l-3 4z'
};
function control(key,label,action,group) {
  const button = document.createElement('button'); button.type = 'button'; button.id = key;
  button.setAttribute('aria-label',label); button.title = label;
  const svg = document.createElementNS('http://www.w3.org/2000/svg','svg');
  svg.setAttribute('viewBox','0 0 24 24'); svg.setAttribute('aria-hidden','true');
  const path = document.createElementNS(svg.namespaceURI,'path'); path.setAttribute('d',glyphs[key]); svg.append(path); button.append(svg);
  button.onclick = async () => { button.disabled = true; try { await action(); } catch (e) { say(e.message); } finally { button.disabled = false; } };
  byId(group).append(button); return button;
}
async function request(action,data,owner=session,options={}) {
  const response = await fetch('/api/meetings/' + room + '/' + action,{
    method:data === undefined ? 'GET' : 'POST', cache:'no-store',
    headers:{'Content-Type':'application/json',...(owner ? {'X-Participant':owner.id,Authorization:'Bearer ' + owner.token} : {})},
    body:data === undefined ? undefined : JSON.stringify(data),...options
  });
  const result = await response.json();
  if (!response.ok) { const e = Error(result.error || 'Meeting request failed.'); e.status = response.status; throw e; }
  return result;
}
function localTrack(kind) { return local.getTracks().find(track => track.kind === kind); }
function state() { return {audio:!!localTrack('audio'),video:!!localTrack('video'),screen:!!sharing,hand}; }
function appearance(tile,name,flags) {
  tile.querySelector('video').classList.toggle('on',flags.video || flags.screen);
  tile.querySelector('.badge').textContent = [name, ...(!flags.audio ? ['Muted'] : []), ...(flags.screen ? ['Presenting'] : []), ...(flags.hand ? ['Hand raised'] : [])].join(' · ');
}
function people() {
  const names = session ? [[session.id,byId('name').value + ' (you)',state()], ...[...peers.values()].map(p => [p.id,p.name,p.state])] : [];
  byId('people').replaceChildren(...names.map(([id,name,flags]) => {
    const row = document.createElement('li'); row.textContent = name + (flags.hand ? ' · Hand raised' : '') + (roomInfo.host === id ? ' · Host' : '');
    if (roomInfo.host === session?.id && id !== session.id) {
      const remove = document.createElement('button');remove.type='button';remove.textContent='Remove';
      remove.setAttribute('aria-label','Remove ' + name);
      remove.onclick = async () => { if (await workspaceConfirm('Remove ' + name + ' from this meeting?', 'Remove')) request('remove',{id}).catch(e => say(e.message)); };
      row.append(remove);
    }
    return row;
  }));
}
async function syncState() {
  const flags = state();
  appearance(preview,session ? byId('name').value + ' (you)' : 'You',flags);
  for (const key of Object.keys(flags)) byId(key).setAttribute('aria-pressed',String(flags[key]));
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
  byId('side').hidden = !selectedPanel; byId('side-title').textContent = selectedPanel === 'chat' ? 'Meeting chat' : 'Participants';
  byId('chat').hidden = selectedPanel !== 'chat'; byId('people').hidden = selectedPanel !== 'people';
  byId('chat-button').setAttribute('aria-pressed',String(selectedPanel === 'chat'));
  byId('people-button').setAttribute('aria-pressed',String(selectedPanel === 'people'));
}
function addPeer(info,offering=false) {
  if (peers.has(info.id)) return peers.get(info.id);
  const pc = new RTCPeerConnection({iceServers:session.iceServers});
  const remote = new MediaStream(), tile = document.createElement('div'); tile.className = 'tile';
  const video = document.createElement('video'); video.autoplay = true; video.playsInline = true; video.srcObject = remote;
  const initial = document.createElement('span'); initial.className = 'initial'; initial.textContent = info.name.slice(0,1).toUpperCase();
  const caption = document.createElement('span'); caption.className = 'badge'; tile.append(video,initial,caption); byId('tiles').append(tile);
  const member = {...info, pc, tile,senders:{},pending:[]};
  for (const kind of offering ? ['audio','video'] : []) {
    const track = kind === 'video' && sharing ? sharing : localTrack(kind);
    const transceiver = pc.addTransceiver(track || kind,{direction:'sendrecv'});
    member.senders[kind] = transceiver.sender;
  }
  pc.ontrack = e => { remote.addTrack(e.track); video.play().catch(() => {}); };
  pc.onicecandidate = e => { if (e.candidate && session) request('signal',{to:info.id,kind:'ice',value:e.candidate.toJSON()}).catch(e => say(e.message)); };
  pc.onconnectionstatechange = () => {
    tile.dataset.connection = pc.connectionState;
    if (pc.connectionState === 'failed') say('Could not connect to ' + info.name + '. Check the network or the meeting service TURN configuration.');
  };
  peers.set(info.id,member); appearance(tile,info.name,info.state); people();
  return member;
}
function removePeer(id) {
  const member = peers.get(id);
  if (member) { member.pc.close(); member.tile.remove(); peers.delete(id); people(); }
}
function roomControls(info) {
  roomInfo = info;
  const host = Boolean(session && info.host === session.id);
  byId('lock').hidden = !host;
  byId('lock').setAttribute('aria-pressed',String(!!info.locked));
  byId('record').hidden = !host || !window.MediaRecorder || !window.AudioContext;
  byId('record').setAttribute('aria-pressed',String(!!info.recording));
  byId('record-indicator').hidden = !info.recording;
  people();
}
async function toggleRecording() {
  if (recording) { if (recording.state !== 'inactive') recording.stop(); return; }
  const owner = session;
  await request('recording',{enabled:true});
  try {
    if (session !== owner) return;
    recording = await captureMeeting(() => [...byId('tiles').querySelectorAll('.tile')],
      () => [...local.getAudioTracks(), ...[...peers.values()].flatMap(peer => peer.tile.querySelector('video').srcObject.getAudioTracks())],
      saved => {
        recording = null;
        if (session === owner) request('recording',{enabled:false}).catch(e => say(e.message));
        say(saved ? 'Recording ready to download.' : 'No recording data was captured.');
      });
    if (session !== owner) recording.stop();
  } catch(error) {if (session === owner) await request('recording',{enabled:false});throw error;}
}
async function handleEvent(event) {
  if (event.type === 'room') {roomControls(event);return;}
  if (event.type === 'removed') {leave();say('The host removed you from the meeting.');return;}
  if (event.type === 'joined') { addPeer(event.peer); return; }
  if (event.type === 'left') { removePeer(event.id); return; }
  if (event.type === 'chat') {
    const line = document.createElement('li'); line.textContent = event.name + ' · ' + event.text;
    byId('messages').append(line); line.scrollIntoView({block:'nearest'}); return;
  }
  const member = peers.get(event.id); if (!member) return;
  if (event.type === 'state') { member.state = event.state; appearance(member.tile,member.name,member.state); people(); return; }
  if (event.type !== 'signal') return;
  const pc = member.pc;
  if (event.kind === 'ice') {
    if (pc.remoteDescription) await pc.addIceCandidate(event.value); else member.pending.push(event.value);
  } else {
    await pc.setRemoteDescription(event.value);
    for (const candidate of member.pending.splice(0)) await pc.addIceCandidate(candidate);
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
  if (recording && recording.state !== 'inactive') recording.stop();
  const previous = session; session = null; polling?.abort();
  if (previous) request('leave',{},previous,{keepalive:true}).catch(() => {});
  for (const id of [...peers.keys()]) removePeer(id);
  for (const track of local.getTracks()) { track.stop(); local.removeTrack(track); }
  sharing?.stop(); sharing = null; hand = false;
  byId('stage').hidden = true; byId('lobby').hidden = false; byId('room-controls').hidden = true;
  byId('lobby').prepend(preview); byId('side').hidden = true; selectedPanel = '';
  roomControls({});
  byId('messages').replaceChildren(); byId('message').value = ''; syncState().catch(e => say(e.message));
  say('You left the meeting.');
}
control('audio','Microphone',() => toggleDevice('audio'),'media-controls');
control('video','Camera',() => toggleDevice('video'),'media-controls');
control('screen','Share screen',toggleScreen,'room-controls');
control('hand','Raise hand',async () => { hand = !hand; await syncState(); },'room-controls');
control('people','Participants',() => panel('people'),'room-controls').id = 'people-button';
control('chat','Meeting chat',() => panel('chat'),'room-controls').id = 'chat-button';
control('lock','Lock meeting',() => request('lock',{enabled:!roomInfo.locked}),'room-controls');
control('record','Record meeting',toggleRecording,'room-controls');
control('leave','Leave meeting',leave,'room-controls').className = 'leave';
byId('join').onsubmit = async event => {
  event.preventDefault();
  const button = byId('join').querySelector('button'); button.disabled = true;
  try {
    if (!validRoom || !window.RTCPeerConnection) throw Error('Use a valid meeting link and a browser with WebRTC.');
    session = await request('join',{name:byId('name').value});
    byId('tiles').prepend(preview); byId('stage').hidden = false; byId('room-controls').hidden = false; byId('lobby').hidden = true;
    roomControls(session.room); say(''); await syncState();
    for (const info of session.peers) {
      const {pc} = addPeer(info,true); await pc.setLocalDescription(await pc.createOffer());
      await request('signal',{to:info.id,kind:'offer',value:pc.localDescription});
    }
    listen(session);
  } catch (error) { if (session) leave(); say(error.message); } finally { button.disabled = false; }
};
byId('write').onsubmit = async event => {
  event.preventDefault(); const input = byId('message'); if (!input.value.trim()) return;
  try { await request('chat',{text:input.value}); input.value = ''; } catch(e) { say(e.message); }
};
byId('invite').onclick = async () => {
  try { await navigator.clipboard.writeText(location.href); say('Invite link copied.'); } catch { workspacePrompt('Copy meeting link',location.href); }
};
for (const [id,kind] of [['mics','audio'],['cameras','video']]) byId(id).onchange = () => {
  if (localTrack(kind)) toggleDevice(kind,true).catch(e => say(e.message));
};
byId('devices').ontoggle = () => { if (byId('devices').open) refreshDevices().catch(e => say(e.message)); };
addEventListener('beforeunload',e => {if (recording?.state === 'recording') e.preventDefault();});
addEventListener('pagehide',leave);
if (!validRoom) { byId('join').querySelector('button').disabled = true; say('Open a meeting link from Synchronous.'); }
syncState();
