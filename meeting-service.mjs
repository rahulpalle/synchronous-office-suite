import { randomUUID, randomBytes, createHmac } from 'node:crypto';
import {createMeetingArchive} from './meeting-archive.mjs';

const roomKey = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i;
const documentName = /\.(pdf|docx?|xlsx?|pptx?|odt|ods|odp|txt|csv|md)$/i;
const assetLimit = 8*1024*1024;
const roomAssetLimit = 24*1024*1024;
const serviceAssetLimit = 96*1024*1024;

export function meetingNetwork(env=process.env) {
  const iceServers=JSON.parse(env.SYNCHRONOUS_ICE_SERVERS || '[]');
  const turnUrls=(env.SYNCHRONOUS_TURN_URLS || '').split(',').map(uri=>uri.trim()).filter(Boolean);
  const turnSecret=env.SYNCHRONOUS_TURN_SECRET;
  if (turnUrls.length && (!turnSecret || turnSecret.length<32 || turnUrls.some(uri=>!/^turns?:[^\s@]+$/i.test(uri)))) throw Error('Configure TURN addresses and a secret of at least 32 characters.');
  return {iceServers,turnUrls,turnSecret};
}
export function createMeetingService({iceServers=[],turnUrls=[],turnSecret,archiveDirectory} = {}) {
  function connections(id){
    if(!turnUrls.length)return iceServers;
    const username=Math.floor(Date.now()/1000+12*3600)+':'+id;
    const credential=createHmac('sha1',turnSecret).update(username).digest('base64');
    return [...iceServers,{urls:turnUrls,username,credential}];
  }
  const rooms = new Map();
  const archive=archiveDirectory?createMeetingArchive(archiveDirectory):null;
  let archiveSweep;
  let activeAssetUploads=0;
  function reapRooms(){
    // An open long poll is a live connection even after a delayed server timer.
    for(const [key,room] of rooms){
      if(!room.finishing){
        for(const peer of room.values())if(!peer.flush && performance.now()-peer.seen>75000)remove(peer);
        if(!room.size && room.archiveRun && !room.finishing)finishRoom(key,room).catch(()=>{});
      }
    }
    if(archiveSweep && ![...rooms.values()].some(room=>room.archiveRun)){
      clearInterval(archiveSweep);archiveSweep=null;
    }
  }
  function reply(res, code, body) {
    res.writeHead(code, {'Content-Type':'application/json','Cache-Control':'no-store'});
    res.end(JSON.stringify(body));
  }
  function deliver(peer, item) {
    if (peer.queue.length >= 256) { remove(peer); return; }
    peer.queue.push(item);
    peer.flush?.();
  }
  function broadcast(room, except, item) {
    for (const peer of room.values()) if (peer !== except) deliver(peer,item);
  }
  function remove(peer) {
    if (!peer.room.delete(peer.id)) return;
    peer.flush?.();
    broadcast(peer.room, peer, {type:'left',id:peer.id});
    if (!peer.room.size) {
      if(peer.room.archiveRun)finishRoom(peer.key,peer.room).catch(()=>{});
      else rooms.delete(peer.key);
    }
    else if (peer.room.host === peer.id) {
      peer.room.host = peer.room.archiveRun ? null : peer.room.keys().next().value;
      peer.room.recording = false;
      peer.room.transcribing = false;
      broadcast(peer.room,null,roomState(peer.room));notifyHost(peer.room);
    }
  }
  function finishRoom(key,room) {
    if(room.finishing)return room.finishing;
    room.finishing=(async()=>{
      if(room.recordingUpload)await room.recordingUpload.catch(()=>{});
      const archived=Boolean(room.archiveRun && await archive.finalize(key,room));
      rooms.delete(key);
      broadcast(room,null,{type:'ended',archived});
      room.clear();
      return archived;
    })().catch(error=>{room.finishing=null;throw error;});
    return room.finishing;
  }
  function roomState(room) {return {type:'room',host:room.host,waitingRoom:!!room.waitingRoom,locked:!!room.locked,recording:!!room.recording,transcribing:!!room.transcribing};}
  function shareEntry(room, key, limit, entry) {
    const history = room[key] ||= [];
    history.push(entry);
    if (history.length > limit) history.shift();
    broadcast(room,null,entry);
  }
  function notifyHost(room) {
    const host=room.get(room.host);
    if(host)deliver(host,{type:'lobby',guests:[...(room.waiting?.values() || [])].filter(g=>g.decision==='pending').map(({id,name})=>({id,name}))});
  }
  function enter(key,members,name,res,returningHost=false) {
    const peer={key,room:members,id:randomUUID(),token:randomBytes(32).toString('hex'),name,seen:performance.now(),queue:[],state:{audio:false,video:false,screen:false,hand:false}};
    const others=[...members.values()].map(publicInfo);
    if(!members.size || returningHost)members.host=peer.id;
    members.waiting ||= new Map();
    rooms.set(key,members);members.set(peer.id,peer);
    broadcast(members,peer,{type:'joined',peer:publicInfo(peer)});
    if(returningHost){
      broadcast(members,peer,roomState(members));
      notifyHost(members);
    }
    return reply(res,201,{id:peer.id,token:peer.token,peers:others,room:roomState(members),iceServers:connections(peer.id),
      chat:members.chat || [],transcript:members.transcript || [],notes:members.notes || {text:'',revision:0},
      assets:Array.from(members.assets?.values() || [],asset=>asset.info),archiveEnabled:Boolean(members.archiveRun)});
  }
  function publicInfo(peer) { return {id:peer.id,name:peer.name,state:peer.state}; }
  async function meetingAsset(req,res,room,peer,assetId) {
    if(req.method==='GET' && assetId){
      const asset=room.assets?.get(assetId);
      if(!asset)return reply(res,404,{error:'Meeting document unavailable.'});
      res.writeHead(200,{'Content-Type':'application/octet-stream','Content-Length':asset.bytes.length,
        'Content-Disposition':'attachment','X-Content-Type-Options':'nosniff','Cache-Control':'no-store'});
      return res.end(asset.bytes);
    }
    if(req.method!=='POST' || assetId)return reply(res,405,{error:'Method unavailable.'});
    if(req.headers['content-type']!=='application/octet-stream')return reply(res,415,{error:'Expected a document upload.'});
    let name;
    try{name=decodeURIComponent(req.headers['x-asset-name'] || '').trim();}
    catch{return reply(res,400,{error:'Invalid document name.'});}
    if(name.length>160 || /[\u0000-\u001f\u007f/\\]/.test(name) || !documentName.test(name)){
      return reply(res,400,{error:'Choose a PDF, Office document, OpenDocument, text, Markdown, or CSV file.'});
    }
    if(Number(req.headers['content-length'])>assetLimit)return reply(res,413,{error:'Meeting documents must be 8 MB or smaller.'});
    if(activeAssetUploads>=4)return reply(res,429,{error:'The meeting service is busy. Try uploading again in a moment.'});
    const chunks=[];
    let size=0;
    activeAssetUploads++;
    try{
      for await(const chunk of req.iterator({destroyOnReturn:false})){
        size+=chunk.length;
        if(size>assetLimit){
          req.resume();
          return reply(res,413,{error:'Meeting documents must be 8 MB or smaller.'});
        }
        chunks.push(chunk);
      }
    }catch{return reply(res,400,{error:'The upload was interrupted.'});}
    finally{activeAssetUploads--;}
    if(rooms.get(peer.key)!==room || room.get(peer.id)!==peer || room.finishing)return reply(res,403,{error:'Your meeting session ended during the upload.'});
    if(!size)return reply(res,400,{error:'Choose a document that is not empty.'});
    const used=room.assetBytes || 0;
    const serviceUsed=[...rooms.values()].reduce((total,item)=>total+(item.assetBytes || 0),0);
    if(room.assets?.size>=20 || used+size>roomAssetLimit || serviceUsed+size>serviceAssetLimit){
      return reply(res,413,{error:'Meeting document storage is full.'});
    }
    const info={id:randomUUID(),name,size,by:peer.name};
    room.assets ||= new Map();
    room.assets.set(info.id,{info,bytes:Buffer.concat(chunks,size)});
    room.assetBytes=used+size;
    broadcast(room,null,{type:'asset',asset:info});
    return reply(res,201,info);
  }
  async function handleMeeting(req,res,pathname) {
    const [, , , key, action, assetId, downloadFile] = pathname.split('/');
    if (!roomKey.test(key)) return reply(res,404,{error:'Invalid meeting link.'});
    reapRooms();
    let room = rooms.get(key);
    if(action==='role' && req.method==='GET'){
      const reservation=req.workspaceAccount && await archive?.reservation(key);
      return reply(res,200,{host:Boolean(reservation && reservation.account===req.workspaceAccount)});
    }
    if(action==='archive' && req.method==='GET'){
      if(!archive || !archive.owns(await archive.reservation(key),req.headers['x-meeting-archive'],req.workspaceAccount)){
        return reply(res,404,{error:'Meeting archive unavailable.'});
      }
      if(!assetId)return reply(res,200,{sessions:await archive.list(key)});
      if(downloadFile==='summary'){
        const summary=await archive.summary(key,assetId);
        return summary?reply(res,200,summary):reply(res,404,{error:'Meeting summary unavailable.'});
      }
      if(await archive.download(res,key,assetId,downloadFile || 'materials.zip'))return;
      return reply(res,404,{error:'This meeting recording or archive is unavailable.'});
    }
    if(room?.finishing && !['events','leave'].includes(action))return reply(res,409,{error:'The meeting is ending.'});
    if(room?.waiting?.size) {
      let changed=false;
      for(const [id,g] of room.waiting) if(performance.now()-g.seen>45000) {room.waiting.delete(id);changed=true;}
      if(changed)notifyHost(room);
    }
    if(action==='assets'){
      const participant=room?.get(req.headers['x-participant']);
      if(!participant || req.headers.authorization!=='Bearer '+participant.token){
        return reply(res,403,{error:'Join the meeting to access its documents.'});
      }
      participant.seen=performance.now();
      return await meetingAsset(req,res,room,participant,assetId);
    }
    if(action==='recording-file' && req.method==='POST'){
      const participant=room?.get(req.headers['x-participant']);
      if(!archive || !participant || room.host!==participant.id || req.headers.authorization!=='Bearer '+participant.token){
        return reply(res,403,{error:'Only the host can save this recording.'});
      }
      const {status,...result}=await archive.recording(req,key,room,assetId);
      return reply(res,status,result);
    }
    let data = {};
    if (req.method === 'POST') {
      if (!req.headers['content-type']?.startsWith('application/json')) return reply(res,415,{error:'Expected JSON.'});
      try {
        const chunks = []; let length = 0;
        for await (const chunk of req) {
          length += chunk.length;
          if (length > 65536) return reply(res,413,{error:'Message is too large.'});
          chunks.push(chunk);
        }
        data = JSON.parse(Buffer.concat(chunks).toString());
        if (!data || typeof data !== 'object') throw Error();
      } catch { return reply(res,400,{error:'Invalid message.'}); }
    }
    if(action==='reserve' && req.method==='POST'){
      if(!archive)return reply(res,503,{error:'Meeting archives are unavailable.'});
      if(room && !room.archiveRun)return reply(res,409,{error:'This room is in use. Schedule a new room for automatic archiving.'});
      return await archive.reserve(key,data.secret,req.workspaceAccount)
        ? reply(res,200,{reserved:true}):reply(res,403,{error:'This meeting already has an owner.'});
    }
    if (action === 'join' && req.method === 'POST') {
      const name = typeof data.name === 'string' ? data.name.trim().slice(0,80) : '';
      if (!name) return reply(res,400,{error:'Enter a name to join.'});
      const wantsHost=data.start===true || typeof data.hostKey==='string';
      if(req.meetingGuest && wantsHost)return reply(res,403,{error:'Sign in to the Synchronous account that created this meeting, then reopen it from Meetings.'});
      if(!room && req.meetingGuest)return reply(res,403,{error:'The host hasn’t started this meeting yet. Try again once they’re in.'});
      const reservation=archive && (!room || wantsHost) ? await archive.reservation(key) : null;
      const organizer=Boolean(reservation && (
        archive.owns(reservation,data.hostKey,req.workspaceAccount) ||
        (req.workspaceAccount && reservation.account===req.workspaceAccount)
      ));
      room=rooms.get(key);
      if(room?.finishing)return reply(res,409,{error:'The meeting is ending.'});
      if(wantsHost && !organizer)return reply(res,403,{error:'Open Start as host from your Meetings workspace. Sign in with the account that created the invite.'});
      if(!room && reservation && !organizer)return reply(res,403,{error:'The organizer needs to start this meeting first.'});
      if(!room && archive && !reservation){
        return reply(res,404,{error:'This server does not have that meeting. Open the exact invite link copied by the host.'});
      }
      if (room && wantsHost && organizer && room.host) return reply(res,409,{error:'You already have a host session in this meeting.'});
      if (room && organizer && !room.host) {
        return enter(key,room,name,res,true);
      }
      if(room?.archiveRun && !room.host)return reply(res,409,{error:'The host stepped away. Try again when they return.'});
      if (room?.locked) return reply(res,403,{error:'The host has locked this meeting.'});
      if (room?.size >= 8 || (!room && rooms.size >= 128)) return reply(res,429,{error:'This meeting service is at capacity.'});
      if (room?.waitingRoom) {
        if(room.waiting.size>=64)return reply(res,429,{error:'The waiting room is full.'});
        const guest={id:randomUUID(),token:randomBytes(32).toString('hex'),seen:performance.now(),name,decision:'pending'};
        room.waiting.set(guest.id,guest);notifyHost(room);
        return reply(res,202,{id:guest.id,token:guest.token,waiting:true});
      }
      if(room)return enter(key,room,name,res);
      const members=new Map();
      members.waitingRoom=organizer && data.access==='private';
      if(reservation){
        members.archiveRun=randomUUID();
        archiveSweep ||= setInterval(reapRooms,15000).unref();
      }
      return enter(key,members,name,res);
    }
    if((action==='admission' && req.method==='GET') || (action==='cancel-admission' && req.method==='POST')) {
      const guest=room?.waiting.get(req.headers['x-participant']);
      if(!guest || req.headers.authorization!=='Bearer '+guest.token)return reply(res,403,{error:'The waiting session has ended.'});
      guest.seen=performance.now();
      if(action==='cancel-admission') {room.waiting.delete(guest.id);notifyHost(room);return reply(res,200,{cancelled:true});}
      if(guest.decision==='pending')return reply(res,200,{waiting:true});
      if(guest.decision==='admit' && !room.host)return reply(res,200,{waiting:true});
      room.waiting.delete(guest.id);
      if(guest.decision==='decline')return reply(res,403,{error:'The host declined your request.'});
      if(room.size>=8)return reply(res,429,{error:'This meeting is full.'});
      return enter(key,room,guest.name,res);
    }
    const peer = room?.get(req.headers['x-participant']);
    if (!peer || req.headers.authorization !== 'Bearer ' + peer.token) return reply(res,403,{error:'Your session ended. Rejoin the meeting.'});
    peer.seen = performance.now();
    if(action==='materials' && req.method==='GET'){
      return reply(res,200,{notes:room.notes?.text || '',chat:room.chat || [],transcript:room.transcript || [],
        assets:Array.from(room.assets?.values() || [],asset=>asset.info)});
    }
    if (action === 'events' && req.method === 'GET') {
      peer.flush?.();
      const flush = () => { cleanup(); peer.seen=performance.now(); reply(res,200,peer.queue.splice(0)); };
      const timer = setTimeout(flush,18000);
      function cleanup() { clearTimeout(timer); if (peer.flush === flush) peer.flush = null; }
      peer.flush = flush;
      res.once('close',cleanup);
      if (peer.queue.length) flush();
      return;
    }
    if (req.method !== 'POST') return reply(res,405,{error:'Method unavailable.'});
    if (action === 'leave') {
      remove(peer);
      if(room.finishing)await room.finishing;
    }
    else if (['lock','remove','recording','transcribing','waiting-room','admit','decline','mute','end'].includes(action)) {
      if (room.host !== peer.id) return reply(res,403,{error:'Only the host can use this control.'});
      if(action==='end'){
        const archived=await finishRoom(key,room);
        return reply(res,200,{ok:true,archived});
      } else if (action==='admit' || action==='decline') {
        const guest=room.waiting.get(data.id);
        if(guest?.decision!=='pending')return reply(res,404,{error:'This guest is no longer waiting.'});
        guest.decision=action;notifyHost(room);
      } else if(action==='mute') {
        const member=room.get(data.id);
        if(!member || member===peer)return reply(res,400,{error:'Choose another participant.'});
        deliver(member,{type:'mute'});
      } else if (action === 'remove') {
        const other = room.get(data.id);
        if (!other || other === peer) return reply(res,400,{error:'Choose another participant.'});
        deliver(other,{type:'removed'}); remove(other);
      } else {
        if (action === 'lock') room.locked = data.enabled === true;
        else if(action==='waiting-room')room.waitingRoom=data.enabled===true;
        else if(action==='transcribing')room.transcribing=data.enabled===true;
        else room.recording = data.enabled === true;
        broadcast(room,null,roomState(room));
      }
    } else if (action === 'state') {
      peer.state = Object.fromEntries(['audio','video','screen','hand'].map(key => [key,data[key] === true]));
      broadcast(room,peer,{type:'state',id:peer.id,state:peer.state});
    } else if (action === 'chat' && typeof data.text === 'string' && data.text.trim() && data.text.length <= 4000) {
      shareEntry(room,'chat',100,{type:'chat',id:peer.id,name:peer.name,text:data.text.trim(),at:Date.now()});
    } else if (action === 'caption' && typeof data.text === 'string' && data.text.trim() && data.text.length <= 1000) {
      if(!room.transcribing || !peer.state.audio)return reply(res,409,{error:'Enable transcription and unmute before sharing captions.'});
      shareEntry(room,'transcript',500,{type:'caption',id:peer.id,name:peer.name,text:data.text.trim(),at:Date.now()});
    } else if (action === 'notes' && typeof data.text === 'string' && data.text.length <= 12000) {
      const revision=room.notes?.revision || 0;
      if(data.revision!==revision)return reply(res,409,{error:'Meeting notes changed. Review the latest version before saving.'});
      room.notes={text:data.text,revision:revision+1};
      broadcast(room,null,{type:'notes',...room.notes});
      return reply(res,200,room.notes);
    } else if (action === 'signal') {
      const target = room.get(data.to);
      if (!target) return reply(res,410,{error:'Participant has left.'});
      if (!['offer','answer','ice'].includes(data.kind)) return reply(res,400,{error:'Unknown signal.'});
      deliver(target,{type:'signal',id:peer.id,kind:data.kind,value:data.value});
    } else return reply(res,400,{error:'Invalid meeting action.'});
    reply(res,200,{ok:true});
  }
  return async (req,res,path)=>{
    try{return await handleMeeting(req,res,path);}
    catch{if(!res.headersSent)reply(res,500,{error:'The meeting service could not save or load its materials. Try again.'});else res.end();}
  };
}
