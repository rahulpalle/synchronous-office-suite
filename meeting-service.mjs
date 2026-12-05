import { randomUUID, randomBytes, createHmac } from 'node:crypto';

const roomKey = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i;

export function meetingNetwork(env=process.env) {
  const iceServers=JSON.parse(env.SYNCHRONOUS_ICE_SERVERS || '[]');
  const turnUrls=(env.SYNCHRONOUS_TURN_URLS || '').split(',').map(uri=>uri.trim()).filter(Boolean);
  const turnSecret=env.SYNCHRONOUS_TURN_SECRET;
  if (turnUrls.length && (!turnSecret || turnSecret.length<32 || turnUrls.some(uri=>!/^turns?:[^\s@]+$/i.test(uri)))) throw Error('Configure TURN addresses and a secret of at least 32 characters.');
  return {iceServers,turnUrls,turnSecret};
}
export function createMeetingService({iceServers=[],turnUrls=[],turnSecret} = {}) {
  function connections(id){
    if(!turnUrls.length)return iceServers;
    const username=Math.floor(Date.now()/1000+12*3600)+':'+id;
    const credential=createHmac('sha1',turnSecret).update(username).digest('base64');
    return [...iceServers,{urls:turnUrls,username,credential}];
  }
  const rooms = new Map();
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
    if (!peer.room.size) rooms.delete(peer.key);
    else if (peer.room.host === peer.id) {
      peer.room.host = peer.room.keys().next().value;
      peer.room.recording = false;
      broadcast(peer.room,null,roomState(peer.room));
    }
  }
  function roomState(room) {return {type:'room',host:room.host,locked:!!room.locked,recording:!!room.recording};}
  function publicInfo(peer) { return {id:peer.id,name:peer.name,state:peer.state}; }
  return async function handleMeeting(req,res,pathname) {
    const [, , , key, action] = pathname.split('/');
    if (!roomKey.test(key)) return reply(res,404,{error:'Invalid meeting link.'});
    // An open long poll is a live connection even after a delayed server timer.
    for (const room of rooms.values()) for (const peer of room.values()) {
      if (!peer.flush && performance.now() - peer.seen > 75000) remove(peer);
    }
    const room = rooms.get(key);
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
    if (action === 'join' && req.method === 'POST') {
      const name = typeof data.name === 'string' ? data.name.trim().slice(0,80) : '';
      if (!name) return reply(res,400,{error:'Enter a name to join.'});
      if (room?.locked) return reply(res,403,{error:'The host has locked this meeting.'});
      if (room?.size >= 8 || (!room && rooms.size >= 128)) return reply(res,429,{error:'This meeting service is at capacity.'});
      const members = room || new Map();
      const peer = {key,room:members,id:randomUUID(),token:randomBytes(32).toString('hex'),name,seen:performance.now(),queue:[],
        state:{audio:false,video:false,screen:false,hand:false}};
      const others = [...members.values()].map(publicInfo);
      members.host ||= peer.id;
      rooms.set(key,members); members.set(peer.id,peer);
      broadcast(members,peer,{type:'joined',peer:publicInfo(peer)});
      return reply(res,201,{id:peer.id,token:peer.token,peers:others,room:roomState(members),iceServers:connections(peer.id)});
    }
    const peer = room?.get(req.headers['x-participant']);
    if (!peer || req.headers.authorization !== 'Bearer ' + peer.token) return reply(res,403,{error:'Your session ended. Rejoin the meeting.'});
    peer.seen = performance.now();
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
    if (action === 'leave') remove(peer);
    else if (['lock','remove','recording'].includes(action)) {
      if (room.host !== peer.id) return reply(res,403,{error:'Only the host can use this control.'});
      if (action === 'remove') {
        const other = room.get(data.id);
        if (!other || other === peer) return reply(res,400,{error:'Choose another participant.'});
        deliver(other,{type:'removed'}); remove(other);
      } else {
        if (action === 'lock') room.locked = data.enabled === true;
        else room.recording = data.enabled === true;
        broadcast(room,null,roomState(room));
      }
    } else if (action === 'state') {
      peer.state = Object.fromEntries(['audio','video','screen','hand'].map(key => [key,data[key] === true]));
      broadcast(room,peer,{type:'state',id:peer.id,state:peer.state});
    } else if (action === 'chat' && typeof data.text === 'string' && data.text.trim() && data.text.length <= 4000) {
      broadcast(room,null,{type:'chat',id:peer.id,name:peer.name,text:data.text.trim()});
    } else if (action === 'signal') {
      const target = room.get(data.to);
      if (!target) return reply(res,410,{error:'Participant has left.'});
      if (!['offer','answer','ice'].includes(data.kind)) return reply(res,400,{error:'Unknown signal.'});
      deliver(target,{type:'signal',id:peer.id,kind:data.kind,value:data.value});
    } else return reply(res,400,{error:'Invalid meeting action.'});
    reply(res,200,{ok:true});
  };
}
