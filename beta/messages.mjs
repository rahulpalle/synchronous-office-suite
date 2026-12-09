import {body,requireValue,send} from './database.mjs';

const emailPattern=/^[^\s@]{1,128}@[^\s@.]+(?:\.[^\s@.]+)+$/;
const messageLimit=4000;
const threadSize=100;

export async function handleMessages(db,req,res,uri,viewer,countAttempt){
  const findAccount=email=>db.prepare('SELECT id FROM accounts WHERE email=?').get(email);
  if(req.method==='GET'){
    if(uri.searchParams.has('with')){
      const email=uri.searchParams.get('with').trim().toLowerCase();
      const before=Number(uri.searchParams.get('before') || Number.MAX_SAFE_INTEGER);
      requireValue(email.length<=254 && emailPattern.test(email),400,'Enter a valid email address.');
      requireValue(Number.isSafeInteger(before) && before>0,400,'Invalid message history cursor.');
      const peer=findAccount(email);
      if(!peer || peer.id===viewer)return send(res,200,{messages:[],next:null});
      const rows=db.prepare(`
        SELECT m.id,m.message,m.sent,m.sender=? AS outgoing,m.reply_to AS replyTo,
               q.message AS quoteMessage,q.sender=? AS quoteOutgoing
        FROM direct_messages m LEFT JOIN direct_messages q ON q.id=m.reply_to
        WHERE m.id<? AND ((m.sender=? AND m.recipient=?) OR (m.sender=? AND m.recipient=?))
        ORDER BY m.id DESC LIMIT ?
      `).all(viewer,viewer,before,viewer,peer.id,peer.id,viewer,threadSize+1);
      const next=rows.length>threadSize ? rows[threadSize-1].id : null;
      return send(res,200,{messages:rows.slice(0,threadSize).reverse(),next});
    }
    const conversations=db.prepare(`
      WITH peers AS (
        SELECT recipient AS peer,MAX(id) AS latest FROM direct_messages WHERE sender=? GROUP BY recipient
        UNION ALL
        SELECT sender AS peer,MAX(id) AS latest FROM direct_messages WHERE recipient=? GROUP BY sender
      ), recent AS (SELECT peer,MAX(latest) AS latest FROM peers GROUP BY peer)
      SELECT accounts.email,m.id,m.message,m.sent FROM recent
      JOIN direct_messages m ON m.id=recent.latest JOIN accounts ON accounts.id=recent.peer
      ORDER BY m.id DESC
    `).all(viewer,viewer);
    return send(res,200,{conversations});
  }
  requireValue(req.method==='POST',405,'Method unavailable.');
  countAttempt('direct-message:'+viewer,300,'Too many messages. Try again later.');
  const data=JSON.parse((await body(req,24*1024)).toString());
  const email=typeof data?.email==='string'?data.email.trim().toLowerCase():'';
  const message=typeof data?.message==='string'?data.message.trim():'';
  requireValue(email.length<=254 && emailPattern.test(email),400,'Enter a valid email address.');
  requireValue(message.length>0 && message.length<=messageLimit,400,'Enter a message of up to 4,000 characters.');
  requireValue(typeof data.id==='string' && /^[a-f0-9-]{36}$/i.test(data.id),400,'Invalid message request.');
  const recipient=findAccount(email);
  requireValue(recipient && recipient.id!==viewer,404,'Choose another Synchronous beta account.');
  const replyTo=data.replyTo ?? null;
  if(replyTo!==null){
    requireValue(Number.isSafeInteger(replyTo) && replyTo>0,400,'Invalid quoted message.');
    const quoted=db.prepare(`SELECT id FROM direct_messages WHERE id=?
      AND ((sender=? AND recipient=?) OR (sender=? AND recipient=?))`).get(replyTo,viewer,recipient.id,recipient.id,viewer);
    requireValue(quoted,404,'The quoted message is unavailable in this conversation.');
  }
  db.prepare(`
    INSERT INTO direct_messages(sender,recipient,request,message,sent,reply_to) VALUES(?,?,?,?,?,?)
    ON CONFLICT(sender,request) DO NOTHING
  `).run(viewer,recipient.id,data.id,message,Date.now(),replyTo);
  const saved=db.prepare('SELECT id,recipient,message,sent,reply_to FROM direct_messages WHERE sender=? AND request=?').get(viewer,data.id);
  requireValue(saved.recipient===recipient.id && saved.message===message && saved.reply_to===replyTo,409,'This request was already used.');
  return send(res,201,{id:saved.id,message:saved.message,sent:saved.sent,replyTo,outgoing:true});
}
