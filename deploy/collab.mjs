import {randomBytes, createHash, scrypt, timingSafeEqual} from 'node:crypto';
import {sharedFileAction} from './shared-files.mjs';
import {workspaceFileStore} from './workspace-storage.mjs';
import {createScoutHandler} from '../scout-server.mjs';
import {createCalendarProviders} from '../calendar-providers.mjs';
import {providerBrowserSession} from './provider-session.mjs';
import {promisify} from 'node:util';
import {Readable} from 'node:stream';
import {pipeline} from 'node:stream/promises';
import {generateClientTokenFromReadWriteToken} from '@vercel/blob/client';
import {get, put, list, del, head, setTtl, BlobNotFoundError, BlobStoreSuspendedError} from '@vercel/blob';

const derive=promisify(scrypt);
const sha=value=>createHash('sha256').update(value).digest('hex');
const root='collab-v1/';
const privateBlob={access:'private',addRandomSuffix:false};
const handlePattern=/^[a-z][a-z0-9_-]{2,31}$/;
const idPattern=/^[a-f0-9-]{36}$/;
const roomPattern=/^[a-f0-9-]{36}$|^[a-f0-9]{64}$/;
const hex=/^[a-f0-9]{64}$/;
const maxFile=2*1024*1024, maxBundle=64*1024*1024;
function check(ok,status,message){if(!ok)throw Object.assign(Error(message),{status});}
async function read(path){
  let result;
  try{result=await get(root+path,{access:'private',useCache:false});}
  catch(error){
    if(/Failed to fetch blob: 403\b/.test(String(error.message)))throw Object.assign(Error('Workspace storage is unavailable. The workspace owner can check the private store in Vercel.'),{status:503,storageDenied:true});
    throw error;
  }
  if(!result)return null;
  return {value:await new Response(result.stream).json(),etag:result.blob.etag};
}
async function write(path,value,options={}){
  return put(root+path,JSON.stringify(value),{...privateBlob,contentType:'application/json',...options});
}
// A successful first writer owns the key. A transient failure is only recovered
// when the object is actually readable from the origin.
async function insert(path,value,options){
  try{await write(path,value,options);return value;}
  catch(error){const existing=await read(path);if(existing)return existing.value;throw error;}
}
async function meter(key,limit,amount=1){
  const bucket='meter/'+key+'/'+Math.floor(Date.now()/3600000)+'/';
  let cursor,total=0;
  do{
    const page=await list({prefix:root+bucket,limit:1000,cursor});
    for(const entry of page.blobs)total+=Number(entry.pathname.split('-').at(-1));
    check(total+amount<=limit,429,'Hourly limit reached. Try again later.');
    cursor=page.hasMore?page.cursor:undefined;
  }while(cursor);
  await write(bucket+randomBytes(16).toString('hex')+'-'+amount,true,{ttlDays:1});
}
async function body(req){
  check((req.headers['content-type'] || '').startsWith('application/json'),415,'Send JSON.');
  check(Number(req.headers['content-length'] || 0)<=3*1024*1024,413,'Attachment too large.');
  let value=req.body;
  if(value===undefined){const chunks=[];let size=0;for await(const chunk of req){size+=chunk.length;check(size<=3*1024*1024,413,'Attachment too large.');chunks.push(chunk);}value=Buffer.concat(chunks);}
  try{if(typeof value==='string'||Buffer.isBuffer(value))value=JSON.parse(value.toString());}catch{check(false,400,'Invalid request.');}
  check(value && typeof value==='object'&&!Array.isArray(value),400,'Invalid request.');return value;
}
function json(res,value){res.setHeader('Content-Type','application/json');res.end(JSON.stringify(value));}
const legacyAuth={read,write,insert,meter,cookie:'__Host-synchronous-chat'};
function cookie(res,value,age,auth=legacyAuth){res.setHeader('Set-Cookie',auth.cookie+'='+value+'; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age='+age);}
function cookieToken(req,auth){
  const prefix=auth.cookie+'=';
  const secret=(req.headers.cookie || '').split(';').map(s=>s.trim()).find(s=>s.startsWith(prefix))?.slice(prefix.length);
  if(!secret || !hex.test(secret))return null;
  return secret;
}
function sessionKey(req,auth=legacyAuth){
  const token=cookieToken(req,auth);
  return token?'sessions/'+sha(token):null;
}
const guestFiles={cookie:'__Host-synchronous-guest-files'},guestScout={cookie:'__Host-synchronous-guest-scout'};
function guestHandle(req,res,scope,create){
  let token=cookieToken(req,scope);
  if(!token && create){
    token=randomBytes(32).toString('hex');
    cookie(res,token,365*86400,scope);
  }
  return token?'guest-'+sha(scope.cookie+':'+token).slice(0,24):null;
}
async function fileGuest(req,res,auth,create=false){
  const user=guestHandle(req,res,guestFiles,create);
  if(!user)return null;
  const path='users/'+user;
  const account=create?await auth.insert(path,{guest:true}):(await auth.read(path))?.value;
  return account?.guest===true?user:null;
}
async function session(req,auth=legacyAuth){const key=sessionKey(req,auth);const data=key && (await auth.read(key))?.value;return data?.expires>Date.now()?data.user:null;}
async function login(req,res,data,action,auth=legacyAuth){
  const user=String(data.user || '').trim().toLowerCase(),password=data.password;
  check(handlePattern.test(user),400,'Use 3–32 letters, numbers, underscores or hyphens, starting with a letter.');
  check(typeof password==='string' && password.length>=12 && password.length<=128,400,'Use a password of 12–128 characters.');
  const ip=req.headers['x-vercel-forwarded-for'] || req.headers['x-forwarded-for'] || req.socket.remoteAddress || '';
  await auth.meter('auth-'+sha(String(ip)),60);
  const path='users/'+user;
  const account=(await auth.read(path))?.value;
  const salt=account?.salt ?? randomBytes(16).toString('hex');
  const hash=(await derive(password,salt,32)).toString('hex');
  if(action==='signup'){
    check(auth===legacyAuth || !/^guest-[a-f0-9]{24}$/.test(user),400,'Choose a different username.');
    check(!account,409,'That username is already in use.');
    const saved=await auth.insert(path,{salt,hash});
    check(saved.salt===salt && saved.hash===hash,409,'That username is already in use.');
  }else check(typeof account?.hash==='string' && timingSafeEqual(Buffer.from(hash,'hex'),Buffer.from(account.hash,'hex')),401,'The username or password is incorrect.');
  const token=randomBytes(32).toString('hex'),age=30*86400;
  await auth.write('sessions/'+sha(token),{user,expires:Date.now()+age*1000},{ttlDays:30});
  cookie(res,token,age,auth);json(res,{user});
}
async function openRoom(user,id){
  check(roomPattern.test(id),400,'Invalid conversation.');
  const room=(await read('rooms/'+id+'/head'))?.value;
  if(room?.kind==='group' && !room.owner)room.owner=(await read('rooms/'+id+'/manager'))?.value.user;
  if(room?.kind==='group' && room.owner){
    const members=new Set(room.members),changes=[];let cursor;
    do{const page=await list({prefix:root+'rooms/'+id+'/members/',cursor,limit:1000});
      changes.push(...page.blobs.map(b=>b.pathname.split('/').pop()));cursor=page.hasMore?page.cursor:undefined;
    }while(cursor);
    for(const entry of changes.sort()){const [, ,grant,member]=entry.split('~');if(grant==='add')members.add(member);else members.delete(member);}
    room.members=[...members].sort();
  }
  check(room?.members.includes(user),404,'Conversation unavailable.');return room;
}
function summary(room,user,last=room.items.at(-1)){
  return {id:room.id,name:room.kind==='direct'?room.members.find(member=>member!==user):room.name,kind:room.kind,
    members:room.members,owner:room.owner,last:last?.message || last?.file?.name || '',updated:last?.sent || room.created};
}
async function createRoom(user,data){
  check(['direct','group','board'].includes(data.kind) && idPattern.test(data.id),400,'Invalid conversation.');
  check(Array.isArray(data.members) && data.members.length<=30,400,'Choose up to 30 people.');
  const members=[...new Set([user,...data.members.map(value=>String(value).trim().toLowerCase().replace(/^@/,''))])].sort();
  check(members.every(value=>handlePattern.test(value)) && (data.kind==='board' || members.length>=2) && (data.kind!=='direct' || members.length===2),400,'Choose a valid recipient.');
  const name=String(data.name || '').trim();
  check(data.kind==='direct' || (name.length>0 && name.length<=100),400,'Enter a name of up to 100 characters.');
  await meter('create-'+user,60);
  await Promise.all(members.filter(m=>m!==user).map(async m=>check(await read('users/'+m),404,'No Messages account named @'+m+'.')));
  const id=data.kind==='direct'?sha(JSON.stringify(members)):data.id;
  const room=await insert('rooms/'+id+'/head',{id,kind:data.kind,owner:data.kind==='group' && data.manager!=='vote'?user:undefined,members,name,created:Date.now(),items:[],archive:null});
  check((!room.owner || room.owner===user) && JSON.stringify(room.members)===JSON.stringify(members) && room.kind===data.kind,409,'Conversation already exists.');
  await Promise.all(members.map(m=>insert('inbox/'+m+'/'+id,{id})));
  return summary(room,user);
}
async function inbox(user){
  let cursor;const ids=[];
  do{const page=await list({prefix:root+'inbox/'+user+'/',cursor,limit:1000});ids.push(...page.blobs.map(b=>b.pathname.split('/').pop()));cursor=page.hasMore?page.cursor:undefined;}while(cursor);
  const result=[];
  for(let i=0;i<ids.length;i+=12)result.push(...await Promise.all(ids.slice(i,i+12).map(async id=>{try{const room=await openRoom(user,id);return summary(room,user,await latest(room));}catch(e){if(e.status===404)return null;throw e;}})));
  return result.filter(Boolean).sort((a,b)=>b.updated-a.updated);
}
async function voteForManager(user,id,data){
  const room=await openRoom(user,id);
  check(room.kind==='group',400,'Choose a group conversation.');
  if(room.owner)return {owner:room.owner};
  const candidate=String(data.member || '').trim().toLowerCase();
  check(room.members.includes(candidate),400,'Choose a current group member.');
  await meter('manager-vote-'+user,40);
  const base='rooms/'+id+'/';
  // Each candidate needs endorsements by a majority of the original roster.
  // Immutable endorsements let members support another candidate if the first is unavailable.
  await insert(base+'endorse/'+candidate+'/'+user,true);
  const votes=await list({prefix:root+base+'endorse/'+candidate+'/',limit:1000});
  const count=new Set(votes.blobs.map(b=>b.pathname.split('/').pop()).filter(m=>room.members.includes(m))).size;
  const needed=Math.floor(room.members.length/2)+1;
  if(count<needed)return {count,needed};
  const winner=await insert(base+'manager',{user:candidate});
  return {owner:winner.user,count,needed};
}
async function prepareFiles(user,id,data){
  const room=await openRoom(user,id);check(room.kind!=='board' && idPattern.test(data.id),400,'Invalid upload.');
  check(Array.isArray(data.files) && data.files.length>0 && data.files.length<=8,400,'Choose up to eight files.');
  let total=0;
  const files=data.files.map(({name,size,digest},index)=>{
    check(typeof name==='string' && name.length>0 && name.length<=200 && Number.isSafeInteger(size) && size>=0 && hex.test(digest),400,'Invalid file.');
    total+=size;
    return {name:name.replace(/[\x00-\x1f\x7f/\\]/g,'_'),size,key:sha([user,id,data.id,index,digest].join(':'))};
  });
  check(total<=maxBundle,413,'Choose files totaling up to 64 MB.');
  const base='rooms/'+id+'/',planKey=base+'uploads/'+user+'-'+data.id;
  const previous=await read(planKey);
  if(!previous)await meter('large-uploads-'+user,256*1024*1024,Math.max(total,1));
  const plan=previous?.value || await insert(planKey,{files},{ttlDays:1});
  check(JSON.stringify(plan.files)===JSON.stringify(files),409,'This upload already contains other files.');
  return {uploads:await Promise.all(files.map(async file=>{
    const pathname=root+base+'files/'+file.key;
    try{const stored=await head(pathname);if(stored.size===file.size)return {ready:true};}
    catch(e){if(!(e instanceof BlobNotFoundError))throw e;}
    const token=await generateClientTokenFromReadWriteToken({pathname,maximumSizeInBytes:Math.max(file.size,1),validUntil:Date.now()+600000,
      addRandomSuffix:false,allowOverwrite:false,allowedContentTypes:['application/octet-stream'],ttlDays:1});
    return {pathname,token};
  }))};
}
async function changeGroupMember(user,id,data){
  const room=await openRoom(user,id),member=String(data.member || '').trim().toLowerCase().replace(/^@/,'');
  check(room.kind==='group' && room.owner===user,403,'Only the group manager can change members.');
  check(idPattern.test(data.id) && handlePattern.test(member) && member!==user && ['add','remove'].includes(data.change),400,'Choose a member and an action.');
  check(data.change!=='add' || room.members.includes(member) || room.members.length<31,400,'This group is full.');
  if(data.change==='add')check(await read('users/'+member),404,'No Messages account named @'+member+'.');
  await meter('members-'+user,120);
  const path='rooms/'+id+'/',receipt=await insert(path+'member-requests/'+data.id,{member,change:data.change,sent:Date.now()});
  check(receipt.member===member && receipt.change===data.change,409,'This request was already used.');
  if(data.change==='add')await insert('inbox/'+member+'/'+id,{id});
  await insert(path+'members/'+[String(receipt.sent).padStart(13,'0'),data.id,data.change,member].join('~'),true);
  return summary(await openRoom(user,id),user);
}
function checkedShape(shape){
  check(shape && idPattern.test(shape.id) && ['note','rect','line','arrow','ellipse','pen','erase'].includes(shape.type),400,'Invalid board item.');
  if(shape.type==='erase')return {type:'erase',id:shape.id};
  const bounded=n=>Number.isFinite(n) && Math.abs(n)<=1e7;
  check([shape.x,shape.y,shape.w,shape.h].every(bounded) && typeof shape.text==='string' && shape.text.length<=2000,400,'Invalid board coordinates or text.');
  if(shape.color!==undefined)check(/^#[0-9a-f]{6}$/i.test(shape.color),400,'Invalid drawing color.');
  if(shape.type==='pen')check(Array.isArray(shape.points) && shape.points.length>=2 && shape.points.length<=512 &&
    shape.points.every(p=>Array.isArray(p) && p.length===2 && p.every(bounded)),400,'Invalid pen stroke.');
  return {type:shape.type,id:shape.id,color:shape.color,points:shape.type==='pen'?shape.points:undefined,x:shape.x,y:shape.y,w:shape.w,h:shape.h,text:shape.text};
}
// Reverse time sorts new immutable events first in Blob's pathname index.
// A retry reuses its receipt's timestamp, so two senders never rewrite a shared object.
function eventName(id,sent){return String(9999999999999-sent).padStart(13,'0')+'-'+sha(id);}
const eventCache=new Map();
async function readEvent(key){
  if(eventCache.has(key))return eventCache.get(key);
  const event=(await read(key))?.value;
  check(event,503,'Message history is updating. Try again.');
  if(eventCache.size>=512)eventCache.delete(eventCache.keys().next().value);
  eventCache.set(key,event);return event;
}
async function sentEvent(room,id){
  check(typeof id==='string' && /^[a-z][a-z0-9_-]{2,31}-[a-f0-9-]{36}$/.test(id),400,'Invalid reply.');
  const base='rooms/'+room.id+'/';
  const receipt=(await read(base+'requests/'+id))?.value;
  if(receipt){
    const key=base+'events/'+eventName(id,receipt.started);
    const event=eventCache.get(key) || (await read(key))?.value;
    if(event)return event;
  }
  let old=room;
  while(old){
    const found=old.items.find(m=>m.id===id);if(found)return found;
    old=old.archive?(await read(base+'pages/'+old.archive))?.value:null;
  }
  check(false,400,'The quoted message is unavailable.');
}
async function latest(room){
  const base='rooms/'+room.id+'/events/',page=await list({prefix:root+base,limit:1});
  return page.blobs.length?readEvent(page.blobs[0].pathname.slice(root.length)):room.items.at(-1);
}
async function eventHistory(room,user,before){
  if(before==='legacy' || (before && hex.test(before))){
    const page=before==='legacy'?room:(await read('rooms/'+room.id+'/pages/'+before))?.value;
    check(page,404,'Page unavailable.');return {room:summary(room,user),items:page.items,before:page.archive};
  }
  check(!before || (before.startsWith('events-') && before.length<2048),400,'Invalid history cursor.');
  const prefix=root+'rooms/'+room.id+'/events/';
  const page=await list({prefix,limit:64,cursor:before?before.slice(7):undefined});
  const items=[];
  for(let i=0;i<page.blobs.length;i+=12){
    const blobs=page.blobs.slice(i,i+12);
    check(blobs.every(b=>b.pathname.startsWith(prefix)),400,'Invalid history cursor.');
    items.push(...await Promise.all(blobs.map(b=>readEvent(b.pathname.slice(root.length)))));
  }
  const last=items[0];items.reverse();
  if(!page.hasMore)items.unshift(...room.items);
  return {room:summary(room,user,last),items,before:page.hasMore?'events-'+page.cursor:room.archive};
}
async function append(user,id,data){
  const room=await openRoom(user,id);
  check(idPattern.test(data.id),400,'Invalid send request.');
  const message=String(data.message || '').trim();
  const shape=room.kind==='board'?checkedShape(data.shape):null;
  const base='rooms/'+id+'/',key=user+'-'+data.id;
  let prepared;
  if(data.uploaded){
    const sent=await read(base+'requests/'+key);
    prepared=(await read(base+'uploads/'+key))?.value.files || sent?.value.prepared;
    check(room.kind!=='board' && prepared?.length && !data.files && !data.file,400,'Upload the selected files first.');
    await Promise.all(prepared.map(async f=>{const stored=await head(root+base+'files/'+f.key);check(stored.size===f.size,409,'The uploaded file is incomplete.');}));
  }
  const attachments=data.files ?? (data.file?[data.file]:[]);
  check(Array.isArray(attachments) && attachments.length<=8 && (room.kind!=='board'||!attachments.length),400,'Select up to eight files.');
  check(message.length<=4000 && (message || attachments.length || prepared || shape),400,'Add a message or file.');
  let total=0;
  const uploads=attachments.map(input=>{
    check(input && typeof input.name==='string' && typeof input.base64==='string' && input.base64.length<=Math.ceil(maxFile/3)*4,400,'Invalid attachment.');
    const bytes=Buffer.from(input.base64,'base64'),name=input.name.replace(/[\x00-\x1f\x7f/\\]/g,'_').slice(0,200);
    total+=bytes.length;check(name && total<=maxFile,400,'Choose files up to 2 MB combined.');
    return {file:{name,size:bytes.length,key:sha(key+':'+sha(bytes))},bytes};
  });
  const files=prepared || uploads.map(u=>u.file),file=files[0];
  const signature=sha(JSON.stringify({message,file,...(files.length>1?{files}:{}),shape,reply:data.replyTo || null}));
  await meter('send-'+user,400);
  const receipt=await insert(base+'requests/'+key,{signature,started:Date.now(),prepared});
  check(receipt.signature===signature,409,'This send request was already used.');
  if(total)await meter('uploads-'+user,24*1024*1024,total);
  for(const {file,bytes} of uploads){
    const path=root+base+'files/'+file.key;
    try{await put(path,bytes,{...privateBlob,contentType:'application/octet-stream'});}
    catch(error){const exists=await get(path,{access:'private',useCache:false});if(!exists)throw error;await exists.stream.cancel();}
  }
  if(prepared)await Promise.all(prepared.map(f=>setTtl(root+base+'files/'+f.key,{ttlDays:null})));
  const quote=data.replyTo?await sentEvent(room,data.replyTo):null;
  const event={id:key,author:user,sent:receipt.started,message,file,...(files.length>1?{files}:{}),shape,
    threadId:quote?(quote.threadId || quote.id):undefined,
    quote:quote?{id:quote.id,author:quote.author,message:quote.message || quote.file?.name}:undefined};
  await insert(base+'events/'+eventName(key,receipt.started),event);
  return {ok:true};
}
const scoutRoutes=new Map([
  ['scout-models',['GET','/api/assistant/models']],
  ['scout-usage',['GET','/api/assistant/usage']],
  ['scout',['POST','/api/assistant']]
]);
const scout=createScoutHandler({
  apiKey:process.env.OPENAI_API_KEY,
  anthropicKey:process.env.ANTHROPIC_API_KEY || process.env.Claudekey,
  models:(process.env.SYNCHRONOUS_MODELS || 'gpt-6.2-sol,claude-opus-5-5').split(',').map(value=>value.trim()).filter(Boolean),
  secure:true
});
export default async function handler(req,res){
  res.setHeader('Cache-Control','private, no-store');res.setHeader('X-Content-Type-Options','nosniff');
  try{
    const url=new URL(req.url,'https://local.invalid'),action=url.searchParams.get('action'),id=url.searchParams.get('room') || '';
    const workspace=url.searchParams.get('space')==='files';
    const providerPath=url.pathname.match(/^\/api\/((?:accounts|calendars|onenote)\/.+)$/)?.[1] ||
      (url.searchParams.get('space')==='providers' && url.searchParams.get('route'));
    if(providerPath){
      check(/^(?:(?:accounts|calendars)\/(?:status|[a-z]+\/[a-z]+)|onenote\/[a-z]+)$/.test(providerPath),404,'Unknown app action.');
      const origin='https://'+req.headers.host;
      const store=workspaceFileStore(), auth={...store,cookie:'__Host-synchronous-files'};
      const key=process.env.SYNCHRONOUS_PROVIDER_KEY;
      const configured=hex.test(key || '');
      const handle=createCalendarProviders({workspaceOrigin:origin,env:configured?process.env:{},
        browserSession:providerBrowserSession(store,configured?Buffer.from(key,'hex'):null)});
      // Vercel can parse a JSON body before it reaches the shared provider handlers.
      let input=req;
      if(req.body!==undefined && !['GET','HEAD'].includes(req.method)){
        const raw=Buffer.isBuffer(req.body)?req.body:Buffer.from(typeof req.body==='string'?req.body:JSON.stringify(req.body));
        input=Object.assign(Readable.from([raw]),{method:req.method,headers:req.headers,url:req.url});
      }
      input.workspaceAccount=await session(req,auth);
      return await handle(input,res,'/api/'+providerPath);
    }
    const scoutRoute=workspace && scoutRoutes.get(action);
    if(workspace && !scoutRoute)check(['signup','login','session','logout','file-guest','file-open','file-head','file-list','file-create','file-save','file-access'].includes(action),404,'File action unavailable.');
    const auth=workspace?{...workspaceFileStore(),cookie:'__Host-synchronous-files'}:legacyAuth;
    if(scoutRoute){
      const [method,path]=scoutRoute;
      check(req.method===method,405,'Scout action unavailable.');
      const user=await session(req,auth);
      if(method==='POST'){
        const origin=req.headers.origin;
        check(origin && new URL(origin).host===req.headers.host && req.headers['sec-fetch-site']!=='cross-site',403,'Open Scout in the workspace.');
        if(user){
          await auth.meter('scout-'+sha(user),40);
          await auth.meter('scout-global',400);
        }
      }
      req.workspaceAccount=user || guestHandle(req,res,guestScout,true);
      req.scoutGuest=!user;
      return await scout(req,res,path,(status,value)=>{res.statusCode=status;json(res,value);});
    }
    if(req.method==='POST'){
      const origin=req.headers.origin;
      check(origin && new URL(origin).host===req.headers.host && req.headers['sec-fetch-site']!=='cross-site',403,'Open this action in the workspace.');
      const data=await body(req);
      if(action==='signup' || action==='login')return await login(req,res,data,action,auth);
      const registered=await session(req,auth);
      if(workspace && action==='file-guest'){
        const user=registered || await fileGuest(req,res,auth,true);
        check(user,409,'Could not start a guest workspace.');
        return json(res,{user,guest:!registered});
      }
      const user=registered || (workspace && action.startsWith('file-') && await fileGuest(req,res,auth));
      check(user,401,'Sign in to your workspace account.');
      if(['file-create','file-access','file-save'].includes(action))return json(res,await sharedFileAction(auth,user,action,url.searchParams.get('id'),data));
      if(action==='logout'){const key=sessionKey(req,auth);if(workspace)await auth.remove(key);else await del(root+key);cookie(res,'',0,auth);return json(res,{ok:true});}
      if(action==='create')return json(res,await createRoom(user,data));
      if(action==='manager-vote')return json(res,await voteForManager(user,id,data));
      if(action==='prepare-files')return json(res,await prepareFiles(user,id,data));
      if(action==='member')return json(res,await changeGroupMember(user,id,data));
      if(action==='send')return json(res,await append(user,id,data));
    }else if(req.method==='GET'){
      const registered=await session(req,auth);
      if(action==='session')return json(res,{user:registered});
      const user=registered || (workspace && action.startsWith('file-') && await fileGuest(req,res,auth));
      check(user,401,'Sign in to your workspace account.');
      if(workspace && action==='file-list'){
        const after=url.searchParams.get('after') || '';
        check(!after || idPattern.test(after),400,'Invalid file cursor.');
        const items=await auth.library(user,after);
        return json(res,{items:items.slice(0,100),next:items.length>100?items[99].id:null});
      }
      if(workspace && action==='file-head'){
        const fileId=url.searchParams.get('id');
        check(idPattern.test(fileId || ''),404,'Shared file unavailable.');
        const head=await auth.revision(fileId,user);
        check(head,404,'Shared file unavailable.');return json(res,head);
      }
      if(action==='file-open')return json(res,await sharedFileAction(auth,user,action,url.searchParams.get('id')));
      if(action==='inbox')return json(res,{rooms:await inbox(user)});
      const room=await openRoom(user,id);
      if(action==='history')return json(res,await eventHistory(room,user,url.searchParams.get('before')));
      if(action==='file'){
        const key=url.searchParams.get('key');check(hex.test(key),400,'Invalid attachment.');
        const blob=await get(root+'rooms/'+id+'/files/'+key,{access:'private',useCache:false});
        check(blob,404,'File unavailable.');res.setHeader('Content-Type','application/octet-stream');
        res.setHeader('Content-Disposition',"attachment; filename*=UTF-8''"+encodeURIComponent((url.searchParams.get('name') || 'Attachment').slice(0,200)).replace(/'/g,'%27'));
        return await pipeline(Readable.fromWeb(blob.stream),res);
      }
    }
    check(false,404,'Action unavailable.');
  }catch(error){
    if(res.headersSent){res.destroy();return;}
    if(error instanceof BlobStoreSuspendedError || /store has been suspended/i.test(error.message)){
      res.statusCode=503;
      return json(res,{error:'Workspace storage is suspended by the hosting provider. Shared files and Messages are unavailable until storage resumes.'});
    }
    res.statusCode=error.status || 503;
    if(!error.status)console.error('Collaboration storage:',error.name,String(error.message).replace(/vercel_blob_rw_\S+/gi,'[redacted]').slice(0,240));
    json(res,{error:error.status?error.message:'Workspace storage is temporarily unavailable. Please retry.'});
  }
}

export {session,body,check,read,write,json,meter};
