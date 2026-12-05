import test from 'node:test';
import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {randomUUID,createHmac} from 'node:crypto';
import {createBetaHandler} from '../beta/server.mjs';
import {issueInvite,issueRecovery} from '../beta/database.mjs';
import {createMeetingService,meetingNetwork} from '../meeting-service.mjs';

test('hosted accounts, durable files, concurrent saves, sharing permissions, session recovery and restart',async t=>{
  const directory=await mkdtemp(join(tmpdir(),'beta-account-test-'));
  let handler,db;
  const server=createServer((req,res)=>handler(req,res));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  const origin='http://127.0.0.1:'+server.address().port;
  const discovery='<action name="edit" ext="docx" urlsrc="http://office/browser/test/cool.html?"/><action name="edit" ext="xlsx" urlsrc="http://office/browser/test/cool.html?"/>';
  let officeAvailable=true;
  function start(){({handler,db}=createBetaHandler({directory,origin,editorOrigin:'http://localhost:9980',fetcher:async()=>new Response(discovery,{status:officeAvailable?200:503})}));}
  start();
  t.after(async()=>{await new Promise(resolve=>server.close(resolve));db.close();await rm(directory,{recursive:true,force:true});});
  function request(path,{method='GET',cookie,account,data,headers}={}){
    return fetch(origin+path,{method,redirect:'manual',headers:{origin,...(cookie?{cookie}:{}),...(account?{'X-Workspace-Account':account}:{}),...headers},body:data});
  }
  const password='dedicated-test-password';
  function login(email,extra={}){return request('/beta/login',{method:'POST',data:new URLSearchParams({email,password,...extra})});}
  async function identity(res){assert.equal(res.status,200);const cookie=res.headers.get('set-cookie').split(';')[0];const script=await (await request('/beta/session.js',{cookie})).text();const {id}=JSON.parse(script.slice('window.betaAccount='.length,-1));return {cookie,account:id};}
  const email='owner@example.test',other='guest@example.test',invite=issueInvite(db,email);
  assert.equal((await request('/')).status,302);
  assert.equal((await request('/beta/state')).status,401);
  assert.equal((await request('/readyz')).status,200);
  officeAvailable=false;assert.equal((await request('/readyz')).status,503);officeAvailable=true;
  assert.equal((await request('/beta/login',{method:'POST',headers:{origin:'https://wrong.example'}})).status,403);
  assert.equal((await login(other,{invite})).status,403);
  const owner=await identity(await login(email,{invite}));
  const home=await (await request('/',owner)).text();
  const scripts=Array.from(home.matchAll(/<script\b[^>]*\bsrc="([^"]+)"/g),match=>new URL(match[1],origin).pathname);
  for(const script of scripts){
    const asset=await request(script,owner);
    assert.equal(asset.status,200,'Signed-in workspace script '+script);
    assert.match(asset.headers.get('content-type') || '',/javascript/);
    await asset.arrayBuffer();
  }
  assert.equal((await login(email,{invite})).status,403);
  const guest=await identity(await login(other,{invite:issueInvite(db,other)}));
  assert.equal((await request('/beta/state',{...guest,account:owner.account})).status,409);
  const path='/beta/blobs/test-original',source=Buffer.from('test revision contents');
  assert.equal((await request(path,{...owner,method:'PUT',data:source})).status,200);
  assert.equal((await request(path,guest)).status,404);
  const key='synchronous.files';
  const file={id:'sample-one',type:'Doc',name:'Test',officeExtension:'docx',officeBlob:'test-original',updated:Date.now()};
  const next=[file];
  function write(who,before,after){return request('/beta/state',{...who,method:'PATCH',data:JSON.stringify([{key,before:before===null?null:JSON.stringify(before),after:JSON.stringify(after)}])});}
  assert.equal((await write(owner,null,next)).status,200);
  const tag=(await request('/beta/state',owner)).headers.get('etag');
  const cacheCheck=()=>request('/beta/state',{...owner,headers:{'If-None-Match':tag}});
  assert.ok(tag);assert.equal((await cacheCheck()).status,304);
  const changed=[{...file,name:'Revised'}],also=[file,{id:'a-note',type:'Note',name:'Personal note'}];
  assert.equal((await write(owner,next,changed)).status,200);
  assert.equal((await cacheCheck()).status,200);
  const merged=await write(owner,next,also);assert.equal(merged.status,200);
  assert.deepEqual(JSON.parse((await merged.json())[key]),[changed[0],also[1]]);
  const starred=await write(owner,next,[{...file,starred:true,updated:file.updated+10}]);
  assert.equal(starred.status,200);
  const currentFiles=JSON.parse((await starred.json())[key]);
  assert.equal(currentFiles[0].name,'Revised');assert.equal(currentFiles[0].starred,true);
  assert.equal(currentFiles[0].updated,file.updated+10);
  assert.equal((await write(owner,next,[])).status,409);
  assert.equal((await write(owner,next,[{...file,name:'Another title'}])).status,409);
  const doc=await (await request('/beta/office/open',{...owner,method:'POST',data:JSON.stringify({local:file.id})})).json();
  const prefix='/beta/office/'+doc.id;
  assert.equal((await request(prefix+'/info',guest)).status,404);
  assert.equal((await request(prefix+'/editors',{...owner,method:'POST',data:JSON.stringify({email:other})})).status,200);
  const sharedFiles=await (await request('/beta/office/shared',guest)).json();
  assert.deepEqual(sharedFiles.map(({name,updated})=>({name,updated})),[{name:'Revised',updated:currentFiles[0].updated}]);
  assert.equal((await request(prefix+'/file',guest)).status,200);
  const session=await (await request(prefix+'/session',{...guest,method:'POST'})).json();
  const wopi='/wopi/files/'+doc.id+'/contents?access_token='+session.token;
  assert.equal((await request(wopi)).status,200);
  const ownerSession=await (await request(prefix+'/session',{...owner,method:'POST'})).json();
  const ownerWopi='/wopi/files/'+ownerSession.room+'/contents?access_token='+ownerSession.token;
  assert.equal((await request(prefix+'/editors',{...owner,method:'DELETE',data:JSON.stringify({email:other})})).status,200);
  assert.equal((await request(wopi)).status,401);
  assert.equal((await request(ownerWopi,{method:'POST',headers:{'X-WOPI-Override':'PUT'},data:'obsolete edit'})).status,401);
  const nextSession=await (await request(prefix+'/session',{...owner,method:'POST'})).json();
  assert.notEqual(nextSession.room,ownerSession.room);
  assert.equal((await request('/wopi/files/'+nextSession.room+'/contents?access_token='+nextSession.token)).status,200);
  const receipt=randomUUID(),confirmation=prefix+'/info?save='+receipt;
  assert.equal((await (await request(confirmation,owner)).json()).committed,false);
  const stored=await request('/wopi/files/'+nextSession.room+'/contents?access_token='+nextSession.token,{method:'POST',headers:{'X-WOPI-Override':'PUT','X-COOL-WOPI-ExtendedData':receipt},data:'updated bytes'});
  assert.equal(stored.status,200);
  assert.equal((await (await request(confirmation,owner)).json()).committed,true);
  assert.equal((await request(prefix+'/file',guest)).status,404);
  db.close();start();
  assert.deepEqual(Buffer.from(await (await request(path,owner)).arrayBuffer()),source);
  assert.equal((await (await request('/beta/state',guest)).json())[key],undefined);
  const recover=issueRecovery(db,email);
  assert.equal((await login(other,{recover})).status,403);
  const fresh=await identity(await login(email,{recover,password:'a-different-test-password'}));
  assert.equal((await request('/beta/state',owner)).status,401);
  assert.equal((await login(email)).status,401);
  assert.equal((await request('/beta/state',fresh)).status,200);
  assert.equal((await request('/beta/logout',{...fresh,method:'POST'})).status,200);
  assert.equal((await request('/beta/state',fresh)).status,401);
});

test('a meeting join issues unique expiring TURN credentials',async t=>{
  const secret='ephemeral-relay-service-test-secret-long';
  const config=meetingNetwork({SYNCHRONOUS_TURN_SECRET:secret,SYNCHRONOUS_TURN_URLS:'turn:relay.example:3478?transport=tcp'});
  const handle=createMeetingService(config);
  const server=createServer((req,res)=>handle(req,res,req.url));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  t.after(()=>new Promise(resolve=>server.close(resolve)));
  const url='http://127.0.0.1:'+server.address().port+'/api/meetings/'+randomUUID()+'/join';
  const credentials=[];
  for(const name of ['first','second']){
    const response=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name})});
    assert.equal(response.status,201);const account=await response.json();
    const [ice]=account.iceServers;assert.deepEqual(ice.urls,config.turnUrls);
    assert.equal(ice.credential,createHmac('sha1',secret).update(ice.username).digest('base64'));
    assert.ok(Number(ice.username.split(':')[0])>Date.now()/1000);credentials.push(ice.credential);
  }
  assert.notEqual(credentials[0],credentials[1]);
});

test('hosted OAuth grants survive restart, refresh once across concurrent views and disconnect',async t=>{
  const directory=await mkdtemp(join(tmpdir(),'beta-provider-test-'));
  const env={SYNCHRONOUS_PROVIDER_KEY:'ab'.repeat(32),SYNCHRONOUS_GOOGLE_CLIENT_ID:'test-registration',SYNCHRONOUS_GOOGLE_CLIENT_SECRET:'test-client-secret'};
  let handler,db,refreshes=0;
  const upstream=async(url,options)=>{
    if(String(url)==='https://oauth2.googleapis.com/token'){
      if(options.body.get('grant_type')==='authorization_code')return Response.json({access_token:'expired-test-token',refresh_token:'fixture-private-refresh',expires_in:-1});
      assert.equal(options.body.get('grant_type'),'refresh_token');assert.equal(options.body.get('refresh_token'),'fixture-private-refresh');
      refreshes++;await new Promise(resolve=>setTimeout(resolve,25));
      return Response.json({access_token:'renewed-test-token',refresh_token:'rotated-test-refresh',expires_in:3600});
    }
    assert.equal(new URL(url).hostname,'www.googleapis.com');
    assert.equal(new Headers(options.headers).get('Authorization'),'Bearer renewed-test-token');
    return Response.json({items:[]});
  };
  const server=createServer((req,res)=>handler(req,res));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  const origin='http://127.0.0.1:'+server.address().port;
  function start(){({db,handler}=createBetaHandler({directory,origin,editorOrigin:'http://localhost:9980',env,fetcher:upstream}));}
  start();
  t.after(async()=>{await new Promise(resolve=>server.close(resolve));db.close();await rm(directory,{recursive:true,force:true});});
  const email='calendar@example.test',invite=issueInvite(db,email);
  const auth=await fetch(origin+'/beta/login',{method:'POST',headers:{origin},body:new URLSearchParams({email,invite,password:'mock-beta-password'})});
  const cookie=auth.headers.get('Set-Cookie').split(';')[0],id=db.prepare('SELECT id FROM accounts WHERE email=?').get(email).id;
  const headers={origin,cookie,'X-Workspace-Account':id,'X-Workspace-Calendar':'1'};
  const connect=await fetch(origin+'/api/calendars/google/connect',{redirect:'manual',headers});
  const pendingCookie=connect.headers.get('Set-Cookie').split(';')[0];
  const authURL=new URL(connect.headers.get('location'));
  assert.equal(authURL.searchParams.get('access_type'),'offline');
  const callback=await fetch(origin+'/api/calendars/google/callback?code=fixture&state='+authURL.searchParams.get('state'),{redirect:'manual',headers:{...headers,cookie:cookie+'; '+pendingCookie}});
  assert.equal(callback.status,302);
  const encrypted=Buffer.from(db.prepare('SELECT encrypted FROM grants').get().encrypted);
  assert.ok(!encrypted.includes('fixture-private-refresh'));
  db.close();start();
  const status=async()=>(await (await fetch(origin+'/api/calendars/status',{headers})).json()).google.connected;
  assert.equal(await status(),true);
  const endpoint=origin+'/api/calendars/google/events?start=2026-12-01T00:00:00Z&end=2026-12-31T00:00:00Z';
  const read=()=>fetch(endpoint,{headers});
  for(const response of await Promise.all([read(),read()]))assert.equal(response.status,200);
  assert.equal(refreshes,1);
  assert.equal((await fetch(origin+'/api/calendars/google/disconnect',{method:'POST',headers})).status,200);
  assert.equal(await status(),false);
  assert.equal((await read()).status,401);
});
