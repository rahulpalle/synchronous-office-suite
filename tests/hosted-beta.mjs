import test from 'node:test';
import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {randomUUID,createHmac} from 'node:crypto';
import {DatabaseSync} from 'node:sqlite';
import {createBetaHandler} from '../beta/server.mjs';
import {checkAccountFileQuota,issueInvite,issueRecovery} from '../beta/database.mjs';
import {createMeetingService,meetingNetwork} from '../meeting-service.mjs';

test('hosted accounts, durable files, concurrent saves, sharing permissions, session recovery and restart',async t=>{
  const directory=await mkdtemp(join(tmpdir(),'beta-account-test-'));
  let handler,db,refreshReports;
  const server=createServer((req,res)=>handler(req,res));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  const origin='http://127.0.0.1:'+server.address().port;
  const discovery='<action name="edit" ext="docx" urlsrc="http://office/browser/test/cool.html?"/><action name="edit" ext="xlsx" urlsrc="http://office/browser/test/cool.html?"/>';
  let officeAvailable=true;
  let alerts=0;
  const fixtureEnv={OPENAI_API_KEY:'fixture',SYNCHRONOUS_MODELS:'test-model',
    SYNCHRONOUS_STRIPE_SECRET:'fixture',SYNCHRONOUS_STRIPE_CUSTOMERS:'{"owner@example.test":"cus_Fixture"}',
    SYNCHRONOUS_TWILIO_ACCOUNT:'AC'+'a'.repeat(32),SYNCHRONOUS_TWILIO_TOKEN:'fixture',
    SYNCHRONOUS_TWILIO_VERIFY:'VA'+'a'.repeat(32),SYNCHRONOUS_TWILIO_MESSAGING:'MG'+'a'.repeat(32)};
  function start(){({handler,db,refreshReports}=createBetaHandler({directory,origin,editorOrigin:'http://localhost:9980',env:fixtureEnv,fetcher:async(url,options)=>{
    const address=new URL(url);
    if(address.pathname==='/cool/convert-to/pdf'){
      assert.equal(options.body.get('data').name,'preview.docx');
      return new Response('%PDF-1.7\nfixture',{headers:{'Content-Type':'application/pdf'}});
    }
    if(address.pathname==='/cool/convert-to/docx'){
      assert.equal(options.body.get('data').name,'preview.rtf');
      return new Response(Buffer.from('PK\x03\x04fixture'));
    }
    if(address.hostname==='api.openai.com')return Response.json({usage:{input_tokens:20,output_tokens:8,
      input_tokens_details:{cached_tokens:3},output_tokens_details:{reasoning_tokens:2}},output:[{content:[{type:'output_text',text:'Fixture answer'}]}]});
    if(address.hostname==='api.stripe.com'){
      assert.equal(options.body.get('customer'),'cus_Fixture');
      assert.equal(options.body.get('return_url'),origin+'/#settings-billing');
      return Response.json({url:'https://billing.stripe.com/p/session?secret=fixture'});
    }
    if(address.hostname==='verify.twilio.com'){
      if(address.pathname.endsWith('/Verifications')){
        assert.equal(options.body.get('To'),'+15550100123');
        return Response.json({sid:'VE'+'a'.repeat(32),status:'pending'});
      }
      return Response.json({status:options.body.get('Code')==='123456'?'approved':'pending'});
    }
    if(address.hostname==='api.twilio.com'){assert.equal(options.body.get('To'),'+15550100123');alerts++;return Response.json({status:'queued'});}
    return new Response(discovery,{status:officeAvailable?200:503});
  }}));}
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
  const inlinePreview=await request('/beta/preview/docx',{...owner,method:'POST',data:Buffer.from('attachment')});
  assert.equal(inlinePreview.status,200);
  assert.equal(inlinePreview.headers.get('content-type'),'application/pdf');
  assert.ok((await inlinePreview.text()).startsWith('%PDF-'));
  const richText=await request('/beta/preview/rtf?format=docx',{...owner,method:'POST',data:'fixture'});
  assert.equal(richText.status,200);
  assert.match(richText.headers.get('content-type'),/wordprocessingml.document$/);
  assert.equal((await request('/beta/preview/docx?format=pptx',{...owner,method:'POST',data:'fixture'})).status,400);
  assert.equal((await request('/beta/preview/docx',{method:'POST',data:'attachment'})).status,401);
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
  const reportingPath=join(directory,'reporting.sqlite');
  const reporting=new DatabaseSync(reportingPath);
  reporting.exec("CREATE TABLE sales(region TEXT, amount INTEGER); CREATE VIEW revenue AS SELECT region, amount FROM sales; INSERT INTO sales VALUES ('West', 12)");
  reporting.exec("CREATE TABLE sales_per_account(owner TEXT, amount INTEGER); CREATE VIEW scoped_revenue AS SELECT owner,amount FROM sales_per_account");
  const insertSale=reporting.prepare('INSERT INTO sales_per_account VALUES(?,?)');
  insertSale.run(owner.account,35);insertSale.run(guest.account,81);
  fixtureEnv.SYNCHRONOUS_REPORT_SOURCES=JSON.stringify([{id:'revenue',name:'Revenue',database:reportingPath,view:'revenue',
    columns:['region','amount'],accounts:[owner.account]},
  {id:'scoped',name:'Scoped revenue',database:reportingPath,view:'scoped_revenue',
    columns:['amount'],accountColumn:'owner',accounts:[owner.account,guest.account]}]);
  db.close();start();
  const scopedSource={id:'scoped',name:'Scoped revenue'};
  assert.deepEqual(await (await request('/api/report-sources',owner)).json(),{sources:[{id:'revenue',name:'Revenue'},scopedSource],backgroundRefresh:true});
  assert.deepEqual(await (await request('/api/report-sources',guest)).json(),{sources:[scopedSource],backgroundRefresh:true});
  assert.equal((await request('/api/report-sources/revenue',guest)).status,404);
  const {columns,rows}=await (await request('/api/report-sources/revenue',owner)).json();
  assert.deepEqual({columns,rows},{columns:['region','amount'],rows:[['West','12']]});
  const addReport=db.prepare('INSERT INTO state VALUES(?,?,?)');
  const scheduledReport=id=>({id:'scheduled-'+id,type:'Chart',content:{source:{databaseId:id},refreshSeconds:30}});
  addReport.run(owner.account,'synchronous.files',JSON.stringify(['revenue','scoped'].map(scheduledReport)));
  addReport.run(guest.account,'synchronous.files',JSON.stringify(['scoped'].map(scheduledReport)));
  const cachedPath='/api/report-sources/revenue?scheduled=1';
  const now=Date.now();
  await refreshReports(now);
  const scopedPath='/api/report-sources/scoped?scheduled=1';
  assert.deepEqual((await (await request(scopedPath,owner)).json()).rows,[['35']]);
  assert.deepEqual((await (await request(scopedPath,guest)).json()).rows,[['81']]);
  reporting.exec('UPDATE sales SET amount=27');
  await refreshReports(now+29000);
  assert.deepEqual((await (await request(cachedPath,owner)).json()).rows,[['West','12']]);
  await refreshReports(now+31000);
  assert.deepEqual((await (await request(cachedPath,owner)).json()).rows,[['West','27']]);
  assert.equal((await request(cachedPath,guest)).status,404);
  db.prepare('DELETE FROM state WHERE account=? AND key=?').run(owner.account,'synchronous.files');
  db.prepare('DELETE FROM state WHERE account=? AND key=?').run(guest.account,'synchronous.files');
  reporting.close();
  assert.deepEqual((await (await request('/api/report-sources/revenue',owner)).json()).rows,[['West','27']]);
  assert.equal((await request('/beta/state',{...guest,account:owner.account})).status,409);
  function jsonPost(path,identity,method,data){
    return request(path,{...identity,method,headers:{'Content-Type':'application/json'},data:JSON.stringify(data)});
  }
  const inbox='/beta/messages';
  const firstMessage={email:other,message:'Can you review the meeting notes?',id:randomUUID()};
  assert.equal((await request(inbox)).status,401);
  assert.equal((await jsonPost(inbox,owner,'POST',firstMessage)).status,201);
  assert.equal((await jsonPost(inbox,owner,'POST',firstMessage)).status,201);
  assert.equal((await jsonPost(inbox,owner,'POST',{...firstMessage,message:'Different message'})).status,409);
  const received=await (await request(inbox+'?with='+encodeURIComponent(email),guest)).json();
  assert.deepEqual(received.messages.map(item=>[item.message,item.outgoing]),[[firstMessage.message,0]]);
  const reply={email,message:'I can review them.',id:randomUUID(),replyTo:received.messages[0].id};
  assert.equal((await jsonPost(inbox,guest,'POST',reply)).status,201);
  assert.equal((await jsonPost(inbox,guest,'POST',reply)).status,201);
  assert.equal((await jsonPost(inbox,guest,'POST',{...reply,replyTo:null})).status,409);
  const thread=await (await request(inbox+'?with='+encodeURIComponent(other),owner)).json();
  assert.equal(thread.messages.length,2);
  assert.deepEqual([thread.messages[1].quoteOutgoing,thread.messages[1].quoteMessage],[1,firstMessage.message]);
  const thirdEmail='outsider@example.test';
  const third=await identity(await login(thirdEmail,{invite:issueInvite(db,thirdEmail)}));
  assert.equal((await jsonPost(inbox,third,'POST',{...reply,id:randomUUID()})).status,404);
  assert.deepEqual((await (await request(inbox,third)).json()).conversations,[]);
  assert.deepEqual((await (await request(inbox+'?with='+encodeURIComponent(email),third)).json()).messages,[]);
  const room='/api/meetings/'+randomUUID(), hostKey=randomUUID();
  const archiveHeaders={'X-Meeting-Archive':hostKey};
  assert.equal((await jsonPost(room+'/reserve',owner,'POST',{secret:hostKey})).status,200);
  assert.equal((await jsonPost(room+'/join',guest,'POST',{name:'Guest',hostKey})).status,403);
  const joined=await (await jsonPost(room+'/join',owner,'POST',{name:'Organizer',hostKey})).json();
  assert.equal(joined.archiveEnabled,true);
  const meetingPost=(action,data)=>request(room+'/'+action,{...owner,method:'POST',
    headers:{'Content-Type':'application/json','X-Participant':joined.id,Authorization:'Bearer '+joined.token},
    data:JSON.stringify(data)});
  assert.equal((await meetingPost('notes',{text:'Durable meeting notes',revision:0})).status,200);
  assert.equal((await (await meetingPost('end',{})).json()).archived,true);
  assert.equal((await request(room+'/archive',{...guest,headers:archiveHeaders})).status,404);
  assert.equal((await jsonPost('/api/assistant',owner,'POST',{model:'test-model',messages:[{role:'user',content:'Test usage'}],context:''})).status,200);
  const usagePath='/api/assistant/usage?days=30',usage=(await (await request(usagePath,owner)).json()).rows;
  assert.deepEqual(usage.map(({day,...row})=>row),[{model:'test-model',requests:1,measured:1,input:20,output:8,cached:3,reasoning:2}]);
  assert.equal((await (await request(usagePath,guest)).json()).rows.length,0);
  assert.deepEqual(await (await request('/beta/billing',guest)).json(),{configured:false});
  assert.equal((await jsonPost('/beta/billing',guest,'POST',{})).status,503);
  assert.deepEqual(await (await request('/beta/billing',owner)).json(),{configured:true});
  assert.equal((await (await jsonPost('/beta/billing',owner,'POST',{})).json()).url,'https://billing.stripe.com/p/session?secret=fixture');
  const peer=await identity(await login(email));
  assert.deepEqual(await (await request('/beta/account/sessions',owner)).json(),{otherSessions:1});
  assert.equal((await jsonPost('/beta/account/sessions',owner,'DELETE',{})).status,200);
  assert.equal((await request('/beta/state',peer)).status,401);
  assert.equal((await jsonPost('/beta/sms/start',owner,'POST',{phone:'+15550100123',consent:false})).status,400);
  assert.equal((await jsonPost('/beta/sms/start',owner,'POST',{phone:'+15550100123',consent:true})).status,200);
  assert.equal((await jsonPost('/beta/sms/verify',owner,'POST',{code:'999999'})).status,400);
  assert.equal((await jsonPost('/beta/sms/verify',owner,'POST',{code:'123456'})).status,200);
  assert.equal((await jsonPost('/beta/sms',owner,'PATCH',{enabled:true})).status,200);
  assert.equal((await (await request('/beta/sms',guest)).json()).number,null);
  const path='/beta/blobs/test-original',source=Buffer.from('test revision contents');
  assert.equal((await request(path,{...owner,method:'PUT',data:source})).status,200);
  assert.equal((await request(path,guest)).status,404);
  assert.equal((await request(path,{...owner,method:'PUT',data:source})).status,200);
  assert.deepEqual(await (await request('/beta/storage',owner)).json(),{used:source.length,quota:10_000_000_000});
  assert.deepEqual(await (await request('/beta/storage',guest)).json(),{used:0,quota:10_000_000_000});
  assert.doesNotThrow(()=>checkAccountFileQuota(db,owner.account,10_000_000_000-source.length));
  assert.throws(()=>checkAccountFileQuota(db,owner.account,10_000_000_001-source.length),{status:413});
  assert.deepEqual((await (await request('/beta/storage?details=1',owner)).json()).revisions,[{key:'test-original',bytes:source.length}]);
  const key='synchronous.files';
  const file={id:'sample-one',type:'Doc',name:'Test',officeExtension:'docx',officeBlob:'test-original',updated:Date.now()};
  const next=[file];
  function write(who,before,after){return request('/beta/state',{...who,method:'PATCH',data:JSON.stringify([{key,before:before===null?null:JSON.stringify(before),after:JSON.stringify(after)}])});}
  assert.equal((await write(owner,null,next)).status,200);
  assert.equal((await (await request('/beta/storage',owner)).json()).used,source.length+Buffer.byteLength(JSON.stringify(next)));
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
  assert.equal((await request(prefix+'/insert-chart',{...owner,method:'POST',headers:{'If-Match':'older'},data:'chart edit'})).status,409);
  assert.equal((await request(prefix+'/insert-chart',{...owner,method:'POST',headers:{'If-Match':'test-original'},data:'chart edit'})).status,423);
  assert.equal((await request(prefix+'/insert-chart',{...guest,method:'POST',headers:{'If-Match':'test-original'},data:'chart edit'})).status,403);
  const wopi='/wopi/files/'+doc.id+'/contents?access_token='+session.token;
  assert.equal((await request(wopi)).status,200);
  const ownerSession=await (await request(prefix+'/session',{...owner,method:'POST'})).json();
  const ownerWopi='/wopi/files/'+ownerSession.room+'/contents?access_token='+ownerSession.token;
  assert.equal((await request(prefix+'/editors',{...owner,method:'DELETE',data:JSON.stringify({email:other})})).status,200);
  assert.equal((await request(wopi)).status,401);
  assert.equal((await request(ownerWopi,{method:'POST',headers:{'X-WOPI-Override':'PUT'},data:'obsolete edit'})).status,401);
  const inserted=await request(prefix+'/insert-chart',{...owner,method:'POST',headers:{'If-Match':'test-original'},data:'owner revision with chart'});
  assert.equal(inserted.status,200);
  assert.notEqual((await inserted.json()).officeBlob,'test-original');
  assert.equal(await (await request(prefix+'/file',owner)).text(),'owner revision with chart');
  assert.equal((await request(prefix+'/insert-chart',{...owner,method:'POST',headers:{'If-Match':'test-original'},data:'outdated insert'})).status,409);
  const nextSession=await (await request(prefix+'/session',{...owner,method:'POST'})).json();
  assert.notEqual(nextSession.room,ownerSession.room);
  assert.equal((await request('/wopi/files/'+nextSession.room+'/contents?access_token='+nextSession.token)).status,200);
  const receipt=randomUUID(),confirmation=prefix+'/info?save='+receipt;
  assert.equal((await (await request(confirmation,owner)).json()).committed,false);
  const stored=await request('/wopi/files/'+nextSession.room+'/contents?access_token='+nextSession.token,{method:'POST',headers:{'X-WOPI-Override':'PUT','X-COOL-WOPI-ExtendedData':receipt},data:'updated bytes'});
  assert.equal(stored.status,200);
  assert.equal((await (await request(confirmation,owner)).json()).committed,true);
  assert.equal((await request(prefix+'/file',guest)).status,404);
  const archiveKey=randomUUID(), archivePath='/beta/blobs/'+archiveKey;
  assert.equal((await request(archivePath,{...owner,method:'PUT',data:'meeting archive fixture'})).status,200);
  const latest=JSON.parse((await (await request('/beta/state',owner)).json())[key]);
  const note={id:randomUUID(),type:'Note',name:'Meeting archive',content:'Decision',updated:Date.now(),meetingArchiveKey:archiveKey};
  assert.equal((await write(owner,latest,[...latest,note])).status,200);
  await request(archivePath,{...owner,method:'DELETE'});
  assert.equal((await request(archivePath,guest)).status,404);
  db.close();start();
  const {sessions}=await (await request(room+'/archive',{...owner,headers:archiveHeaders})).json();
  const retainedMessages=await (await request(inbox+'?with='+encodeURIComponent(other),owner)).json();
  assert.deepEqual(retainedMessages.messages.map(item=>[item.message,item.outgoing]),[[firstMessage.message,1],['I can review them.',0]]);
  assert.equal(sessions.length,1);
  const material=await (await request(room+'/archive/'+sessions[0].id+'/summary',{...owner,headers:archiveHeaders})).json();
  assert.equal(material.notes,'Durable meeting notes');
  assert.deepEqual((await (await request(usagePath,owner)).json()).rows,usage);
  assert.deepEqual(Buffer.from(await (await request(path,owner)).arrayBuffer()),source);
  assert.equal(await (await request(archivePath,owner)).text(),'meeting archive fixture');
  assert.equal((await (await request('/beta/state',guest)).json())[key],undefined);
  const recover=issueRecovery(db,email);
  assert.equal((await login(other,{recover})).status,403);
  const fresh=await identity(await login(email,{recover,password:'a-different-test-password'}));
  assert.equal((await request('/beta/state',owner)).status,401);
  assert.equal((await login(email)).status,401);
  assert.equal((await request('/beta/state',fresh)).status,200);
  assert.equal((await jsonPost('/beta/account/password',fresh,'POST',{current:'a-different-test-password',next:'another-fixture-password'})).status,200);
  assert.equal(alerts,1);
  assert.equal((await jsonPost('/beta/sms',fresh,'DELETE',{})).status,200);
  assert.equal((await (await request('/beta/sms',fresh)).json()).enabled,false);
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
