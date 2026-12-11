import assert from 'node:assert/strict';
import {randomBytes,createHash} from 'node:crypto';
import {test} from 'node:test';
import {createCalendarProviders} from '../calendar-providers.mjs';
import {providerBrowserSession} from '../deploy/provider-session.mjs';

test('guests can connect a private app across server instances with browser-scoped consent',async()=>{
  const records=new Map(),key=randomBytes(32);
  const store={read:async path=>records.get(path),write:async(path,value,{ifMatch})=>{
    assert.equal(records.get(path)?.etag,ifMatch);
    records.set(path,{value,etag:(ifMatch || 0)+1});
  }};
  const origin='https://workspace.example',env={SYNCHRONOUS_GOOGLE_CLIENT_ID:'test-client',SYNCHRONOUS_GOOGLE_CLIENT_SECRET:'test-secret'};
  let cookie='',challenge;
  const call=async(path,{otherBrowser=false,method='GET',user}={})=>{
    const headers={},res={setHeader:(k,v)=>{headers[k]=v;},writeHead(status,h){this.status=status;Object.assign(headers,h);},end(value){this.value=value;}};
    const upstream=async(url,options)=>{
      assert.equal(url,'https://oauth2.googleapis.com/token');
      assert.equal(createHash('sha256').update(options.body.get('code_verifier')).digest('base64url'),challenge);
      return Response.json({access_token:'private-provider-token',expires_in:3600});
    };
    const handle=createCalendarProviders({env,workspaceOrigin:origin,upstream,browserSession:providerBrowserSession(store,key)});
    await handle({method,url:path,workspaceAccount:user,headers:{origin,'x-workspace-calendar':'1',cookie:otherBrowser?'':cookie}},res,path.split('?')[0]);
    if(headers['Set-Cookie'])cookie=headers['Set-Cookie'].split(';')[0];
    return {status:res.status,location:headers.Location,data:res.value && JSON.parse(res.value)};
  };
  const start=await call('/api/accounts/gmail/connect');
  assert.equal(start.status,302);
  const oauth=new URL(start.location);
  challenge=oauth.searchParams.get('code_challenge');
  const cb='/api/accounts/gmail/callback?code=fixture&state='+oauth.searchParams.get('state');
  assert.equal((await call(cb,{otherBrowser:true})).status,401);
  assert.equal((await call(cb)).status,302);
  assert.equal((await call(cb)).status,400);
  assert.equal((await call('/api/accounts/gmail/status')).data.connected,true);
  assert.equal((await call('/api/accounts/gmail/status',{otherBrowser:true})).data.connected,false);
  assert.equal((await call('/api/accounts/gmail/status',{user:'named-member'})).data.connected,false);
  assert.ok(!JSON.stringify([...records.values()]).includes('private-provider-token'));
  assert.equal((await call('/api/accounts/gmail/disconnect',{method:'POST'})).status,200);
  assert.equal((await call('/api/accounts/gmail/status')).data.connected,false);
});
