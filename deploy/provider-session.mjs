import {createHash,randomBytes} from 'node:crypto';
import {encryptGrant,decryptGrant} from '../beta/provider-grants.mjs';

// A browser explicitly connecting a provider gets its own eight-hour session.
// Only the opaque token travels in the cookie. Grants stay in private storage.
export function providerBrowserSession(store,key){
  return async(req,res,create)=>{
    if(!key)return;
    let token=(req.headers.cookie || '').match(/(?:^|;\s*)__Host-synchronous-apps=([a-f0-9]{64})(?:;|$)/)?.[1];
    if(!token){
      if(!create)return;
      token=randomBytes(32).toString('hex');
      res.setHeader('Set-Cookie','__Host-synchronous-apps='+token+'; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=28800');
    }
    const scope=req.workspaceAccount?'user/'+req.workspaceAccount:'guest';
    const path='provider-sessions/'+createHash('sha256').update(scope+'/'+token).digest('hex');
    const record=await store.read(path);
    if(!record && !create)return;
    const data=record?decryptGrant(key,path,Buffer.from(record.value,'base64')):{accounts:{},pending:{}};
    for(const account of Object.values(data.accounts)){
      if(account.pages)account.pages=new Map(account.pages);
    }
    const serialize=()=>JSON.stringify(data,(_key,value)=>value instanceof Map?[...value]:value);
    const original=serialize();
    return {...data,async persist(){
      const serialized=serialize();
      if(serialized===original)return;
      const value=encryptGrant(key,path,JSON.parse(serialized)).toString('base64');
      await store.write(path,value,{ifMatch:record?.etag,ttlDays:1});
    }};
  };
}
