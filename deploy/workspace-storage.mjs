import {randomBytes} from 'node:crypto';

// Version 7 file IDs identify the dedicated workspace store. Older links use v4 IDs.
function makeWorkspaceId(){
  const bytes=randomBytes(16);
  bytes.writeUIntBE(Date.now(),0,6);
  bytes[6]=(bytes[6]&15)|112;bytes[8]=(bytes[8]&63)|128;
  const hex=bytes.toString('hex');
  return [hex.slice(0,8),hex.slice(8,12),hex.slice(12,16),hex.slice(16,20),hex.slice(20)].join('-');
}
export function workspaceFileStore(env=process.env) {
  const url=env.SYNCHRONOUS_FILES_SUPABASE_URL, key=env.SYNCHRONOUS_FILES_SUPABASE_SECRET;
  if(!url || !key)throw Object.assign(Error('The Synchronous Office Workspace database is not connected yet.'),{status:503});
  async function rpc(name,parameters){
    const endpoint=new URL('/rest/v1/rpc/'+name,url);
    const response=await fetch(endpoint,{method:'POST',headers:{apikey:key,'Content-Type':'application/json',
      ...(key.startsWith('eyJ')?{Authorization:'Bearer '+key}:{})},
      body:JSON.stringify(parameters),signal:AbortSignal.timeout(10000)});
    if(response.status===402)throw Object.assign(Error('File sharing is unavailable because the storage provider has restricted this workspace. The workspace owner can check usage in Supabase.'),{status:503});
    if(!response.ok)throw Object.assign(Error('The shared workspace database is unavailable. Please retry.'),{status:503});
    const body=await response.text();
    return body?JSON.parse(body):null;
  }
  async function request(operation,path,value=null,expected=null,ttl=null,limitMessage='Hourly limit reached. Try again later.'){
    const result=await rpc('synchronous_file_store',{operation,path,payload:value,expected,ttl});
    if(result?.conflict)throw Object.assign(Error('The file changed. Reload the latest version.'),{status:412});
    if(result?.limited)throw Object.assign(Error(limitMessage),{status:429});
    return result;
  }
  return {
    makeId:makeWorkspaceId,read:path=>request('read',path),
    revision:(id,user)=>rpc('synchronous_file_revision',{file_id:id,member_name:user}),
    library:(user,after)=>rpc('synchronous_file_library',{member_name:user,after_id:after}),
    write:(path,value,options={})=>request('write',path,value,options.ifMatch??null,options.ttlDays??null),
    insert:async(path,value)=>(await request('insert',path,value)).value,
    meter:(key,limit)=>request('meter','meter/'+key+'/'+Math.floor(Date.now()/3600000),limit,null,1),
    meterDaily:(key,limit)=>request('meter','meter/daily-'+key+'/'+Math.floor(Date.now()/86400000),limit,null,2,
      'Guest Scout’s daily allowance is used up. It resets at midnight UTC.'),
    remove:path=>request('delete',path)
  };
}
