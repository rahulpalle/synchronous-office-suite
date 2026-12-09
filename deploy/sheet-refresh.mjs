import {lookup} from 'node:dns/promises';
import {get as httpsGet} from 'node:https';
import {isIP} from 'node:net';
import {Readable} from 'node:stream';
import queryData from '../query-data.js';
import {Worker} from 'node:worker_threads';
import {join} from 'node:path';
import {setTimeout as pause} from 'node:timers/promises';
import {randomUUID,timingSafeEqual} from 'node:crypto';
import {waitUntil} from '@vercel/functions';
import {list,del} from '@vercel/blob';
import {check,session,body,read,write,json,meter} from './collab.mjs';

const prefix='sheet-schedules/',root='collab-v1/',idPattern=/^[a-f0-9-]{36}$/;
function publicAddress(address){
  if(isIP(address)!==4)return false;
  const [a,b,c]=address.split('.').map(Number);
  return a>0 && a<224 && ![10,127].includes(a) && !(a===100 && b>=64 && b<=127) &&
    !(a===169 && b===254) && !(a===172 && b>=16 && b<=31) &&
    !(a===192 && ([0,168].includes(b) || (b===88 && c===99))) &&
    !(a===198 && ([18,19].includes(b) || (b===51 && c===100))) && !(a===203 && b===0 && c===113);
}
async function fetchFeed(raw,grouping){
  const url=new URL(raw);
  check(url.protocol==='https:' && !url.username && !url.password && !url.hash && !url.port,400,'Choose a public HTTPS feed.');
  const addresses=await lookup(url.hostname,{family:4,all:true});
  check(addresses.length && addresses.every(x=>publicAddress(x.address)),400,'Choose a publicly reachable feed.');
  return new Promise((resolve,reject)=>{
    const request=httpsGet(url,{agent:false,signal:AbortSignal.timeout(12000),headers:{'User-Agent':'Synchronous-Sheets/1.0'},
      lookup:(_name,opts,cb)=>opts.all?cb(null,[addresses[0]]):cb(null,addresses[0].address,4)},response=>{
      if(response.statusCode!==200){response.destroy();reject(Error('The feed returned HTTP '+response.statusCode+'.'));return;}
      if(grouping){
        queryData.readGroupedCSV({stream:()=>Readable.toWeb(response)},grouping,undefined,64*1024*1024)
          .then(result=>resolve(result.matrix),reject);
        return;
      }
      let size=0;const buffers=[];
      response.on('data',chunk=>{size+=chunk.length;if(size>4*1024*1024)response.destroy(Error('The feed exceeds 4 MB.'));else buffers.push(chunk);});
      response.on('error',reject);response.on('end',()=>resolve(Buffer.concat(buffers).toString('utf8')));
    });
    request.on('error',reject);
  });
}
async function execute(query){
  if(query.purpose==='report' && query.grouping){
    if(query.connector!=='web' || query.format!=='csv' || !queryData.validCSVGrouping(query.grouping))throw Error('Invalid grouped CSV feed.');
    const rows=await fetchFeed(query.url,query.grouping);
    if(Buffer.byteLength(JSON.stringify(rows))>2*1024*1024)throw Error('The grouped result exceeds 2 MiB.');
    return rows;
  }
  const text=query.connector==='web'?await fetchFeed(query.url):'';
  return new Promise((resolve,reject)=>{
    const worker=new Worker(join(__dirname,'query-worker.cjs'),{workerData:{query,text},resourceLimits:{maxOldGenerationSizeMb:80,stackSizeMb:3}});
    const timeout=setTimeout(()=>{worker.terminate();reject(Error('The query took too long.'));},12000);
    worker.once('message',v=>{clearTimeout(timeout);v.error?reject(Error(v.error)):resolve(v.rows);});
    worker.once('error',e=>{clearTimeout(timeout);reject(e);});
    worker.once('exit',code=>{clearTimeout(timeout);if(code)reject(Error('The query exceeded the worker limit.'));});
  });
}
async function refresh(path,entry,trigger){
  const attemptedAt=Date.now();
  let rows;
  try{
    rows=await execute(entry.value.query);
    if(entry.value.query.purpose==='report' && entry.value.rows?.[0].some(field=>!rows[0].includes(field)))throw Error('The feed schema changed. Reconnect the source before refreshing.');

  }catch(error){
    await write(path,{...entry.value,attemptedAt,error:error.message.slice(0,400)},{ifMatch:entry.etag});
    return false;
  }
  await write(path,{...entry.value,rows,scheduledDay:new Date(attemptedAt).toISOString().slice(0,10),completedAt:attemptedAt,attemptedAt,trigger,error:null},{ifMatch:entry.etag});
  return true;
}
function authenticateScheduler(req){
  const secret=process.env.CRON_SECRET;
  const auth=Buffer.from(req.headers.authorization || ''),expected=Buffer.from('Bearer '+secret);
  check(secret && auth.length===expected.length && timingSafeEqual(auth,expected),401,'Scheduler authentication required.');
}
async function storageOperation(operation,request){
  for(let attempt=0;;attempt++){
    try{return await request();}
    catch(e){
      if(e.storageDenied)throw e;
      if(attempt<2){await pause(250*(attempt+1));continue;}
      // The authenticated scheduler receives a diagnostic without customer queries or file paths.
      const kind=String(e?.constructor?.name || 'Error').replace(/[^A-Za-z0-9_]/g,'').slice(0,60);
      const httpStatus=/Failed to fetch blob: (\d{3})/.exec(String(e?.message))?.[1];
      const reason=httpStatus?kind+' HTTP '+httpStatus:kind;
      console.error('Sheet refresh storage failure',operation,reason);
      throw Object.assign(Error(operation+' failed ('+reason+').'),{status:503});
    }
  }
}
async function runBatch(cursor,trigger){
  const started=Date.now(),date=new Date().toISOString().slice(0,10);
  let updated=0,failed=0,more=false;
  do{
    const page=await storageOperation('List schedules',()=>list({prefix:root+prefix,cursor,limit:4}));
    await Promise.all(page.blobs.map(async blob=>{
      const [owner,id,...rest]=blob.pathname.slice((root+prefix).length).split('/');
      if(rest.length || !/^[a-z][a-z0-9_-]{2,31}$/.test(owner) || !idPattern.test(id))return;
      const path=blob.pathname.slice(root.length),entry=await storageOperation('Read schedule',()=>read(path));
      if(!entry || entry.value.scheduledDay===date)return;
      try{if(await refresh(path,entry,trigger))updated++;else failed++;}catch{failed++;}
    }));
    cursor=page.cursor;more=page.hasMore;
  }while(more && Date.now()-started<65000);
  if(more){
    const host=process.env.VERCEL_PROJECT_PRODUCTION_URL || 'synchronousoffice.vercel.app';
    if(!/^[a-z0-9-]+\.vercel\.app$/i.test(host))throw Error('Invalid scheduler host.');
    const response=await fetch('https://'+host+'/api/sheet-refresh?'+new URLSearchParams({action:'continue',cursor,trigger}),{redirect:'error',signal:AbortSignal.timeout(10000),headers:{Authorization:'Bearer '+process.env.CRON_SECRET}});
    if(response.status!==202)throw Error('Could not continue refresh batch.');
  }
  return {updated,failed,more};
}
export default async function handler(req,res){
  res.setHeader('Cache-Control','private, no-store');
  try{
    const url=new URL(req.url,'https://workspace.invalid'),action=url.searchParams.get('action');
    if(req.method==='GET' && (!action || action==='continue')){
      authenticateScheduler(req);
      if(action==='continue'){
        const cursor=url.searchParams.get('cursor');check(cursor && cursor.length<=8192,400,'Missing batch cursor.');
        waitUntil(runBatch(cursor,url.searchParams.get('trigger')==='timer'?'timer':'manual'));res.statusCode=202;return json(res,{accepted:true});
      }
      return json(res,await runBatch(undefined,req.headers['user-agent']==='vercel-cron/1.0'?'timer':'manual'));
    }
    const user=await session(req);check(user,401,'Sign in on the Messages page to use cloud refresh.');
    if(req.method==='GET' && action==='list'){
      const page=await list({prefix:root+prefix+user+'/',limit:20});
      const jobs=await Promise.all(page.blobs.map(async blob=>{
        const row=(await read(blob.pathname.slice(root.length)))?.value;
        return row && row.query.purpose!=='report' && {id:blob.pathname.split('/').at(-1),name:row.query.title,completedAt:row.completedAt,error:row.error};
      }));
      return json(res,{jobs:jobs.filter(Boolean)});
    }
    const id=url.searchParams.get('id');check(idPattern.test(id),400,'Invalid schedule.');
    const path=prefix+user+'/'+id;
    if(req.method==='GET' && (action==='result'||action==='workbook')){
      const result=await read(path);check(result,404,'Schedule unavailable.');
      const {rows,completedAt,error,attemptedAt,trigger}=result.value;
      if(action==='workbook')return json(res,{query:result.value.query,rows,completedAt,error});
      return json(res,{rows:Number(url.searchParams.get('since'))<completedAt?rows:undefined,completedAt,error,attemptedAt,trigger});
    }
    check(req.method==='POST' && req.headers.origin && new URL(req.headers.origin).host===req.headers.host && req.headers['sec-fetch-site']!=='cross-site',403,'Open this action in the workspace.');
    const data=await body(req);
    if(action==='stop'){await del(root+path);return json(res,{ok:true});}
    check(action==='schedule',404,'Action unavailable.');
    const q=data.query;check(q && ['inline','web'].includes(q.connector) && Array.isArray(q.columns) && (!q.m || typeof q.m==='string') && JSON.stringify(q).length<=65536,400,'Invalid cloud query.');
    if(q.purpose==='report')check(q.connector==='web' && !q.m && ['csv','json'].includes(q.format),400,'Invalid report feed.');
    await meter('sheet-refresh-'+user,60);
    const old=await read(path);
    const entries=await list({prefix:root+prefix+user+'/',limit:21});
    check(old || entries.blobs.length<20,429,'Up to 20 cloud queries per account.');
    let rows;
    try{rows=await execute(q);}catch(error){throw Object.assign(error,{status:422});}
    const completedAt=Date.now();
    await write(path,{query:q,rows,completedAt,attemptedAt:completedAt,version:randomUUID() },old?{ifMatch:old.etag}:{});
    return json(res,{completedAt,rows});
  }catch(error){res.statusCode=error.status || 503;return json(res,{error:error.status?error.message:'Cloud refresh is temporarily unavailable.'});}
}
