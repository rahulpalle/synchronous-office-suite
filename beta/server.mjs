import {createServer} from 'node:http';
import {isIP} from 'node:net';
import {readFile} from 'node:fs/promises';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createWorkspaceHandler} from '../server.mjs';
import {createShareService} from '../share-service.mjs';
import mergeWorkspaceState from './merge.js';
import {providerGrants} from './provider-grants.mjs';
import {createOfficeService} from './office.mjs';
import {createSmsSettings} from './sms-settings.mjs';
import {createReportSources} from '../report-data-sources.mjs';
import {createReportRefresh} from './report-refresh.mjs';
import {meetingNetwork} from '../meeting-service.mjs';
import {sharedFileAction} from '../deploy/shared-files.mjs';
import {handleMessages} from './messages.mjs';
import {accountFileSizes,accountFileStorage,assistantUsageSince,authenticate,body,changeAccountPassword,checkAccountFileQuota,filesOf,hash,issueInvite,issueRecovery,openBetaDatabase,putBlob,readState,recordAssistantUsage,requireValue,send,token,transaction,writeState} from './database.mjs';

const publicFile=new Map([['/vendor/briq-tab.svg',['../vendor/briq-tab.svg','image/svg+xml']],['/vendor/fonts/inter.woff2',['../vendor/fonts/inter.woff2','font/woff2']],['/vendor/fonts/instrument-sans.ttf',['../vendor/fonts/instrument-sans.ttf','font/ttf']],['/beta/login',['login.html','text/html']],['/beta/login.js',['login.js','text/javascript']],['/beta/login.css',['login.css','text/css']],['/beta/client.js',['client.js','text/javascript']],['/beta/merge.js',['merge.js','text/javascript']],['/beta/sheet-equation.js',['sheet-equation.js','text/javascript']]]);
const guestMeetingAssets=new Set(['/call.html','/call.css','/call.js','/call-recorder.js','/workspace-dialog.js','/workspace-dialog.css','/zip-store.js']);
const guestMeetingAction=/^\/api\/meetings\/[a-f0-9-]{36}\/(role|join|events|admission|cancel-admission|leave|state|signal|chat|caption|notes|materials|lock|remove|recording|transcribing|waiting-room|admit|decline|mute|end|assets(?:\/[a-f0-9-]{36})?|recording-file(?:\/[a-f0-9-]{36})?)$/i;
function snapshot(db,user) {return Object.fromEntries(db.prepare('SELECT key,value FROM state WHERE account=?').all(user).map(row=>[row.key,row.value]));}
function stateTag(db,user) {return '"'+user+'-'+(db.prepare('SELECT revision FROM state_versions WHERE account=?').get(user)?.revision || 0)+'"';}
function originOf(value) {
  const u=new URL(value);
  requireValue(u.origin===value && (u.protocol==='https:' || u.protocol==='http:' && ['127.0.0.1','localhost'].includes(u.hostname)),400,'Configure an HTTPS origin or a loopback test origin.');return u;
}
export function createBetaHandler({directory,origin,editorOrigin,discoveryOrigin,wopiOrigin=origin,env=process.env,fetcher=fetch}) {
  const url=originOf(origin);originOf(editorOrigin);
  const upstreamOrigin=env.SYNCHRONOUS_UPSTREAM_ORIGIN && originOf(env.SYNCHRONOUS_UPSTREAM_ORIGIN);
  requireValue(origin!==editorOrigin,400,'Use separate origins for the workspace and its document editor.');
  const allowedHost=(header,address)=>header===address.host || !address.port && header===address.hostname+(address.protocol==='https:'?':443':':80');
  const storageOrigin=new URL(wopiOrigin);
  const db=openBetaDatabase(directory),office=createOfficeService(db,{editorOrigin,discoveryOrigin,wopiOrigin,fetcher});
  const billingCustomers = JSON.parse(env.SYNCHRONOUS_STRIPE_CUSTOMERS || '{}');
  requireValue(billingCustomers && typeof billingCustomers==='object' && !Array.isArray(billingCustomers),400,'Stripe customer mappings must be a JSON object.');
  const shares=createShareService({directory:resolve(directory,'shares'),origin});
  const grants=providerGrants(db,env.SYNCHRONOUS_PROVIDER_KEY);
  const reportSources=createReportSources(env.SYNCHRONOUS_REPORT_SOURCES);
  const scheduled=reportSources.hasSources?createReportRefresh(db,reportSources):null;
  const base=createWorkspaceHandler({workspaceOrigin:origin,calendarOptions:{env,grants,upstream:fetcher},assistantGrants:grants,
    meetingNetworkConfig:meetingNetwork(env),
    meetingArchiveDirectory:resolve(directory,'meeting-archives'),
    reportSources,scheduledReportSource:scheduled?.cached,
    apiKey:env.OPENAI_API_KEY || '',anthropicKey:env.ANTHROPIC_API_KEY || '',models:(env.SYNCHRONOUS_MODELS || '').split(',').map(s=>s.trim()).filter(Boolean),
    queryModel:fetcher,shareService:shares,
    assistantUsage:{read:(account,since)=>assistantUsageSince(db,account,since),record:(account,row)=>recordAssistantUsage(db,account,row)}});
  const name=url.protocol==='https:'?'__Host-synchronous':'synchronous_test';
  const cookie=(value,age)=>name+'='+value+'; Path=/; HttpOnly; SameSite=Lax; Max-Age='+age+(url.protocol==='https:'?'; Secure':'');
  const attempts=new Map();
  function countAttempt(key,limit,message='Too many sign-in attempts. Try again later.') {
    const now=Date.now();
    for(const [k,v] of attempts)if(v.until<=now)attempts.delete(k);
    requireValue(attempts.size<10000,429,'The sign-in service is busy. Try again later.');
    const entry=attempts.get(key) || {count:0,until:now+900000};
    requireValue(entry.count<limit,429,message);
    entry.count++;attempts.set(key,entry);
  }
  function clientIp(req){
    const forwarded=req.headers['x-synchronous-client-ip'];
    return env.SYNCHRONOUS_TRUST_PROXY==='1' && typeof forwarded==='string' && isIP(forwarded)?
      forwarded:req.socket.remoteAddress || 'unknown';
  }
  const sms=createSmsSettings(db,env,fetcher,countAttempt);
  const handler=async(req,res)=>{
    try {
      const uri=new URL(req.url,origin),path=uri.pathname,method=req.method;
      res.setHeader('Referrer-Policy','no-referrer');res.setHeader('X-Content-Type-Options','nosniff');res.setHeader('Cache-Control','no-store');
      if(path.startsWith('/wopi/')){
        requireValue(allowedHost(req.headers.host,url) || allowedHost(req.headers.host,storageOrigin),403,'Unknown host.');
        return await office.wopi(req,res,uri,origin);
      }
      requireValue(allowedHost(req.headers.host,url) || upstreamOrigin && allowedHost(req.headers.host,upstreamOrigin),403,'Unknown workspace host.');
      req.headers.host=url.host;
      if(path==='/healthz')return send(res,200,{ok:Boolean(db.prepare('SELECT 1').get())});
      if(path==='/readyz'){try {await office.discover(true);} catch {return send(res,503,{ready:false});} return send(res,200,{ready:true});}
      requireValue(!req.headers.origin || req.headers.origin===origin,403,'Unknown request origin.');
      if(!['GET','HEAD'].includes(method))requireValue(req.headers.origin===origin,403,'A same-origin browser request is required.');
      if(path.startsWith('/shared/'))return await shares(req,res,path,true);
      if(path==='/beta/login' && method==='POST') {
        const ip=clientIp(req);
        const now=Date.now();
        const form=Object.fromEntries(new URLSearchParams((await body(req,4096)).toString()));
        // Per-account and process limits also work behind a reverse proxy.
        countAttempt('all:'+ip,160);countAttempt('email:'+String(form.email || '').toLowerCase(),12);
        const id=await authenticate(db,form),key=token();
        db.prepare('DELETE FROM sessions WHERE expires<=?').run(now);
        db.prepare('INSERT INTO sessions VALUES(?,?,?)').run(hash(key),id,now+12*3600000);
        return send(res,200,{ok:true},{'Set-Cookie':cookie(key,43200)});
      }
      if(publicFile.has(path) && method==='GET'){
        const [file,mime]=publicFile.get(path);
        res.setHeader('Content-Type',mime);return res.end(await readFile(new URL(file,import.meta.url)));
      }
      const key=(req.headers.cookie || '').split(';').map(c=>c.trim()).find(c=>c.startsWith(name+'='))?.slice(name.length+1);
      const person=key && db.prepare('SELECT a.id,a.email FROM sessions s JOIN accounts a ON s.account=a.id WHERE s.key=? AND s.expires>?').get(hash(key),Date.now());
      if(!person) {
        if(method==='GET' && guestMeetingAssets.has(path))return await base(req,res);
        const guestAction=guestMeetingAction.exec(path)?.[1];
        if(guestAction){
          if(method==='POST' && guestAction==='join')countAttempt('meeting:'+clientIp(req),120,'Too many meeting join attempts. Try again later.');
          req.meetingGuest=true;
          return await base(req,res);
        }
        if(method==='GET' && ['/', '/index.html'].includes(path)){
          res.writeHead(302,{Location:'/beta/login?next='+encodeURIComponent(path+uri.search)});return res.end();
        }
        return send(res,401,{error:'Sign in to your beta account.'});
      }
      const browserApi=path.startsWith('/api/') || path.startsWith('/beta/');
      if(browserApi && req.headers['x-workspace-account']!==person.id) {
        const redirect=/^\/api\/(calendars|accounts|onenote)\/(?:[a-z]+\/)?(connect|callback)$/.test(path);
        const call=path.startsWith('/api/meetings/');
        requireValue(redirect && method==='GET' || call || path==='/beta/session.js' && method==='GET',409,'This tab belongs to a different account. Reload to continue.');
      }
      req.workspaceAccount=person.id;
      if(path==='/beta/shared-files'){
        const action=uri.searchParams.get('action'), id=uri.searchParams.get('id');
        requireValue(method==='GET'?action==='file-open':method==='POST' && ['file-save','file-access','file-create'].includes(action),405,'Unknown file action.');
        const store={
          validUser:email=>typeof email==='string' && email.length<=254 && /^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/.test(email),
          read(key){
            if(key.startsWith('users/'))return db.prepare('SELECT id FROM accounts WHERE email=?').get(key.slice(6));
            const row=db.prepare('SELECT value, revision FROM shared_file_versions WHERE key=?').get(key);
            return row && {value:JSON.parse(row.value),etag:row.revision};
          },
          write(key,record,options){
            if(!options)return db.prepare('INSERT INTO shared_file_versions VALUES(?,?,?)').run(key,record.revision,JSON.stringify(record));
            const result=db.prepare('UPDATE shared_file_versions SET revision=?,value=? WHERE key=? AND revision=?').run(record.revision,JSON.stringify(record),key,options.ifMatch);
            requireValue(result.changes===1,409,'The shared file changed. Reopen it.');
          }
        };
        const data=method==='POST'?JSON.parse(await body(req,3*1024*1024)):undefined;
        return send(res,200,await sharedFileAction(store,person.email,action,id,data));
      }
      if(path==='/beta/messages')return await handleMessages(db,req,res,uri,person.id,countAttempt);
      if(path==='/beta/sms' || path.startsWith('/beta/sms/'))return await sms.handle(req,res,path,person.id);
      if(path==='/beta/account/sessions' && method==='GET'){
        const {count}=db.prepare('SELECT COUNT(*) AS count FROM sessions WHERE account=? AND expires>? AND key<>?').get(person.id,Date.now(),hash(key));
        return send(res,200,{otherSessions:count});
      }
      if(path==='/beta/account/sessions' && method==='DELETE'){
        transaction(db,()=>{
          db.prepare('DELETE FROM sessions WHERE account=? AND key<>?').run(person.id,hash(key));
          db.prepare('DELETE FROM office_tokens WHERE account=?').run(person.id);
        });
        return send(res,200,{otherSessions:0});
      }
      if(path==='/beta/billing' && ['GET','POST'].includes(method)){
        const customer = Object.hasOwn(billingCustomers,person.email) ? billingCustomers[person.email] : '';
        const configured = Boolean(env.SYNCHRONOUS_STRIPE_SECRET && typeof customer==='string' && /^cus_[A-Za-z0-9]+$/.test(customer));
        if(method==='GET')return send(res,200,{configured});
        requireValue(configured,503,'Billing has not been enabled for this account.');
        countAttempt('billing:'+person.id,12);
        let response;
        try{
          response=await fetcher('https://api.stripe.com/v1/billing_portal/sessions',{
            method:'POST',headers:{Authorization:'Bearer '+env.SYNCHRONOUS_STRIPE_SECRET,'Content-Type':'application/x-www-form-urlencoded'},
            body:new URLSearchParams({customer,return_url:origin+'/#settings-billing'}),
            signal:AbortSignal.timeout(10000),redirect:'error'
          });
        }catch{throw Object.assign(Error('Could not reach the billing provider.'),{status:502});}
        requireValue(response.ok,502,'The billing provider could not create a portal session.');
        const {url:portal}=await response.json();
        requireValue(typeof portal==='string' && portal.startsWith('https://billing.stripe.com/'),502,'The billing provider returned an invalid portal link.');
        return send(res,200,{url:portal});
      }
      if(path==='/beta/account/password' && method==='POST') {
        countAttempt('password:'+person.id,12);
        const fields=JSON.parse(await body(req,4096));
        await changeAccountPassword(db,person.id,hash(key),fields?.current,fields?.next);
        await sms.notifyPasswordChange(person.id);
        return send(res,200,{ok:true});
      }
      if(path==='/beta/logout' && method==='POST') {
        db.prepare('DELETE FROM sessions WHERE key=?').run(hash(key));
        const secure=url.protocol==='https:'?'; Secure':'';
        return send(res,200,{ok:true},{'Set-Cookie':[cookie('',0),'sync_cal=; Path=/api; HttpOnly; SameSite=Lax; Max-Age=0'+secure,
          (secure?'__Secure-sync_ai':'sync_ai')+'=; Path=/api/assistant; HttpOnly; SameSite=Strict; Max-Age=0'+secure]});
      }
      if(path==='/beta/session.js' && method==='GET'){
        if(!readState(db,person.id,'synchronous.created'))writeState(db,person.id,'synchronous.created',String(Date.now()));
        res.setHeader('Cross-Origin-Resource-Policy','same-origin');res.setHeader('Content-Type','text/javascript');return res.end('window.betaAccount='+JSON.stringify({...person,values:snapshot(db,person.id),editorOrigin,writerPageTheme:env.SYNCHRONOUS_WRITER_PAGE_THEME==='1'})+';');
      }
      if(path==='/beta/storage' && method==='GET'){
        const storage=accountFileStorage(db,person.id);
        if(uri.searchParams.get('details')==='1')storage.revisions=accountFileSizes(db,person.id);
        return send(res,200,storage);
      }
      if(path==='/beta/state' && method==='GET'){
        const tag=stateTag(db,person.id);res.setHeader('ETag',tag);
        if(req.headers['if-none-match']===tag){res.writeHead(304);return res.end();}
        return send(res,200,snapshot(db,person.id));
      }
      if(path==='/beta/state' && method==='PATCH'){
        const changes=JSON.parse(await body(req,24*1024*1024));
        requireValue(Array.isArray(changes) && changes.length<=500 && changes.every(c=>c && /^synchronous\.[a-zA-Z0-9_.-]{1,160}$/.test(c.key) && [c.before,c.after].every(v=>v===null || typeof v==='string' && v.length<=12*1024*1024)),400,'Invalid workspace update.');
        transaction(db,()=>{
          for(const c of changes)writeState(db,person.id,c.key,mergeWorkspaceState(c.key,c.before,c.after,readState(db,person.id,c.key)));
          const {used}=db.prepare('SELECT COALESCE(SUM(length(value)),0) AS used FROM state WHERE account=?').get(person.id);
          requireValue(used<=16*1024*1024,413,'Workspace metadata has reached its limit.');
          checkAccountFileQuota(db,person.id);
        });
        return send(res,200,snapshot(db,person.id),{ETag:stateTag(db,person.id)});
      }
      const blob=/^\/beta\/blobs\/([a-z0-9-]{1,90})$/.exec(path);
      if(blob){
        if(method==='GET'){
          const b=db.prepare('SELECT data FROM blobs WHERE account=? AND key=?').get(person.id,blob[1]);requireValue(b,404,'File revision unavailable.');
          res.setHeader('Content-Type','application/octet-stream');return res.end(b.data);
        }
        if(method==='PUT'){const bytes=await body(req,32*1024*1024);transaction(db,()=>putBlob(db,person.id,blob[1],bytes));return send(res,200,{ok:true});}
        if(method==='DELETE'){
          if(!filesOf(db,person.id).some(f=>[f.officeBlob,f.officeOriginal?.key,...(f.officeVersions || []).map(v=>v.key),f.meetingArchiveKey].includes(blob[1])))db.prepare('DELETE FROM blobs WHERE account=? AND key=?').run(person.id,blob[1]);
          return send(res,200,{ok:true});
        }
      }
      if(/^\/beta\/convert\/(vsdx|vsd|vdx|svg)$/.test(path) && method==='POST'){
        const ext=path.split('/').at(-1),content=await body(req,16*1024*1024);const form=new FormData();
        form.set('data',new Blob([content]),'drawing.'+ext);
        const converted=await fetcher(new URL('/cool/convert-to/odg',discoveryOrigin || editorOrigin),{method:'POST',body:form,signal:AbortSignal.timeout(60000),redirect:'error'});
        requireValue(converted.ok,422,'The editor could not convert this diagram.');res.setHeader('Content-Type','application/vnd.oasis.opendocument.graphics');return res.end(Buffer.from(await converted.arrayBuffer()));
      }
      if((/^\/beta\/preview\/(docx?|xlsx?|pptx?|odt|ods|odp|odg|rtf)$/.test(path) || path==='/beta/recalculate/xlsx') && method==='POST'){
        const excel=path==='/beta/recalculate/xlsx';
        const ext=path.split('/').at(-1),content=await body(req,8*1024*1024),form=new FormData();
        const format=excel?'xlsx':uri.searchParams.get('format') || 'pdf';
        requireValue(excel || format==='pdf' || ({doc:'docx',rtf:'docx',ppt:'pptx',odg:'png'})[ext]===format,400,'Unsupported preview format.');
        form.set('data',new Blob([content]),'preview.'+ext);
        const converted=await fetcher(new URL('/cool/convert-to/'+format,discoveryOrigin || editorOrigin),{
          method:'POST',body:form,signal:AbortSignal.timeout(60000),redirect:'error'
        });
        requireValue(converted.ok,422,'The editor could not render this attachment.');
        requireValue(converted.body,422,'The editor returned an empty preview.');
        const bytes=await body(converted.body,48*1024*1024);
        const signature={pdf:Buffer.from('%PDF-'),png:Buffer.from([137,80,78,71,13,10,26,10])}[format] || Buffer.from('PK');
        requireValue(bytes.subarray(0,signature.length).equals(signature),422,'The editor returned an invalid document.');
        const mime={pdf:'application/pdf',png:'image/png',xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
        res.setHeader('Content-Type',mime[format]);return res.end(bytes);
      }
      if(path.startsWith('/beta/office/'))return await office.api(req,res,path,person);
      if(method==='GET' && (path==='/' || path==='/index.html')){
        const html=await readFile(new URL('../index.html',import.meta.url),'utf8');
        res.setHeader('Content-Type','text/html; charset=utf-8');res.setHeader('X-Frame-Options','DENY');
        res.setHeader('Content-Security-Policy', "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; frame-src blob: "+editorOrigin+"; form-action 'self' "+editorOrigin+"; connect-src 'self' https:; media-src 'self' blob:; object-src 'none'; frame-ancestors 'none'; base-uri 'none'");
        return res.end(html.replace('<script src="account-storage.js"', '<script src="/beta/session.js" defer></script><script src="/beta/merge.js" defer></script><script src="/vendor/math/load-renderer.js" defer></script><script src="/beta/sheet-equation.js" defer></script><script src="/beta/client.js" defer></script><script src="account-storage.js"'));
      }
      return await base(req,res);
    }catch(e){if(!res.headersSent)send(res,e.status || (e instanceof SyntaxError?400:500),{error:e.status?e.message:e instanceof SyntaxError?'Invalid request.':'The beta service could not complete this request.'});else res.end();}
  };
  return {handler,db,refreshReports:scheduled?.run};
}
if(process.argv[1] && pathToFileURL(process.argv[1]).href===import.meta.url){
  const directory=resolve(process.env.SYNCHRONOUS_DATA_DIR || '.synchronous-data/beta');
  if(['invite','recover'].includes(process.argv[2])){
    const origin=originOf(process.env.SYNCHRONOUS_ORIGIN);
    const db=openBetaDatabase(directory);
    try{const action=process.argv[2];const key=(action==='invite'?issueInvite:issueRecovery)(db,process.argv[3]);console.log(origin.origin+'/beta/login#'+action+'='+key);}finally{db.close();}
  } else {
    const {handler,refreshReports}=createBetaHandler({directory,origin:process.env.SYNCHRONOUS_ORIGIN,editorOrigin:process.env.SYNCHRONOUS_EDITOR_ORIGIN,discoveryOrigin:process.env.SYNCHRONOUS_DISCOVERY_ORIGIN,wopiOrigin:process.env.SYNCHRONOUS_WOPI_ORIGIN});
    if(refreshReports)setInterval(()=>refreshReports().catch(error=>console.error('Report refresh could not run:',error.message)),10000).unref();
    createServer(handler).listen(Number(process.env.PORT || 8090),process.env.SYNCHRONOUS_BIND || '127.0.0.1');
  }
}
