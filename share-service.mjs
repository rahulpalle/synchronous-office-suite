import { createHash, randomUUID } from 'node:crypto';
import { mkdir, readFile, writeFile, rename, rm } from 'node:fs/promises';
import { join } from 'node:path';

const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
const types = new Set(['Note','Form','Chat','Chart','Doc','Sheet','Slide','Drawing','Folder','Project','Space']);
const fileFormats = {Doc:['doc','docx','odt','rtf'],Sheet:['xls','xlsx','ods'],Slide:['ppt','pptx','odp'],Drawing:['odg']};
const digest = value => createHash('sha256').update(value).digest('hex');
function fail(status, message) { throw Object.assign(new Error(message), {status}); }
function demand(value, message) { if (!value) fail(400, message); }
const string = (value,max) => typeof value === 'string' && value.length <= max;
const kinds = ['text','paragraph','number','date','email','radio','checkbox','select'];
const choice = type => ['radio','checkbox','select'].includes(type);
const uuidList = list => new Set(list.map(item => item.id)).size === list.length;
function validateNote(note) {
  demand(note && string(note.body,60000) && Array.isArray(note.items) && note.items.length <= 250 &&
    note.items.every(i => i && string(i.id,128) && i.id && string(i.text,1000) && typeof i.done === 'boolean') && uuidList(note.items),'Invalid note or checklist.');
  return {body:note.body,items:note.items.map(({id,text,done}) => ({id,text,done}))};
}
function snapshot(data) {
  demand(data && types.has(data.type) && string(data.name,512) && data.name.trim(),'A saved file with a title is required.');
  const clean = {type:data.type,name:data.name};
  if (data.type === 'Note') clean.note = validateNote(data.note);
  if (data.type === 'Form') {
    demand(string(data.description,12000) && Array.isArray(data.fields) && data.fields.length && data.fields.length <= 100,'Add between 1 and 100 questions.');
    clean.description = data.description;
    clean.fields = data.fields.map(q => {
      demand(q && string(q.id,128) && q.id && string(q.label,2000) && q.label.trim() && kinds.includes(q.type),'Invalid question.');
      const options = choice(q.type) ? q.options : [];
      demand(Array.isArray(options) && options.length <= 150 && (!choice(q.type) || options.length) &&
        options.every(v => string(v,500) && v.trim()) && new Set(options).size === options.length,'Each choice question needs distinct options.');
      return {id:q.id,label:q.label,type:q.type,required:Boolean(q.required),options};
    });
    demand(uuidList(clean.fields),'Question IDs must be unique.');
  }
  if (fileFormats[data.type]) {
    demand(fileFormats[data.type].includes(data.ext) && typeof data.bytes === 'string' && data.bytes.length > 0 && data.bytes.length <= 22369624 &&
      /^[A-Za-z0-9+/]+={0,2}$/.test(data.bytes),'Choose a supported office file up to 16 MiB.');
    clean.ext = data.ext;
  }
  if (data.preview) {
    demand(string(data.preview,100000),'The preview is too long.');
    clean.preview = data.preview;
  }
  if (data.image) {
    demand(typeof data.image === 'string' && data.image.length <= 1400000 && data.image.startsWith('iVBORw0KGgo') && /^[A-Za-z0-9+/]+={0,2}$/.test(data.image),'Invalid drawing preview.');
    clean.image = data.image;
  }
  return clean;
}
function responseAnswers(fields, values) {
  demand(Array.isArray(values) && values.length === fields.length,'Answer the current form questions.');
  return fields.map((f,i) => {
    const v = values[i];
    if (f.type === 'checkbox') demand(Array.isArray(v) && v.length <= f.options.length && v.every(a => f.options.includes(a)) && new Set(v).size === v.length,'Invalid checkbox selection.');
    else {
      demand(string(v,8000),'Answer is too long.');
      if (v && choice(f.type)) demand(f.options.includes(v),'Invalid choice.');
      if (v && f.type === 'email') demand(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v),'Enter a valid email.');
      if (v && f.type === 'number') demand(Number.isFinite(Number(v)) && v.trim(),'Enter a number.');
      if (v && f.type === 'date') {
        const time = Date.parse(v+'T00:00:00Z');
        demand(/^\d{4}-\d{2}-\d{2}$/.test(v) && Number.isFinite(time) && new Date(time).toISOString().startsWith(v+'T'),'Enter a valid date.');
      }
    }
    demand(!f.required || (Array.isArray(v) ? v.length : v.trim()),'A required answer is missing.');
    return {id:f.id,question:f.label,answer:v};
  });
}
async function json(req,max) {
  if (req.headers['content-type']?.split(';')[0] !== 'application/json') fail(415,'Expected JSON.');
  const chunks = []; let length = 0;
  for await (const chunk of req) {
    length += chunk.length;
    if (length > max) fail(413,'This item exceeds the sharing size limit.');
    chunks.push(chunk);
  }
  try { return JSON.parse(Buffer.concat(chunks).toString()); } catch { fail(400,'Invalid request.'); }
}
async function atomic(path,value) {
  const temp = path+'.'+randomUUID();
  try {
    await writeFile(temp,JSON.stringify(value),{mode:0o600});
    await rename(temp,path);
  } finally { await rm(temp,{force:true}); }
}

export function createShareService({directory = process.env.SYNCHRONOUS_SHARE_DIR || '.synchronous-data/shares', origin = process.env.SYNCHRONOUS_SHARE_ORIGIN} = {}) {
  const pending = new Map();
  const viewers = new Map();
  function notifyViewers(id) {
    for(const finish of viewers.get(id) || []) finish(true);
  }
  function waitForActivity(id,res,version,send) {
    const set=viewers.get(id) || new Set();
    viewers.set(id,set);
    function cleanup(){
      clearTimeout(timer);set.delete(finish);
      if(!set.size)viewers.delete(id);
      res.off('close',cleanup);
    }
    function finish(changed){
      cleanup();
      if(!res.destroyed)send(200,{version,changed,unchanged:true});
    }
    const timer=setTimeout(()=>finish(false),15000);
    set.add(finish);res.once('close',cleanup);
  }
  async function serialized(id, fn) {
    const before = pending.get(id) || Promise.resolve();
    const action = before.catch(() => {}).then(fn);
    pending.set(id,action);
    try {return await action;} finally {if (pending.get(id) === action) pending.delete(id);}
  }
  return async function handle(req,res,path,publicOnly = false) {
    const send = (code, data) => {
      res.writeHead(code,{'Content-Type':'application/json','Cache-Control':'no-store','X-Content-Type-Options':'nosniff'});
      res.end(JSON.stringify(data));
    };
    try {
      if (path === '/shared/' || path === '/shared/view.js' || path === '/shared/view.css' || path === '/shared/questions.js' || path === '/shared/activity.js' || path === '/shared/font.ttf') {
        if (req.method !== 'GET') fail(405,'Use GET.');
        const asset = {'/shared/':['share.html','text/html'], '/shared/view.js':['share-view.js','text/javascript'], '/shared/view.css':['share.css','text/css'], '/shared/questions.js':['form-questions.js','text/javascript'], '/shared/activity.js':['share-activity.js','text/javascript'], '/shared/font.ttf':['vendor/fonts/instrument-sans.ttf','font/ttf']}[path];
        const body = await readFile(new URL(asset[0],import.meta.url));
        res.writeHead(200,{'Content-Type':asset[1],'Referrer-Policy':'no-referrer','X-Content-Type-Options':'nosniff','Cache-Control':'no-store','Content-Security-Policy':"default-src 'self'; img-src 'self' data:; object-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'"});
        return res.end(body);
      }
      const owner = !publicOnly && path.startsWith('/api/shares/');
      const auth = (req.headers.authorization || '').replace(/^Bearer /,'');
      let id = owner ? path.slice('/api/shares/'.length) : auth;
      if (!uuid.test(id) || (owner && !uuid.test(auth))) fail(404,'This share is unavailable.');
      let viewOnly=false;
      if (!owner) {
        try {
          const target=await readFile(join(directory,'.reader-'+id),'utf8');
          if (!uuid.test(target)) fail(404,'This share is unavailable.');
          id=target;viewOnly=true;
        } catch(e) {if(e.code!=='ENOENT') throw e;}
      }
      const dir = join(directory,id);
      if (owner && req.method === 'PUT') {
        const data = await json(req,25*1024*1024);
        const item = snapshot(data);
        await serialized(id,async () => {
          await mkdir(directory,{recursive:true,mode:0o700});
          const staging = join(directory,'.new-'+randomUUID());
          await mkdir(staging,{mode:0o700});
          try {
            const state = {account:req.workspaceAccount,owner:digest(auth),reader:item.type==='Form'?null:randomUUID(),revision:1,note:item.note || null,messages:[],responses:[]};
            await atomic(join(staging,'state.json'),state);
            await atomic(join(staging,'item.json'),item);
            if (item.ext) {
              const bytes = Buffer.from(data.bytes,'base64');
              demand(bytes.length && bytes.length <= 16*1024*1024,'File exceeds 16 MiB.');
              await writeFile(join(staging,'file'),bytes,{mode:0o600});
            }
            if (state.reader) await writeFile(join(directory,'.reader-'+state.reader),id,{mode:0o600,flag:'wx'});
            try {await rename(staging,dir);}
            catch(e){if(state.reader)await rm(join(directory,'.reader-'+state.reader),{force:true});throw e;}
          } catch (e) {
            if (e.code === 'ENOTEMPTY' || e.code === 'EEXIST') {
              const existing = JSON.parse(await readFile(join(dir,'state.json')));
              if (existing.owner !== digest(auth) || existing.account!==req.workspaceAccount) fail(409,'This link already exists.');
            } else throw e;
          } finally { await rm(staging,{recursive:true,force:true}); }
        });
        return send(201,{url:(origin || 'http://'+req.headers.host)+'/shared/#'+id});
      }
      const body = req.method === 'POST' ? await json(req,256*1024) : null;
      await serialized(id,async () => {
        const state = JSON.parse(await readFile(join(dir,'state.json')));
        if (viewOnly && state.reader!==auth) fail(404,'This share is unavailable.');
        if (viewOnly && req.method!=='GET') fail(403,'This link grants view-only access.');
        if (owner && (digest(auth) !== state.owner || state.account!==req.workspaceAccount)) fail(404,'This share is unavailable.');
        if (owner && req.method === 'DELETE') {
          if(state.reader) await rm(join(directory,'.reader-'+state.reader),{force:true});
          await rm(dir,{recursive:true});
          notifyViewers(id);
          return send(200,{revoked:true});
        }
        if (owner && req.method === 'POST') {
          demand(typeof body?.accepting === 'boolean','Choose whether this link accepts changes.');
          state.accepting=body.accepting;
          await atomic(join(dir,'state.json'),state);
          notifyViewers(id);
          return send(200,{accepting:state.accepting});
        }
        if (path === '/shared/activity' && req.method === 'GET') {
          const version=state.messages.length+'-'+Number(state.accepting!==false);
          if(req.headers['x-activity-version']===version) return waitForActivity(id,res,version,send);
          return send(200,{version,messages:state.messages,accepting:!viewOnly && state.accepting!==false,readOnly:viewOnly});
        }
        const item = JSON.parse(await readFile(join(dir,'item.json')));
        if (req.method === 'GET' && (owner || path === '/shared/item')) {
          const result = {item,note:state.note,revision:state.revision,messages:state.messages,accepting:!viewOnly && state.accepting!==false,readOnly:viewOnly};
          if (!owner && item.type==='Note') delete result.item.note;
          if (owner) {
            const base=(origin || 'http://'+req.headers.host)+'/shared/#';
            Object.assign(result,{responses:state.responses,url:base+id,viewUrl:state.reader?base+state.reader:null});
          }
          return send(200,result);
        }
        if (path === '/shared/file' && req.method === 'GET' && item.ext) {
          const bytes = await readFile(join(dir,'file'));
          res.writeHead(200,{'Content-Type':'application/octet-stream','Content-Disposition':'attachment','Cache-Control':'no-store','X-Content-Type-Options':'nosniff'});
          return res.end(bytes);
        }
        if (!body || req.method !== 'POST') fail(404,'Action not available.');
        if (state.accepting===false) fail(403,'The owner has closed submissions on this link.');
        if (path === '/shared/note' && item.type === 'Note') {
          if (body.revision !== state.revision) fail(409,'Another editor saved first. Your draft is still here. Refresh the shared version before saving again.');
          state.note = validateNote(body.note); state.revision++;
        } else if ((path === '/shared/answers' && item.type === 'Form') || (path === '/shared/messages' && item.type !== 'Form')) {
          demand(uuid.test(body.id),'Invalid submission.');
          const responses = item.type === 'Form';
          const list = responses ? state.responses : state.messages;
          if (list.some(entry => entry.id === body.id)) return send(200,{received:true});
          if (list.length >= 500) fail(409,'This link has reached its submission limit.');
          const entry = {id:body.id,at:Date.now()};
          if (responses) entry.answers = responseAnswers(item.fields,body.values);
          else {
            demand(string(body.name,100) && body.name.trim() && string(body.text,4000) && body.text.trim(),'Enter your name and a message.');
            Object.assign(entry,{name:body.name.trim(),text:body.text.trim()});
            if (body.point) {
              const {x,y} = body.point;
              demand(item.image && [x,y].every(value => Number.isFinite(value) && value>=0 && value<=1),'Invalid review location.');
              entry.point={x,y};
            }
          }
          list.push(entry);
          if (Buffer.byteLength(JSON.stringify(state)) > 6*1024*1024) fail(413,'This link has reached its storage limit.');
        } else fail(404,'Action not available.');
        await atomic(join(dir,'state.json'),state);
        if(path==='/shared/messages')notifyViewers(id);
        send(200,{received:true,revision:state.revision});
      });
    } catch (e) {
      const status = e.status || (e.code === 'ENOENT' ? 404 : 500);
      send(status,{error:e.status ? e.message : status === 404 ? 'This share is unavailable.' : 'The sharing service could not save or load this item.'});
    }
  };
}
