import questions from './form-questions.js';
import chartVisualOptions from './chart-visual-options.js';
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, readFile, writeFile, rename, rm } from 'node:fs/promises';
import { join } from 'node:path';

const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
const types = new Set(['Note','Form','Chat','Chart','Doc','Sheet','Slide','Drawing','Folder','Project','Space','Calendar']);
const fileFormats = {Doc:['doc','docx','odt','rtf'],Sheet:['xls','xlsx','ods'],Slide:['ppt','pptx','odp'],Drawing:['odg']};
const digest = value => createHash('sha256').update(value).digest('hex');
function fail(status, message) { throw Object.assign(new Error(message), {status}); }
function demand(value, message) { if (!value) fail(400, message); }
const string = (value,max) => typeof value === 'string' && value.length <= max;
const kinds = ['text','paragraph','number','date','time','email','radio','checkbox','select','scale','radio-grid','checkbox-grid'];
const choice = type => ['radio','checkbox','select'].includes(type);
const uuidList = list => new Set(list.map(item => item.id)).size === list.length;
const acceptingChanges = state => state.accepting!==false && (state.closesAt==null || state.closesAt>Date.now());
function validateNote(note) {
  demand(note && string(note.body,60000) && Array.isArray(note.items) && note.items.length <= 250 &&
    note.items.every(i => i && string(i.id,128) && i.id && string(i.text,1000) && typeof i.done === 'boolean') && uuidList(note.items),'Invalid note or checklist.');
  return {body:note.body,items:note.items.map(({id,text,done}) => ({id,text,done}))};
}
function advanceSharedNote(state,note) {
  const history=state.noteHistory || [];
  state.noteHistory=[...history.slice(-9),{revision:state.revision,at:state.noteUpdatedAt ?? null,note:state.note}];
  state.note=note;
  state.noteUpdatedAt=Date.now();
  state.revision++;
}
function snapshot(data) {
  demand(data && types.has(data.type) && string(data.name,512) && data.name.trim(),'A saved file with a title is required.');
  const clean = {type:data.type,name:data.name};
  if(data.type==='Calendar'){
    const {start,end,events}=data.calendar || {};
    const date=value=>typeof value==='string' && /^\d{4}-\d{2}-\d{2}$/.test(value) &&
      Number.isFinite(Date.parse(value)) && new Date(value).toISOString().slice(0,10)===value;
    const time=value=>typeof value==='string' && value.length===24 && Number.isFinite(Date.parse(value)) &&
      new Date(value).toISOString()===value;
    demand(date(start) && date(end) && Date.parse(end)-Date.parse(start)>=0 &&
      Date.parse(end)-Date.parse(start)<366*86400000 && Array.isArray(events) && events.length<=5000,
      'Choose a calendar range of up to 366 days and 5,000 events.');
    clean.calendar={start,end,events:events.map(event=>{
      demand(event && string(event.title,512) && event.title.trim() && typeof event.allDay==='boolean',
        'Invalid shared calendar event.');
      const valid=event.allDay?date:time;
      demand(valid(event.start) && (event.end===null || valid(event.end) && event.end>event.start),
        'Invalid shared calendar event time.');
      return {title:event.title,start:event.start,end:event.end,allDay:event.allDay};
    })};
  }
  if(data.type==='Chart' && data.dashboard) {
    demand(Array.isArray(data.dashboard) && data.dashboard.length<=100 && Buffer.byteLength(JSON.stringify(data.dashboard))<=3*1024*1024,'Filter the dashboard to under 3 MB before publishing.');
    clean.dashboard=data.dashboard.map(page=>{
      demand(string(page.name,1000) && Array.isArray(page.visuals) && page.visuals.length<=100,'Invalid report page.');
      return {name:page.name,visuals:page.visuals.map(v=>{
        demand(['column','bar','stack','stackBar','percentStack','percentBar','percentArea','candlestick','line','step','area','stackArea','combo','waterfall','pareto','pie','solidPie','rose',
          'funnel','treemap','sunburst','sankey','scatter','bubble','dot','heatmap','histogram','boxplot','radar','gauge','table','kpi'].includes(v.kind) &&
          [v.title,v.x,v.y,v.series].every(s=>string(s,2000)) && ['Studio','Mono','Ocean','Ember'].includes(v.palette) &&
          ['Number','Integer','Percent','USD','EUR'].includes(v.format) && Array.isArray(v.points) && v.points.length<=10000 &&
          (v.target==null || v.kind==='gauge' && Number.isFinite(v.target) && v.target>0),'Invalid report visual.');
        const readPoint=pt=>{
          demand(pt && string(pt.x,16000) && string(pt.series,16000) && (pt.value===null || Number.isFinite(pt.value)),'Invalid chart point.');
          const point={x:pt.x,series:pt.series,value:pt.value};
          if(v.kind==='candlestick'){
            const c=pt.ohlc;
            demand(c===null && pt.value===null || Array.isArray(c) && c.length===4 && c.every(Number.isFinite) &&
              c[1]===pt.value && c[2]<=Math.min(c[0],c[1]) && c[3]>=Math.max(c[0],c[1]),'Invalid candlestick prices.');
            point.ohlc=c;
          }
          if(v.kind==='boxplot'){
            demand(Array.isArray(pt.box) && pt.box.length===5 && pt.box.every((n,i)=>Number.isFinite(n) && (!i || n>=pt.box[i-1])),'Invalid box plot values.');
            point.box=pt.box;
          }
          if(['combo','bubble'].includes(v.kind)){
            demand(pt.secondary===null || Number.isFinite(pt.secondary),'Invalid secondary chart value.');
            point.secondary=pt.secondary;
          }
          if(pt.interval!==undefined){
            demand(Number.isFinite(pt.value) && Array.isArray(pt.interval) && pt.interval.length===2 &&
              pt.interval.every(Number.isFinite) && pt.interval[0]<=pt.value && pt.interval[1]>=pt.value,'Invalid error bar bounds.');
            point.interval=pt.interval;
          }
          return point;
        };
        const visual={title:v.title,kind:v.kind,x:v.x,y:v.y,series:v.series,palette:v.palette,format:v.format,points:v.points.map(readPoint)};
        if(v.kind==='candlestick' && v.ohlc){
          visual.ohlc={};
          for(const role of ['open','high','low','close']){
            demand(string(v.ohlc[role],2000),'Invalid price field.');
            visual.ohlc[role]=v.ohlc[role];
          }
        }
        if(v.appearance!==undefined){
          demand(chartVisualOptions.validChartAppearance(v.appearance),'Invalid chart formatting.');
          visual.appearance=v.appearance;
        }
        if(v.analytics!==undefined){
          demand(chartVisualOptions.validChartAnalytics(v.analytics),'Invalid chart analytics.');
          visual.analytics=v.analytics;
        }
        if(v.panels!==undefined){
          const panels=v.panels;
          demand(panels && chartVisualOptions.reportFacetKinds.includes(v.kind),'Invalid small multiples.');
          if(panels.issue!==undefined){
            demand(string(panels.issue,240),'Invalid small multiples message.');
            visual.panels={issue:panels.issue};
          }else{
            demand([1,2,3,4].includes(panels.columns) && typeof panels.sharedScale==='boolean' &&
              Array.isArray(panels.groups) && panels.groups.length>0 && panels.groups.length<=chartVisualOptions.reportFacetLimit,
              'Invalid small multiples settings.');
            let count=0;
            visual.panels={columns:panels.columns,sharedScale:panels.sharedScale,groups:panels.groups.map(group=>{
              demand(group && string(group.label,16000) && Array.isArray(group.points) &&
                (count+=group.points.length)<=10000,'Invalid small multiples panel.');
              return {label:group.label,points:group.points.map(readPoint)};
            })};
          }
        }
        if(['combo','bubble'].includes(v.kind)){
          demand(string(v.secondary,2000),'Invalid secondary chart field.');
          visual.secondary=v.secondary;
        }
        if(v.target!=null)visual.target=v.target;
        if(v.kind==='kpi' && v.breakdown){
          demand(Array.isArray(v.breakdown) && v.breakdown.length<=10000,'Invalid KPI breakdown.');
          visual.breakdown=v.breakdown.map(readPoint);
        }
        return visual;
      })};
    });
  }
  if (data.type === 'Note') clean.note = validateNote(data.note);
  if (data.type === 'Form') {
    demand(string(data.description,12000) && Array.isArray(data.fields) && data.fields.length && data.fields.length <= 100,'Add between 1 and 100 questions.');
    clean.description = data.description;
    if(data.brand!==undefined){demand(questions.validFormBrand(data.brand),'Choose a valid form brand kit.');clean.brand=data.brand;}
    clean.fields = data.fields.map(q => {
      demand(q && string(q.id,128) && q.id && string(q.label,2000) && q.label.trim() && kinds.includes(q.type),'Invalid question.');
      const usesOptions=choice(q.type) || questions.isFormGrid(q.type) || q.type==='scale';
      const options = usesOptions ? q.options : [];
      demand(Array.isArray(options) && options.length <= 150 && (!usesOptions || options.length) &&
        options.every(v => string(v,500) && v.trim()) && new Set(options).size === options.length,'Each choice question needs distinct options.');
      if(q.type==='scale')demand(['0','1'].includes(options[0]) && Number(options.at(-1))>=2 && Number(options.at(-1))<=10 && options.every((v,i)=>v===String(i+Number(options[0]))),'Choose a scale between 0 and 10.');
      if(questions.isFormGrid(q.type))demand(Array.isArray(q.rows) && q.rows.length>=1 && q.rows.length<=50 && q.rows.every(row=>row && string(row.id,128) && row.id && string(row.label,500) && row.label.trim()) && uuidList(q.rows),'Name each grid row.');
      if(q.grade)demand(choice(q.type) && Number.isInteger(q.grade.points) && q.grade.points>=1 && q.grade.points<=1000 &&
        Array.isArray(q.grade.correct) && q.grade.correct.length>0 && q.grade.correct.every(v=>options.includes(v)) &&
        new Set(q.grade.correct).size===q.grade.correct.length && (q.type==='checkbox' || q.grade.correct.length===1),'Choose a valid answer key.');
      demand(!q.section || string(q.section,500),'Section names must be under 500 characters.');
      return {id:q.id,label:q.label,type:q.type,required:Boolean(q.required),options,
        ...(questions.isFormGrid(q.type)?{rows:q.rows.map(({id,label})=>({id,label}))}:{}),
        ...(q.grade?{grade:{correct:q.grade.correct,points:q.grade.points}}:{}),...(q.section?{section:q.section}:{}),...(q.showIf?{showIf:{id:q.showIf.id,value:q.showIf.value}}:{})};
    });
    for (const [index,q] of clean.fields.entries()) {
      if(q.showIf)demand(clean.fields.slice(0,index).some(prev=>prev.id===q.showIf.id && ['select','radio'].includes(prev.type) && prev.options.includes(q.showIf.value)),'Choose an earlier question and a valid answer for this branch.');
    }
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
  const visible=questions.formVisibility(fields,values);
  return fields.flatMap((f,i) => {
    if(!visible[i])return [];
    const v = values[i];
    if(questions.isFormGrid(f.type)){
      demand(questions.validGridAnswer(f,v),'Select valid answers in each grid row.');
      return questions.formAnswerEntries(f,v);
    }
    if (f.type === 'checkbox') demand(Array.isArray(v) && v.length <= f.options.length && v.every(a => f.options.includes(a)) && new Set(v).size === v.length,'Invalid checkbox selection.');
    else {
      demand(string(v,8000),'Answer is too long.');
      if (v && (choice(f.type) || f.type==='scale')) demand(f.options.includes(v),'Invalid choice.');
      if (v && f.type==='time')demand(/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(v),'Enter a valid time.');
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
      const assets={'/shared/':['share.html','text/html'],'/shared/view.js':['share-view.js','text/javascript'],
        '/shared/view.css':['share.css','text/css'],'/shared/questions.js':['form-questions.js','text/javascript'],
        '/shared/activity.js':['share-activity.js','text/javascript'],'/shared/inter.woff2':['vendor/fonts/inter.woff2','font/woff2'],'/shared/font.ttf':['vendor/fonts/instrument-sans.ttf','font/ttf'],
        '/shared/chart-visual-options.js':['chart-visual-options.js','text/javascript'],
        '/shared/query-data.js':['query-data.js','text/javascript'],'/shared/chart-data.js':['chart-data.js','text/javascript'],'/shared/plot.js':['vendor/charts/echarts-6.0.0.min.js','text/javascript']};
      if (Object.hasOwn(assets,path)) {
        if(req.method!=='GET')fail(405,'Use GET.');
        const asset=assets[path];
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
            const state = {account:req.workspaceAccount,owner:digest(auth),reader:item.type==='Form'?null:randomUUID(),
              readOnly:item.type==='Calendar',revision:1,note:item.note || null,messages:[],responses:[]};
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
      const body = req.method === 'POST' ? await json(req,owner?3*1024*1024+64:256*1024) : null;
      await serialized(id,async () => {
        const state = JSON.parse(await readFile(join(dir,'state.json')));
        if (viewOnly && state.reader!==auth) fail(404,'This share is unavailable.');
        if (!owner && (viewOnly || state.readOnly) && req.method!=='GET') fail(403,'This link grants view-only access.');
        if (owner && (digest(auth) !== state.owner || state.account!==req.workspaceAccount)) fail(404,'This share is unavailable.');
        if (owner && req.method === 'DELETE') {
          if(state.reader) await rm(join(directory,'.reader-'+state.reader),{force:true});
          await rm(dir,{recursive:true});
          notifyViewers(id);
          return send(200,{revoked:true});
        }
        if (owner && req.method === 'POST') {
          if(body && Object.hasOwn(body,'calendar')){
            const savedItem=JSON.parse(await readFile(join(dir,'item.json')));
            demand(savedItem.type==='Calendar','Choose an updated calendar.');
            const updated=snapshot({...savedItem,calendar:body.calendar});
            await atomic(join(dir,'item.json'),updated);
            return send(200,{published:true});
          }else if(body && Object.hasOwn(body,'form')){
            const savedItem=JSON.parse(await readFile(join(dir,'item.json')));
            demand(savedItem.type==='Form' && body.form && typeof body.form==='object','Choose an updated form.');
            const brand=Object.hasOwn(body.form,'brand')?body.form.brand:savedItem.brand;
            const updated=snapshot({...savedItem,fields:body.form.fields,description:body.form.description,brand:brand ?? undefined});
            updated.schemaRevision=(savedItem.schemaRevision || 1)+1;
            await atomic(join(dir,'item.json'),updated);
            return send(200,{published:true,schemaRevision:updated.schemaRevision});
          }else if(body && Object.hasOwn(body,'dashboard')){
            const savedItem=JSON.parse(await readFile(join(dir,'item.json')));
            demand(savedItem.type==='Chart' && Array.isArray(body.dashboard),'Choose an updated chart report.');
            const updated=snapshot({...savedItem,dashboard:body.dashboard});
            await atomic(join(dir,'item.json'),updated);
            return send(200,{published:true});
          }else if(body && Object.hasOwn(body,'restoreNoteRevision')){
            demand(state.note && Number.isSafeInteger(body.restoreNoteRevision),'Choose a saved note revision.');
            if(body.baseRevision!==state.revision)fail(409,'The shared note changed. Refresh before restoring a revision.');
            const target=state.noteHistory?.find(entry=>entry.revision===body.restoreNoteRevision);
            if(!target)fail(404,'That note revision is unavailable.');
            advanceSharedNote(state,target.note);
          }else if(body && Object.hasOwn(body,'closesAt')){
            const savedItem=JSON.parse(await readFile(join(dir,'item.json')));
            demand(savedItem.type==='Form' && (body.closesAt===null ||
              Number.isSafeInteger(body.closesAt) && body.closesAt>Date.now() && body.closesAt<=8640000000000000),
            'Choose a future closing date for this form.');
            state.closesAt=body.closesAt;
          }else{
            demand(typeof body?.accepting === 'boolean','Choose whether this link accepts changes.');
            state.accepting=body.accepting;
          }
          await atomic(join(dir,'state.json'),state);
          notifyViewers(id);
          return send(200,{accepting:acceptingChanges(state)});
        }
        if (path === '/shared/activity' && req.method === 'GET') {
          const version=state.messages.length+'-'+Number(acceptingChanges(state))+'-'+state.revision;
          if(req.headers['x-activity-version']===version) return waitForActivity(id,res,version,send);
          return send(200,{version,messages:state.messages,revision:state.revision,accepting:!viewOnly && !state.readOnly && acceptingChanges(state),readOnly:viewOnly || Boolean(state.readOnly)});
        }
        const item = JSON.parse(await readFile(join(dir,'item.json')));
        if (req.method === 'GET' && (owner || path === '/shared/item')) {
          const result = {item,note:state.note,revision:state.revision,messages:state.messages,accepting:!viewOnly && !state.readOnly && acceptingChanges(state),readOnly:viewOnly || Boolean(state.readOnly)};
          if(item.type==='Form'){
            result.closesAt=state.closesAt ?? null;
            result.schemaRevision=item.schemaRevision || 1;
          }
          if (!owner && item.type==='Form')result.item={...item,fields:item.fields.map(({grade,...field})=>field)};
          if (!owner && item.type==='Note') delete result.item.note;
          if (owner) {
            const base=(origin || 'http://'+req.headers.host)+'/shared/#';
            Object.assign(result,{responses:state.responses,paused:state.accepting===false,url:base+id,viewUrl:state.reader?base+state.reader:null});
            if(item.type==='Note')result.noteHistory=(state.noteHistory || []).map(({revision,at})=>({revision,at}));
          }
          return send(200,result);
        }
        if (path === '/shared/file' && req.method === 'GET' && item.ext) {
          const bytes = await readFile(join(dir,'file'));
          res.writeHead(200,{'Content-Type':'application/octet-stream','Content-Disposition':'attachment','Cache-Control':'no-store','X-Content-Type-Options':'nosniff'});
          return res.end(bytes);
        }
        if (!body || req.method !== 'POST') fail(404,'Action not available.');
        if (path === '/shared/note' && item.type === 'Note') {
          if (!acceptingChanges(state)) fail(403,'The owner has closed submissions on this link.');
          if (body.revision !== state.revision) fail(409,'Another editor saved first. Your draft is still here. Refresh the shared version before saving again.');
          advanceSharedNote(state,validateNote(body.note));
        } else if ((path === '/shared/answers' && item.type === 'Form') || (path === '/shared/messages' && item.type !== 'Form')) {
          demand(uuid.test(body.id),'Invalid submission.');
          const responses = item.type === 'Form';
          const list = responses ? state.responses : state.messages;
          if (list.some(entry => entry.id === body.id)) return send(200,{received:true});
          if (!acceptingChanges(state)) fail(403,'The owner has closed submissions on this link.');
          if (list.length >= 500) fail(409,'This link has reached its submission limit.');
          const entry = {id:body.id,at:Date.now()};
          if (responses) {
            if((body.schemaRevision ?? 1)!==(item.schemaRevision || 1)){
              fail(409,'This form was updated. Reload it to answer the latest questions.');
            }
            entry.answers=responseAnswers(item.fields,body.values);
            const score=questions.formScore(item.fields,entry.answers);if(score)entry.score=score;
          }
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
        if(path==='/shared/messages' || path==='/shared/note')notifyViewers(id);
        send(200,{received:true,revision:state.revision});
      });
    } catch (e) {
      const status = e.status || (e.code === 'ENOENT' ? 404 : 500);
      send(status,{error:e.status ? e.message : status === 404 ? 'This share is unavailable.' : 'The sharing service could not save or load this item.'});
    }
  };
}
