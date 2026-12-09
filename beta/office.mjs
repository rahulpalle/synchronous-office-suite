import {randomUUID} from 'node:crypto';
import {body,checkAccountFileQuota,filesOf,fileKey,hash,putBlob,requireValue,send,token,transaction,writeState} from './database.mjs';

const formats={Doc:['docx','odt','doc','rtf'],Sheet:['xlsx','ods','xls'],Slide:['pptx','odp','ppt'],Drawing:['odg']};
const maxFile=32*1024*1024;
function findFile(db,doc) { return doc && filesOf(db,doc.owner).find(f=>f.id===doc.local && !f.trash); }
function mayEdit(db,doc,user) { return doc && (doc.owner===user || db.prepare('SELECT 1 FROM editors WHERE doc=? AND account=?').get(doc.id,user)); }
function stored(db,owner,key){return db.prepare('SELECT data FROM blobs WHERE account=? AND key=?').get(owner,key)?.data;}
function newRevision(db,doc,current,data) {
  requireValue(data.length>0,400,'Empty office revision.');
  const key=randomUUID(),now=Math.max(Date.now(),(current.officeSavedAt || 0)+1);
  putBlob(db,doc.owner,key,data);
  const original=current.officeOriginal || {key:current.officeBlob,at:current.officeSavedAt || current.updated};
  const older=[{key:current.officeBlob,at:current.officeSavedAt || current.updated},...(current.officeVersions || [])];
  let unnamed=0;
  const versions=[...older.filter((v,i)=>v.key!==original.key && older.findIndex(w=>w.key===v.key)===i)
    .filter(v=>current.officeVersionNames?.[v.key] || unnamed++<5),original];
  const files=filesOf(db,doc.owner).map(f=>f.id===doc.local?{...f,officeBlob:key,officeVersions:versions,officeOriginal:original,officeSavedAt:now,updated:now,officeExcerpt:'',officeSheetPreview:undefined}:f);
  writeState(db,doc.owner,fileKey,JSON.stringify(files));
  const retained=new Set(files.flatMap(f=>[f.officeBlob,f.officeOriginal?.key,...(f.officeVersions || []).map(v=>v.key)]));
  for(const old of older)if(!retained.has(old.key))db.prepare('DELETE FROM blobs WHERE account=? AND key=?').run(doc.owner,old.key);
  checkAccountFileQuota(db,doc.owner);
  return now;
}
function attrs(tag) {
  return Object.fromEntries([...tag.matchAll(/\s([\w:-]+)\s*=\s*(["'])(.*?)\2/gs)].map(([,k,,v])=>[k,v.replaceAll('&amp;','&').replaceAll('&lt;','<').replaceAll('&gt;','>')]));
}
export function createOfficeService(db,{editorOrigin,discoveryOrigin=editorOrigin,wopiOrigin,fetcher=fetch}) {
  let actions,cachedUntil=0;
  async function discover(fresh=false) {
    if(!fresh && actions && Date.now()<cachedUntil)return actions;
    const response=await fetcher(new URL('/hosting/discovery',discoveryOrigin),{signal:AbortSignal.timeout(10000),redirect:'error'}).catch(()=>null);
    requireValue(response?.ok,503,'The collaborative editor is unavailable. Try again in a moment.');
    const xml=await response.text(),next=new Map();
    for(const tag of xml.match(/<action\b[^>]*(?:&gt;[^>]*)?>/g) || []) {
      const a=attrs(tag);if(a.name!=='edit' || !a.ext || !a.urlsrc)continue;
      const url=new URL(a.urlsrc.replace(/<[^>]*>/g,''));
      // Discovery determines the versioned path. Only the configured public editor receives the token.
      next.set(a.ext,new URL(url.pathname,editorOrigin).href);
    }
    requireValue(next.has('docx') && next.has('xlsx'),503,'The editor did not advertise document and spreadsheet editing.');
    actions=next;cachedUntil=Date.now()+300000;return actions;
  }
  async function api(req,res,path,user) {
    const method=req.method;
    if(path==='/beta/office/shared' && method==='GET') {
      const docs=db.prepare('SELECT d.* FROM documents d JOIN editors e ON d.id=e.doc WHERE e.account=?').all(user.id);
      return send(res,200,docs.flatMap(d=>{const f=findFile(db,d);return f?[{id:d.id,name:f.name,type:f.type,updated:f.updated,officeExtension:d.ext}]:[];}));
    }
    if(path==='/beta/office/open' && method==='POST') {
      const {local}=JSON.parse(await body(req,1024)); const f=filesOf(db,user.id).find(f=>f.id===local && !f.trash);
      requireValue(f && formats[f.type]?.includes(f.officeExtension) && f.officeBlob && stored(db,user.id,f.officeBlob),404,'The saved Office file could not be opened.');
      const id=randomUUID();
      db.prepare('INSERT OR IGNORE INTO documents(id,owner,local,ext,room) VALUES(?,?,?,?,?)').run(id,user.id,local,f.officeExtension,id);
      return send(res,200,{id:db.prepare('SELECT id FROM documents WHERE owner=? AND local=?').get(user.id,local).id});
    }
    const match=/^\/beta\/office\/([a-f0-9-]{36})\/(session|editors|file|info|insert-chart)$/.exec(path);
    requireValue(match,404,'Unknown document action.');
    const [,id,action]=match,doc=db.prepare('SELECT * FROM documents WHERE id=?').get(id);
    const f=mayEdit(db,doc,user.id) && findFile(db,doc);requireValue(f,404,'You do not have access to this document.');
    if(action==='insert-chart' && method==='POST') {
      requireValue(doc.owner===user.id && ['docx','pptx'].includes(doc.ext),403,'Only the owner can update this file from Charts.');
      const bytes=await body(req,maxFile);
      const saved=transaction(db,()=>{
        const current=findFile(db,doc);
        requireValue(current && current.officeBlob===req.headers['if-match'],409,'The file changed. Reopen the destination and try again.');
        requireValue(!db.prepare('SELECT 1 FROM office_tokens WHERE doc=? AND expires>?').get(doc.id,Date.now()),423,'This file has an editing session. Insert into a copy to keep collaborating.');
        newRevision(db,doc,current,bytes);return findFile(db,doc);
      });
      return send(res,200,saved);
    }
    if(action==='info' && method==='GET'){
      const receipt=new URL(req.url,wopiOrigin).searchParams.get('save');
      const committed=receipt?Boolean(db.prepare('SELECT 1 FROM office_saves WHERE room=? AND receipt=?').get(doc.room,receipt)):undefined;
      return send(res,200,{id,name:f.name,type:f.type,officeExtension:doc.ext,version:f.officeBlob,room:doc.room,owner:doc.owner===user.id,committed});
    }
    if(action==='file' && method==='GET') {
      const data=stored(db,doc.owner,f.officeBlob);requireValue(data,404,'File version unavailable.');
      res.writeHead(200,{'Content-Type':'application/octet-stream','Content-Disposition':"attachment; filename*=UTF-8''"+encodeURIComponent(f.name+'.'+doc.ext),'Cache-Control':'no-store'});return res.end(data);
    }
    if(action==='editors') {
      requireValue(doc.owner===user.id,403,'Only the owner can manage editors.');
      if(method==='GET')return send(res,200,db.prepare('SELECT a.email FROM accounts a JOIN editors e ON e.account=a.id WHERE e.doc=? ORDER BY a.email').all(id));
      requireValue(['POST','DELETE'].includes(method),405,'Unsupported method.');
      const {email}=JSON.parse(await body(req,2048));
      requireValue(typeof email==='string',400,'Enter a beta account email.');
      const person=db.prepare('SELECT id FROM accounts WHERE email=?').get(email.trim().toLowerCase());
      requireValue(person && person.id!==user.id,400,'Choose another registered beta account.');
      if(method==='POST')db.prepare('INSERT OR IGNORE INTO editors VALUES(?,?)').run(id,person.id);
      else transaction(db,()=>{
        if(!db.prepare('DELETE FROM editors WHERE doc=? AND account=?').run(id,person.id).changes)return;
        // Isolate the old live editor process, including any tokens held by other collaborators.
        db.prepare('UPDATE documents SET room=? WHERE id=?').run(randomUUID(),id);
        db.prepare('DELETE FROM office_tokens WHERE doc=?').run(id);
      });
      return send(res,200,{ok:true});
    }
    requireValue(action==='session' && method==='POST',405,'Unsupported document action.');
    const catalog=await discover(),target=catalog.get(doc.ext);requireValue(target,422,'The editor cannot edit this format.');
    const key=token(),expires=Date.now()+8*3600000;
    db.prepare('DELETE FROM office_tokens WHERE expires<=?').run(Date.now());
    db.prepare('INSERT INTO office_tokens VALUES(?,?,?,?)').run(hash(key),id,user.id,expires);
    const url=new URL(target);url.searchParams.set('WOPISrc',wopiOrigin+'/wopi/files/'+doc.room);url.searchParams.set('ui_theme','dark');url.searchParams.set('lang','en-US');
    return send(res,200,{url:url.href,token:key,expires,room:doc.room,owner:doc.owner===user.id,name:f.name,type:f.type});
  }
  async function wopi(req,res,url,origin) {
    const m=/^\/wopi\/files\/([a-f0-9-]{36})(\/contents)?$/.exec(url.pathname);
    requireValue(m,404,'Unknown file.');
    const key=url.searchParams.get('access_token');requireValue(key?.length===43,401,'Editor session expired.');
    const entry=db.prepare('SELECT t.* FROM office_tokens t JOIN documents d ON d.id=t.doc WHERE t.key=? AND d.room=? AND t.expires>?').get(hash(key),m[1],Date.now());
    requireValue(entry,401,'Editor session expired.');
    const doc=db.prepare('SELECT * FROM documents WHERE id=?').get(entry.doc);
    const current=()=>{requireValue(db.prepare('SELECT 1 FROM documents WHERE id=? AND room=?').get(doc.id,m[1]),401,'This live session has ended.');const f=mayEdit(db,doc,entry.account) && findFile(db,doc);requireValue(f,404,'File unavailable.');return f;};
    const file=current(),time=f=>new Date(f.officeSavedAt || f.updated).toISOString();
    if(req.method==='GET' && !m[2]) {
      const person=db.prepare('SELECT email FROM accounts WHERE id=?').get(entry.account);
      return send(res,200,{BaseFileName:file.name+'.'+doc.ext,Size:db.prepare('SELECT length(data) AS n FROM blobs WHERE account=? AND key=?').get(doc.owner,file.officeBlob).n,OwnerId:doc.owner,UserId:entry.account,UserFriendlyName:person.email,Version:file.officeBlob,LastModifiedTime:time(file),UserCanWrite:true,SupportsUpdate:true,SupportsLocks:false,UserCanNotWriteRelative:true,PostMessageOrigin:origin,EnableOwnerTermination:doc.owner===entry.account});
    }
    if(req.method==='GET' && m[2]) {
      const data=stored(db,doc.owner,file.officeBlob);requireValue(data,404,'Missing version.');
      res.writeHead(200,{'Content-Type':'application/octet-stream','Content-Length':data.byteLength,'Cache-Control':'no-store'});return res.end(data);
    }
    requireValue(req.method==='POST' && m[2] && req.headers['x-wopi-override']==='PUT',405,'Unsupported WOPI operation.');
    const data=await body(req,maxFile);
    const at=transaction(db,()=>{
      const f=current();
      const expected=req.headers['x-cool-wopi-timestamp'] || req.headers['x-lool-wopi-timestamp'];
      if((expected && Date.parse(expected)!==Date.parse(time(f))) || f.officeBlob!==file.officeBlob)return null;
      const timestamp=newRevision(db,doc,f,data);
      const receipt=req.headers['x-cool-wopi-extendeddata'] || req.headers['x-lool-wopi-extendeddata'];
      if(typeof receipt==='string' && /^[a-f0-9-]{36}$/.test(receipt)){
        db.prepare('DELETE FROM office_saves WHERE at<?').run(timestamp-3600000);
        db.prepare('INSERT OR REPLACE INTO office_saves VALUES(?,?,?)').run(doc.room,receipt,timestamp);
      }
      return timestamp;
    });
    if(!at)return send(res,409,{LOOLStatusCode:1010,COOLStatusCode:1010});
    return send(res,200,{LastModifiedTime:new Date(at).toISOString()});
  }
  return {api,wopi,discover};
}
