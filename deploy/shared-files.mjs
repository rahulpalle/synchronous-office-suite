import {randomUUID} from 'node:crypto';

const handles=/^[a-z][a-z0-9_-]{2,31}$/;
const ids=/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;
const extensions={Doc:['doc','docx','odt','rtf'],Sheet:['xlsx','xls','ods'],Slide:['pptx','ppt','odp'],Drawing:['odg']};
const nativeTypes=new Set(['Chart','Note','Form','Chat']);
function requireValue(ok,status,message){if(!ok)throw Object.assign(Error(message),{status});}

function checkedContent(file){
  requireValue(file && typeof file.name==='string' && file.name.trim() && file.name.length<=500,400,'A file name is required.');
  requireValue(Buffer.byteLength(JSON.stringify(file))<=2800000,413,'Shared files currently support up to 2 MiB of document data.');
  const result={type:file.type,name:file.name.trim()};
  if(Object.hasOwn(extensions,file.type)){
    requireValue(extensions[file.type].includes(file.ext) && typeof file.bytes==='string' && file.bytes.length>0 &&
      file.bytes.length<=2796204 && file.bytes.length%4===0 && /^[A-Za-z0-9+/]+={0,2}$/.test(file.bytes),400,'Invalid Office document.');
    return {...result,ext:file.ext,bytes:file.bytes};
  }
  requireValue(nativeTypes.has(file.type) && (file.type==='Note'?typeof file.content==='string':
    file.type==='Chat'?Array.isArray(file.content):file.content && typeof file.content==='object' && !Array.isArray(file.content)),400,'Unsupported shared file.');
  return {...result,content:file.content,...(file.type==='Note' && file.note?{note:file.note}:{})};
}

// File content and access control share one conditional write. A stale save cannot undo a revocation.
export async function sharedFileAction({read,write,validUser=name=>handles.test(name),makeId=randomUUID},user,action,id,data){
  requireValue(typeof user==='string' && validUser(user),401,'Sign in to the workspace.');
  if(action==='file-create'){
    const file=checkedContent(data.file);
    const record={id:makeId(),owner:user,members:{},revision:1,contentVersion:1,file};
    if(data.member!==undefined){
      requireValue(validUser(data.member) && data.member!==user && ['viewer','editor'].includes(data.role),400,'Choose another workspace account and a valid role.');
      requireValue(await read('users/'+data.member),404,'That workspace account does not exist.');
      record.members[data.member]=data.role;
    }
    await write('shared-files/'+record.id,record);
    return present(record,user);
  }
  requireValue(ids.test(id),404,'Shared file unavailable.');
  const key='shared-files/'+id,entry=await read(key),current=entry?.value;
  const role=current?.owner===user?'owner':Object.hasOwn(current?.members || {},user)?current.members[user]:null;
  requireValue(role,404,'Shared file unavailable for this account.');
  if(action==='file-open')return present(current,user);
  requireValue(action==='file-save' || action==='file-access',400,'Unknown file action.');
  requireValue(role==='owner' || role==='editor' && action==='file-save',403,'Your role does not allow this change.');
  requireValue(data?.revision===current.revision,409,'The shared file changed. Open the latest version before updating it.');
  const next={...current,revision:current.revision+1};
  if(action==='file-access'){
    const member=String(data.member || '').trim().toLowerCase();
    requireValue(validUser(member) && member!==current.owner,400,'Choose another workspace account.');
    requireValue(['viewer','editor','remove'].includes(data.role),400,'Choose Viewer or Editor.');
    if(data.role!=='remove'){
      requireValue(Object.keys(current.members).length<100 || Object.hasOwn(current.members,member),400,'The file already has 100 members.');
      requireValue(await read('users/'+member),404,'That workspace account does not exist.');
    }
    next.members={...current.members};
    if(data.role==='remove')delete next.members[member];else next.members[member]=data.role;
  }else{
    next.file=checkedContent(data.file);
    next.contentVersion=current.contentVersion+1;
    requireValue(next.file.type===current.file.type,400,'The file type cannot change.');
  }
  try{await write(key,next,{ifMatch:entry.etag});}
  catch(error){
    if(error.name==='BlobPreconditionFailedError' || error.status===412 || error.statusCode===412)requireValue(false,409,'Another change was saved first. Open the latest version.');
    throw error;
  }
  return present(next,user);
}
function present(record,user){
  return {id:record.id,user,owner:record.owner,role:record.owner===user?'owner':record.members[user],revision:record.revision,contentVersion:record.contentVersion,file:record.file,
    ...(record.owner===user?{members:record.members}:{})};
}
