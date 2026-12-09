import test from 'node:test';
import assert from 'node:assert/strict';
import {sharedFileAction} from '../deploy/shared-files.mjs';

test('owner, editor and viewer share one revision-controlled file',async()=>{
  const db=new Map(['owner','editor','viewer','outsider'].map(u=>['users/'+u,{value:true}]));
  const store={read:key=>structuredClone(db.get(key)),write(key,value,options){
    if(options && db.get(key)?.etag!==options.ifMatch)throw Object.assign(Error('conflict'),{status:412});
    db.set(key,{value:structuredClone(value),etag:crypto.randomUUID()});
  }};
  const file={name:'Board memo',type:'Note',content:'Initial draft'};
  let current=await sharedFileAction(store,'owner','file-create',null,{file,owner:'viewer'});
  const {id}=current;
  const call=(user,action,data)=>sharedFileAction(store,user,action,id,data);
  for(const member of ['editor','viewer'])current=await call('owner','file-access',{revision:current.revision,member,role:member});
  const save={file:{...file,content:'Revised'},revision:current.revision};
  assert.equal(current.owner,'owner');
  assert.equal((await call('viewer','file-open')).members,undefined);
  await assert.rejects(call('outsider','file-open'),{status:404});
  await assert.rejects(call('viewer','file-save',save),{status:403});
  await assert.rejects(call('editor','file-access',{member:'outsider',role:'editor',revision:current.revision}),{status:403});
  const simultaneous=await Promise.allSettled([call('editor','file-save',save),call('owner','file-save',save)]);
  assert.equal(simultaneous.filter(r=>r.status==='fulfilled').length,1);
  assert.equal(simultaneous.find(r=>r.status==='rejected').reason.status,409);
  current=await call('viewer','file-open');assert.equal(current.file.content,'Revised');
  await assert.rejects(call('editor','file-save',save),{status:409});
  current=await call('owner','file-access',{revision:current.revision,member:'editor',role:'viewer'});
  await assert.rejects(call('editor','file-save',{...save,revision:current.revision}),{status:403});
  await call('owner','file-access',{revision:current.revision,member:'viewer',role:'remove'});
  await assert.rejects(call('viewer','file-open'),{status:404});
});
