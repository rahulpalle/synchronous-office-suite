const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler());
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const url='http://127.0.0.1:'+server.address().port;
    const source=await browser.newPage(),target=await browser.newPage();
    const errors=[];source.on('pageerror',e=>errors.push(e.message));target.on('pageerror',e=>errors.push(e.message));
    await Promise.all([source.goto(url),target.goto(url)]);
    await source.evaluate(async()=>{
      const record=create('Sheet','Recovery workbook',[['Units','6'],['Total','=B1*2']]);
      record.parent='sample-0';
      const original=await commitOfficeBlob({...record,officeExtension:'xlsx'},undefined,excelPackage(record));
      // Previously saved revisions used IndexedDB Blob values.
      const legacyBlob=await savedOfficeBlob(original);
      await officeStore('readwrite', store=>store.put(legacyBlob,original.officeBlob));
      const revised={...original,content:[['Units','7'],['Total','=B1*2']]};
      await commitOfficeBlob(revised,original,excelPackage(revised));
      const note=create('Note','Meeting decisions','Publish the budget');note.meetingId='meeting-1';
      note.note={labels:['Finance'],items:[{id:'check-1',text:'Get approval',done:true}]};
      const receipt=create('Chat','Meeting follow-up',[{role:'assistant',text:'Saved a draft.',links:[{id:'draft-1',record:true,name:'Review follow-up'}]}]);
      save([...files,note,{...receipt,assistantChat:true}]);
      workspaceRecords=[{id:'meeting-1',type:'meeting',title:'Budget review',body:'',when:'2027-03-03T12:00',end:'2027-03-03T13:00'},{id:'draft-1',type:'draft',title:'Review follow-up',body:'Attached budget.'}];
      localStorage.setItem(recordsKey,JSON.stringify(workspaceRecords));
      localStorage.setItem('synchronous.share.'+note.id,JSON.stringify({owner:'private-owner-test'}));
    });
    const btn=(p,n)=>p.getByRole('button',{name:n,exact:true});
    await btn(source,'Workspace settings').click();
    await source.getByRole('tab',{name:'Storage'}).click();
    const pending=source.waitForEvent('download');await btn(source,'Download backup').click();
    const download=await pending,parts=[];for await(const c of await download.createReadStream())parts.push(c);
    const bytes=Buffer.concat(parts);assert.equal(bytes.subarray(0,8).toString(),'SYNCOFF1');assert.ok(!bytes.includes(Buffer.from('private-owner-test')));
    await btn(target,'Workspace settings').click();
    await target.getByRole('tab',{name:'Storage'}).click();
    async function upload(data) {
      await target.locator('#backup-picker').setInputFiles({name:'test.syncbackup',mimeType:'application/octet-stream',buffer:data});
    }
    const bad=Buffer.from(bytes);bad[bad.length-1]^=0xff;await upload(bad);
    await target.getByText('An office revision failed its integrity check.').waitFor();assert.equal(await target.locator('#backup-confirm').isVisible(),false);
    await upload(bytes);await btn(target,'Restore as copies').click();await target.getByText('Restored 11 files and 2 records.').waitFor();
    await upload(bytes);await btn(target,'Restore as copies').click();await target.getByText('Restored 0 files and 0 records.').waitFor();
    await target.reload();
    const check=await target.evaluate(async()=>{
      const f=files.find(f=>f.name==='Recovery workbook'), n=files.find(f=>f.name==='Meeting decisions');
      return {parent:files.find(x=>x.id===f.parent)?.name,versions:f.officeVersions.length,
        original:await archiveHex(await archiveHash(await readOfficeRevision(f.officeOriginal.key))),
        current:await archiveHex(await archiveHash(await savedOfficeBlob(f))),meeting:workspaceRecords.find(r=>r.id===n.meetingId)?.title,
        count:files.filter(f=>f.name==='Recovery workbook').length,originalFiles:files.some(f=>f.id==='sample-0')};
    });
    assert.equal(check.parent,'Weekly Review');assert.equal(check.versions,1);assert.notEqual(check.original,check.current);
    assert.equal(check.meeting,'Budget review');assert.equal(check.count,1);assert.ok(check.originalFiles);
    await btn(target.locator('#nav'),'Chats').click();await btn(target,'Meeting follow-up').click();
    await btn(target,'Open Review follow-up').click();
    assert.equal(await target.locator('#file-action-dialog').getByLabel('Message').inputValue(),'Attached budget.');
    await btn(target.locator('#file-action-dialog'),'Close').click();await target.locator('#assistant-close').click();
    await btn(target.locator('#nav'),'Sheets').click();await btn(target,'Recovery workbook').click();
    await target.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    assert.deepEqual(errors,[]);
    console.log('Backup recovered editable native workbook bytes, revision history, notes, folder and meeting links across isolated profiles. Damaged archives were rejected and repeat restore created no duplicates.');
  }finally{await browser?.close();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
