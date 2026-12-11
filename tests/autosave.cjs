// Exercise persistence through the editor controls, including a close ahead of the debounce.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function verify(browser,url) {
  const context = await browser.newContext({viewport:{width:1280,height:850}});
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  await page.goto(url);
  const toggle=page.getByRole('switch',{name:'Autosave',exact:true});
  const button=name=>page.getByRole('button',{name,exact:true});
  const back=()=>button('Back to files').click();
  const openNew=(type,name)=>page.evaluate(([type,name])=>
    openWorkspaceFile(create(type,name),true,{blank:true}),[type,name]);
  const read=name=>page.evaluate(name=>JSON.parse(localStorage.getItem('synchronous.files')).find(f=>f.name===name),name);
  const waitSaved=name=>page.waitForFunction(name=>JSON.parse(localStorage.getItem('synchronous.files')).some(f=>f.name===name),name);
  const peer=await context.newPage();
  await peer.goto(url);
  await openNew('Note','Autosave note');
  const note=page.getByRole('textbox',{name:'Content',exact:true});
  await note.fill('pending edit');
  await toggle.click(); // Turn off with a save already scheduled.
  await page.waitForTimeout(1750);
  assert.equal(await read('Autosave note'),undefined);
  await peer.waitForFunction(()=>!document.querySelector('#office-autosave').checked);
  await button('Save').click();
  assert.equal((await read('Autosave note')).content,'pending edit');
  await note.fill('re-enabled');
  await peer.locator('#settings').click();
  await peer.getByRole('tab',{name:'Preferences',exact:true}).click();
  await peer.getByLabel('Automatically save workspace edits').check();
  await page.waitForFunction(()=>document.querySelector('.autosave-switch').ariaChecked==='true');
  await page.waitForFunction(()=>JSON.parse(localStorage.getItem('synchronous.files')).some(f=>f.content==='re-enabled'));
  await note.fill('saved by closing');
  await back();
  assert.equal((await read('Autosave note')).content,'saved by closing');
  await peer.close();

  for(const type of ['Form','Chart','Chat']){
    const title='Autosave '+type;
    await openNew(type,title);
    if(type==='Form') await page.getByLabel('Question',{exact:true}).fill('A question');
    if(type==='Chart') await page.getByLabel('File name',{exact:true}).fill(title+' report');
    if(type==='Chat') await page.getByRole('textbox',{name:'Message',exact:true}).fill('unfinished');
    const name=type==='Chart'?title+' report':title;
    await waitSaved(name);
    const file=await read(name);
    if(type==='Form') assert.equal(file.content.fields[0].label,'A question');
    if(type==='Chat'){
      assert.deepEqual(file.content,[]);assert.equal(file.chatDraft.text,'unfinished');
      assert.doesNotMatch(await page.evaluate(id=>exportFormat(files.find(f=>f.id===id))[3],file.id),/unfinished/);
      await back();
      await page.evaluate(id=>openWorkspaceFile(files.find(f=>f.id===id)),file.id);
      assert.equal(await page.getByRole('textbox',{name:'Message',exact:true}).inputValue(),'unfinished');
      await button('Post message').click();
      assert.deepEqual((await read(name)).content,['unfinished']);assert.equal((await read(name)).chatDraft,null);
    }
    await back();
  }
  await openNew('Note','Untouched');await back();assert.equal(await read('Untouched'),undefined);
  await openNew('Note','Manual draft');await toggle.click();await note.fill('discard this');
  await back();await page.getByRole('dialog').getByRole('button',{name:'Discard',exact:true}).click();
  assert.equal(await read('Manual draft'),undefined);
  await page.reload();await openNew('Note','Reopened');assert.equal(await toggle.getAttribute('aria-checked'),'false');
  await toggle.click();await back();
  await page.locator('#nav').getByRole('button',{name:'Drafts',exact:true}).click();
  await button('New draft').click();
  const modal=page.locator('#file-action-dialog');
  await modal.getByLabel('Message',{exact:true}).fill('Unfinished email');
  await page.waitForFunction(()=>JSON.parse(localStorage.getItem('synchronous.records')||'[]').some(r=>r.body==='Unfinished email'));
  await modal.getByLabel('Subject',{exact:true}).fill('One draft');
  await modal.getByRole('button',{name:'Close draft'}).click();
  assert.deepEqual(await page.evaluate(()=>JSON.parse(localStorage.getItem('synchronous.records')).filter(r=>r.type==='draft').map(r=>r.title)),['One draft']);
  console.log('Forms, reports, chat drafts, email drafts, cross-tab preferences, manual save, discard and reopening passed.');

  for(const type of ['Doc','Sheet','Slide','Drawing']){
    const title='Native '+type;
    await openNew(type,title);
    const frame=page.frameLocator('.office-frame');
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:120000});
    await frame.getByRole('tab',{name:'Home',exact:true}).waitFor();
    await page.waitForFunction(()=>!document.querySelector('.native-file-actions [aria-label="Save"]').disabled);
    await toggle.click();
    await page.getByLabel('File name').fill(title+' edited');
    if(type==='Sheet'){
      const address=frame.getByRole('textbox',{name:'Cell address'});
      await address.fill('A1');await address.press('Enter');
      const formula=frame.getByRole('textbox',{name:'Cell value or formula'});
      await formula.fill('8493');await formula.press('Enter');
    }
    if(type==='Sheet')await frame.getByRole('button',{name:'Add worksheet'}).click();
    if(type==='Slide')await frame.locator('#commands [data-command=".uno:InsertPage"]').click();
    if(type==='Drawing'){
      await frame.getByRole('tab',{name:'Draw',exact:true}).click();
      await frame.getByRole('button',{name:'Insert Rectangle',exact:true}).click();
      const r=await frame.locator('canvas[aria-busy="false"]').boundingBox();
      await page.mouse.move(r.x+r.width*.45,r.y+r.height*.46);await page.mouse.down();
      await page.mouse.move(r.x+r.width*.55,r.y+r.height*.55,{steps:12});await page.mouse.up();
    }
    if(type==='Doc'){
      await frame.locator('canvas').first().focus();await page.keyboard.type('Saved with autosave');
      await page.waitForTimeout(5200);assert.equal(await read(title+' edited'),undefined);
      await button('Save').click();await waitSaved(title+' edited');
      assert.match((await read(title+' edited')).officeExcerpt,/Saved with autosave/);
      await frame.locator('canvas').first().focus();await page.keyboard.type(' and a final change');
    }
    await toggle.click();
    if(type==='Doc' || type==='Drawing') await back(); // Flush before the timer.
    await waitSaved(title+' edited');
    const file=await read(title+' edited');
    assert.ok(file.officeBlob);
    if(type==='Doc'){
      await page.locator('.office-frame').waitFor({state:'detached'});
      assert.match((await read(title+' edited')).officeExcerpt,/and a final change/);
    }
    if(type!=='Doc'){
      const count=await page.evaluate(async({file,type})=>{
        const archive=await readOfficeArchive(await savedOfficeBlob(file));
        if(type==='Sheet')return archive.names.filter(path=>/^xl\/worksheets\/sheet\d+\.xml$/.test(path)).length;
        if(type==='Slide')return archive.names.filter(path=>/^ppt\/slides\/slide\d+\.xml$/.test(path)).length;
        const xml=await (await archive.read('content.xml',8000000)).text();
        return new DOMParser().parseFromString(xml,'application/xml').getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:drawing:1.0','rect').length;
      },{file,type});
      assert.equal(count,type==='Drawing'?1:2,'Autosaved '+type+' content');
    }
    if(type==='Sheet') assert.match(file.officeExcerpt,/8493/);
    if(type==='Sheet') {
      const formula=frame.getByRole('textbox',{name:'Cell value or formula'});
      await formula.fill('Last edit before closing');
      await back();
      await page.locator('.office-frame').waitFor({state:'detached'});
      assert.match((await read(title+' edited')).officeExcerpt,/Last edit before closing/);
    }
    if(type==='Slide') await back();
    await page.locator('.office-frame').waitFor({state:'detached'});
  }
  assert.deepEqual(errors,[]);
  console.log('Standalone Docs, Sheets, Slides and Drawings saved Office files with Autosave and when leaving an editor.');
  await context.close();
}
async function main(){
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    await verify(browser,'http://127.0.0.1:'+server.address().port);
  }finally{await browser?.close();server.closeAllConnections();await new Promise(resolve=>server.close(resolve));}
}
main().catch(error=>{console.error(error);process.exitCode=1;});
