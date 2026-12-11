// Use fresh local files and exercise the same browser-facing commands as the ribbon.
const assert = require('node:assert/strict');
const {readFile} = require('node:fs/promises');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function checkFreezePanes(page,frame,file){
  const address=frame.getByLabel('Cell address');
  await address.fill('B2');await address.press('Enter');
  const menu=frame.locator('#commands [data-command=".uno:FreezePanes"]');
  const save=page.getByRole('button',{name:'Save',exact:true});
  for(const [command,x,y] of [['FreezePanes',1,1],['FreezePanes',0,0],
    ['FreezePanesRow',0,1],['FreezePanes',0,0],['FreezePanesColumn',1,0]]){
    await menu.click();
    await frame.locator('dialog[open] [data-command=".uno:'+command+'"]').click();
    await frame.locator('dialog[open]').waitFor({state:'hidden'});
    await save.click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
    const split=await page.evaluate(async name=>{
      const f=files.find(f=>f.name===name),zip=await readOfficeArchive(await savedOfficeBlob(f));
      const text=await (await zip.read('xl/worksheets/sheet1.xml',4000000)).text();
      const pane=new DOMParser().parseFromString(text,'application/xml').getElementsByTagNameNS('*','pane')[0];
      return [Number(pane?.getAttribute('xSplit')||0),Number(pane?.getAttribute('ySplit')||0)];
    },file);
    assert.deepEqual(split,[x,y],command+' in the saved worksheet');
  }
}

async function checkRehearsal(page,frame,file){
  await frame.getByRole('tab',{name:'Home',exact:true}).click();
  await frame.locator('#commands [data-command=".uno:InsertPage"]').click();
  await frame.locator('#page-strip').getByRole('button',{name:'Slide 2',exact:true}).waitFor();
  const group=frame.getByRole('tab',{name:'Slide Show',exact:true});
  if(await group.count()) await group.click();
  else await frame.getByLabel('More tool groups').selectOption('Slide Show');
  await frame.locator('[data-command=".uno:RehearseTimings"]').click();
  const show=frame.locator('#slide-player');
  await show.getByText(/^1 \/ /).waitFor();
  const viewport=page.viewportSize();
  await page.setViewportSize({width:320,height:700});
  await show.getByRole('button',{name:'Speaker notes'}).click();
  const usable=await show.evaluate(el=>{
    const controls=el.querySelector('#show-controls'),notes=el.querySelector('#slide-notes');
    return notes.getBoundingClientRect().bottom<=controls.getBoundingClientRect().top &&
      [...controls.querySelectorAll('button:not([hidden])')].every(button=>{
        const bounds=button.getBoundingClientRect();
        return bounds.width>0 && bounds.left>=0 && bounds.right<=innerWidth && bounds.bottom<=innerHeight;
      });
  });
  assert.ok(usable,'All rehearsal controls and notes must fit together on a phone');
  await show.getByRole('button',{name:'Next slide'}).click();
  await show.getByText(/^2 \/ /).waitFor();
  await show.getByRole('button',{name:'Keep timings'}).click();
  await show.waitFor({state:'hidden'});
  await page.setViewportSize(viewport);
  await frame.getByText('Slide timings applied.').waitFor();
  await page.getByRole('button',{name:'Save',exact:true}).click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  const timings=await page.evaluate(async name=>{
    const file=files.find(f=>f.name===name),pkg=await readOfficeArchive(await savedOfficeBlob(file));
    const durations=[];
    for(const slide of [1,2]){
      const xml=await (await pkg.read('ppt/slides/slide'+slide+'.xml',2000000)).text();
      const doc=new DOMParser().parseFromString(xml,'application/xml');
      durations.push(Number(doc.getElementsByTagNameNS('*','transition')[0]?.getAttribute('advTm')));
    }
    return durations;
  },file);
  assert.ok(timings.every(ms=>ms>0),'Expected an automatic advance time on both saved slides: '+timings);
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
  await page.getByRole('button',{name:file,exact:true}).click();
  await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
  if(await group.count()) await group.click();
  else await frame.getByLabel('More tool groups').selectOption('Slide Show');
  await frame.getByRole('button',{name:'Present with notes',exact:true}).click();
  await show.getByText(/^2 \/ 2$/).waitFor();
  await show.waitFor({state:'hidden'});
  console.log('Reopened the timed PPTX and observed automatic advance and completion.');
}

async function checkLayers(page,frame,file){
  const group=name=>frame.getByRole('tab',{name,exact:true}).click();
  const command=id=>frame.locator('#commands [data-command=".uno:'+id+'"]').click();
  const layers=frame.getByRole('navigation',{name:'Drawing layers'});
  const tab=name=>layers.getByRole('button',{name,exact:true});
  const dialog=frame.locator('#drawing-layer'),name=dialog.getByLabel('Layer name');
  const apply=()=>dialog.getByRole('button',{name:/^(Apply|Insert)$/}).click();
  await group('Draw');await command('InsertLayer');
  await name.fill('Layout');await apply();
  await dialog.getByText('A layer with that name already exists.').waitFor();
  await name.fill('Overlay');await dialog.getByLabel('Printable').uncheck();await apply();
  await tab('Overlay').waitFor();
  await command('ModifyLayer');
  await dialog.waitFor();
  assert.equal(await name.inputValue(),'Overlay');
  assert.equal(await dialog.getByLabel('Printable').isChecked(),false);
  await name.fill('Review marks');await dialog.getByLabel('Locked').check();await apply();
  await tab('Review marks').waitFor();
  await group('Home');await command('Undo');await tab('Overlay').waitFor();
  await command('Redo');await tab('Review marks').waitFor();
  await page.getByRole('button',{name:'Save',exact:true}).click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  const paper=await page.evaluate(async title=>{
    const saved=files.find(entry=>entry.name===title);
    const zip=await readOfficeArchive(await savedOfficeBlob(saved));
    const styles=await (await zip.read('styles.xml',4000000)).text();
    const layout=new DOMParser().parseFromString(styles,'application/xml').getElementsByTagNameNS('*','page-layout-properties')[0];
    return {width:layout.getAttribute('fo:page-width'),height:layout.getAttribute('fo:page-height'),orientation:layout.getAttribute('style:print-orientation')};
  },file);
  assert.equal(paper.orientation,'landscape');
  assert.match(paper.width,/^19\.05(?:0*)cm$/);
  assert.ok(paper.height.endsWith('cm') && Math.abs(parseFloat(paper.height)-11.1125)<.001);
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
  await page.getByRole('button',{name:file,exact:true}).click();
  await tab('Review marks').click({timeout:90000});
  await group('Draw');await command('ModifyLayer');
  await dialog.waitFor();
  assert.equal(await name.inputValue(),'Review marks');
  assert.equal(await dialog.getByLabel('Locked').isChecked(),true);
  assert.equal(await dialog.getByLabel('Printable').isChecked(),false);
  await dialog.getByRole('button',{name:'Cancel'}).click();
  console.log('Drawings created and renamed a layer, rejected a duplicate, undid and redid the change and reopened the ODG with its layer settings.');
}

async function checkPreview(page, section, file) {
  await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
  if(section==='Docs'){
    await page.route('**/office/runtime/ribbon.json',route=>route.fulfill({status:503,body:''}));
  }else if(section==='Drawings'){
    // Stall the first engine after the workspace sends its file. Leave the
    // host and the replacement engine unchanged to exercise real recovery.
    await page.route('**/office/frame.js',async route=>{
      const response=await route.fetch();
      const source=await response.text();
      const open="officeThread.postMessage({ kind: 'open', name: documentName";
      assert.ok(source.includes(open));
      await route.fulfill({status:200,contentType:"application/javascript",headers:{"Cache-Control":"no-store"},body:source.replace(open,"return; "+open)});
    },{times:1});
  }
  await page.getByRole('button',{name:file,exact:true}).click();
  const frame = page.frameLocator('.office-frame');
  if(section==='Docs'){
    await page.locator('.office-status').filter({hasText:'The editor toolbar could not load. Retry opening the file.'}).waitFor({state:'attached',timeout:90000});
    assert.equal(await page.getByRole('button',{name:'Save',exact:true}).isEnabled(),true);
    await page.unroute('**/office/runtime/ribbon.json');
    await page.getByRole('textbox',{name:'File name',exact:true}).fill('Rename while opening');
    await page.getByRole('button',{name:'Open full editor',exact:true}).click();
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    assert.equal(await page.getByRole('textbox',{name:'File name',exact:true}).inputValue(),'Rename while opening');
    await page.getByRole('textbox',{name:'File name',exact:true}).fill(file);
  }else if(section==='Drawings'){
    const initial = await page.locator('.office-frame').elementHandle();
    await page.waitForFunction(frame=>!frame.isConnected,initial,{timeout:90000});
  }
  await frame.getByRole('tab',{name:'View',exact:true}).click({timeout:90000});
  if(section==='Docs'||section==='Sheets'){
    const full=frame.locator('#commands [data-command=".uno:FullScreen"]');
    await full.click();
    await page.waitForFunction(()=>document.fullscreenElement===document.querySelector('.office-frame'));
    await frame.locator('[data-command=".uno:FullScreen"][aria-pressed="true"]').waitFor();
    await full.click();await page.waitForFunction(()=>!document.fullscreenElement);
    await frame.locator('[data-command=".uno:FullScreen"][aria-pressed="false"]').waitFor();
  }
  await frame.locator('#commands [data-command=".uno:Print"]').click();
  const dialog = page.getByRole('dialog',{name:'Print preview'});
  await dialog.waitFor();
  await dialog.getByRole('button',{name:'Print',exact:true}).waitFor();
  const download = page.waitForEvent('download');
  await dialog.getByRole('link',{name:'Download PDF'}).click();
  const pdf = await download;
  assert.equal(pdf.suggestedFilename(),file+'.pdf');
  assert.equal((await readFile(await pdf.path())).subarray(0,5).toString(),'%PDF-');
  await dialog.getByRole('button',{name:'Close',exact:true}).click();
  if(section==='Slides') await checkRehearsal(page,frame,file);
  if(section==='Sheets') await checkFreezePanes(page,frame,file);
  if(section==='Drawings') await checkLayers(page,frame,file);
  await frame.getByRole('tab',{name:'View',exact:true}).click();
  if(section==='Docs'){
    const canvas=frame.locator('#qtcanvas');
    await canvas.focus();
    await page.keyboard.type('Edited before opening another tab. ');
  }
  await frame.locator('#commands [data-command=".uno:NewWindow"]').click();
  const link=page.getByRole('link',{name:'Open in new tab',exact:true});
  await link.waitFor();
  const [second]=await Promise.all([page.context().waitForEvent('page'),link.click()]);
  try {
    await second.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    const saved=await second.evaluate(async()=>{
      const id=new URL(location.href).searchParams.get('file');
      const record=files.find(f=>f.id===id);
      const pkg=await readOfficeArchive(await savedOfficeBlob(record));
      const doc=pkg.names.includes('word/document.xml')?await (await pkg.read('word/document.xml',4000000)).text():null;
      return {name:record.name,doc};
    });
    assert.equal(saved.name,file);
    if(section==='Docs') assert.match(saved.doc,/Edited before opening another tab/);
  }finally{await second.close();}
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
}
(async()=>{
  let origin=process.env.OFFICE_TEST_ORIGIN,server,browser;
  if(!origin){
    const {createWorkspaceHandler}=await import('../server.mjs');
    server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
    await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
    origin='http://127.0.0.1:'+server.address().port;
  }
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const page=await browser.newPage({viewport:{width:1440,height:900}});
    // Fault injection exercises on-demand startup. The separate preload suite covers warm startup.
    await page.addInitScript(()=>Object.defineProperty(navigator,'connection',{configurable:true,value:{saveData:true}}));
    await page.goto(origin);
    for(const [section,file] of Object.entries({Docs:'Operating plan',Sheets:'Weekly metrics',Slides:'Weekly review',Drawings:'Workflow map'})){
      if(process.argv[2] && process.argv[2]!==section) continue;
      try {await checkPreview(page,section,file);}
      catch(error){
        console.error(section,await page.locator('.office-status').allTextContents(),await page.locator('.office-notice:visible').allTextContents());
        throw error;
      }
      console.log(section+' created a printable PDF from the open file.');
    }
  }finally{await browser?.close();server?.closeAllConnections();server?.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
