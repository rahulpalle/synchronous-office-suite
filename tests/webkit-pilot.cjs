const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {webkit}=require('playwright');

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler());
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=await webkit.launch();
    const page=await browser.newPage({viewport:{width:390,height:844}});
    await page.route('https://**/*',route=>route.abort());
    const errors=[];page.on('pageerror',e=>errors.push(e.stack || e.message));
    await page.goto('http://127.0.0.1:'+server.address().port);
    const nav=page.locator('#nav');
    const btn=(p,s)=>p.getByRole('button',{name:s,exact:true});
    const routes=await nav.locator('button[data-view]').evaluateAll(nodes=>nodes.map(n=>n.title));
    assert.equal(routes.length,21,'Application must initialize on WebKit');assert.ok(routes.includes('Messages'));
    for(const route of routes) {
      await btn(nav,route).click();
      assert.equal(await page.locator('#crumb').textContent(),route);
      assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true,route);
    }
    await btn(nav,'Notes').click();await btn(page,'Team sync notes').click();
    await page.getByLabel('Content',{exact:true}).fill('WebKit pilot');await btn(page,'Save').click();await btn(page,'Back to files').click();
    await page.getByText('WebKit pilot',{exact:true}).waitFor();
    await btn(page,'Actions for Team sync notes').click();await btn(page,'Rename').click();
    await page.locator('#file-action-dialog').getByLabel('Name',{exact:true}).fill('WebKit note');
    await btn(page.locator('#file-action-dialog'),'Rename').click();await btn(page,'WebKit note').waitFor();
    const native=await page.evaluate(()=>({isolated:crossOriginIsolated,sharedArrayBuffer:typeof SharedArrayBuffer,available:canRunOffice}));
    assert.equal(native.available,true,JSON.stringify(native));
    await page.setViewportSize({width:1280,height:850});
    for(const [route,label] of [['Docs','Operating plan'],['Sheets','Weekly metrics'],['Slides','Weekly review'],['Drawings','Workflow map']]) {
      await btn(nav,route).click();await btn(page,label).click();
      const frame=page.frameLocator('.office-frame');
      await page.locator('.office-frame:not([data-opening])').waitFor({timeout:120000});
      if(route==='Docs'){
        await frame.getByRole('tab',{name:'Table',exact:true}).click();
        await btn(frame,'Table…').click();
        const dialog=frame.getByRole('dialog',{name:'Insert table'});
        await btn(dialog,'Insert').click();
        await dialog.waitFor({state:'hidden'});
        await page.keyboard.type('WebKit table');
      }
      await btn(page,'Save').click();
      try {
        await page.waitForFunction(name => files.some(f => f.name === name && f.officeBlob), label, { timeout: 30000 });
      } catch (error) {
        throw new Error(route + ' save failed: ' + await page.locator('.office-status').innerText() + ' | ' + errors.join(', '), {cause:error});
      }
      console.log('WebKit saved ' + route);
      assert.ok(await page.evaluate(name=>files.find(f=>f.name===name)?.officeBlob,label));
      if(route==='Docs'){
        const text=await page.evaluate(async name=>{
          const zip=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name===name)));
          const xml=await (await zip.read('word/document.xml',4000000)).text();
          return new DOMParser().parseFromString(xml,'application/xml').getElementsByTagNameNS('*','tc')[0]?.textContent;
        },label);
        assert.equal(text,'WebKit table');
      }
      await btn(page,'Back to files').click();
    }
    assert.deepEqual(errors,[]);
    console.log('WebKit passed '+routes.length+' narrow-screen destinations, note editing, file actions and native save in Writer, Calc, Impress and Draw.');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
