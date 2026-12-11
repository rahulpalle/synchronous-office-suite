// Use an isolated profile to verify that background work is usable by the normal file-open path.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');

async function verify(browser,url) {
  const page=await browser.newPage();
  const errors=[];
  page.on('pageerror',e=>errors.push(e.stack || e.message));
  const nav=label=>page.locator('#nav').getByRole('button',{name:label,exact:true}).click();
  const button=name=>page.getByRole('button',{name,exact:true});
  try {
    await page.goto(url);
    await page.waitForFunction(()=>window.echarts && window.XLSX);
    await page.waitForFunction(()=>idleOfficeEngine?.started,null,{timeout:90000});
    const dataLoads=await page.evaluate(()=>idleOfficeEngine.frame.contentWindow.performance.getEntriesByType('resource')
      .filter(r=>/\/soffice(?:\.[a-f0-9]+)?\.data$/.test(r.name)).map(r=>r.initiatorType));
    assert.deepEqual(dataLoads,['fetch'],'The engine reuses the cancellable data download');
    await page.evaluate(()=>{idleOfficeEngine.frame.contentWindow.preloadTestMarker=true;});
    assert.equal(await page.locator('#editor').isVisible(),false);
    await nav('Docs');
    const doc=button('Operating plan');
    await doc.evaluate(el=>el.addEventListener('click',()=>{window.openAt=performance.now();},{capture:true,once:true}));
    await doc.click();
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    assert.equal(await page.locator('.office-frame').evaluate(el=>el.contentWindow.preloadTestMarker),true);
    const fullOpenMs=await page.evaluate(()=>Math.round(performance.now()-window.openAt));
    for (const width of [390,1280]) {
      await page.setViewportSize({width,height:850});
      const aligned=await page.evaluate(()=>{
        const frame=document.querySelector('main > .office-frame').getBoundingClientRect();
        const surface=document.querySelector('.office-surface').getBoundingClientRect();
        return ['x','y','width','height'].every(key=>Math.abs(frame[key]-surface[key])<2);
      });
      assert.equal(aligned,true,'Native editor fits the editor surface at '+width+'px');
    }
    await button('Back to files').click();

    // Seed a normal local import and open it so that the next Home visit has a recent revision.
    await page.evaluate(async()=>{
      const file={...create('Doc','Preload test document','First version'),officeExtension:'docx'};
      await commitOfficeBlob(file,undefined,wordPackage(file));
    });
    await button('Preload test document').click();
    await button('Back to files').click();
    await page.goto(url);
    await page.waitForFunction(()=>Boolean(pendingOpeningFile?.surface));
    const preparedText=await page.evaluate(async()=>{
      const entry=pendingOpeningFile;
      const result=await entry?.surface;
      if (!result) return;
      const field=result.host.querySelector('[contenteditable]');
      field.dataset.preloadTest='prepared';return field.textContent;
    });
    assert.equal(preparedText,'First version');
    await nav('Docs');
    await button('Preload test document').click();
    const field=page.locator('.office-opening [data-preload-test="prepared"]');
    await field.fill('Saved from the prepared editor');
    await button('Save').click();
    await page.waitForFunction(()=>files.some(f=>f.officeExcerpt==='Saved from the prepared editor'));
    await button('Back to files').click();

    await page.goto(url);
    await page.locator('#search-toggle').focus();
    await page.waitForFunction(()=>idleOfficeEngine?.snapshot?.id===files.find(f=>f.name==='Preload test document')?.id && Boolean(idleOfficeEngine?.snapshot),null,{timeout:90000});
    assert.equal(await page.evaluate(()=>document.activeElement.id),'search-toggle');
    await nav('Docs');
    const recent=button('Preload test document');
    await recent.evaluate(el=>{
      el.addEventListener('click',()=>{
        window.recentStart=performance.now();
        document.addEventListener('click',()=>{window.recentFullTime=document.querySelector('.office-frame:not([data-opening])') && performance.now()-window.recentStart;},{once:true});
      },{capture:true,once:true});
    });
    await recent.click();
    const recentFullOpenMs=await page.evaluate(()=>window.recentFullTime);
    assert.equal(typeof recentFullOpenMs,'number');
    await page.frameLocator('.office-frame').locator('#qtcanvas').focus();
    await page.keyboard.type('Warm edit ');
    await button('Save').click();
    await page.waitForFunction(()=>files.some(f=>f.id===sessionStorage.getItem(recentOfficeKey) && f.officeExcerpt?.includes('Warm edit')));
    await button('Back to files').click();

    // A newer revision must supersede a prepared surface for the same file.
    await page.goto(url);
    await page.waitForFunction(()=>Boolean(pendingOpeningFile?.surface));
    await page.evaluate(()=>pendingOpeningFile.surface.then(()=>true));
    await page.evaluate(async()=>{
      const old=files.find(f=>f.name==='Preload test document');
      const updated={...old,content:'Changed since preload'};
      await commitOfficeBlob(updated,old,wordPackage(updated));
    });
    await nav('Docs');
    await button('Preload test document').click();
    await page.getByRole('textbox',{name:'Document text',exact:true}).filter({hasText:'Changed since preload'}).waitFor();
    assert.deepEqual(errors,[]);
    console.log('Home preloaded editor tools, retained navigation, and opened the correct saved revision.',{fullOpenMs,recentFullOpenMs});
  } finally {await page.close();}

  const saver=await browser.newPage();
  try {
    await saver.addInitScript(()=>Object.defineProperty(navigator,'connection',{configurable:true,value:{saveData:true}}));
    await saver.goto(url);
    await saver.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>setTimeout(resolve,1400))));
    assert.equal(await saver.locator('.office-idle-engine,script[src*="vendor/charts/"]').count(),0);
    await saver.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    await saver.getByRole('button',{name:'New doc',exact:true}).click();
    await saver.getByRole('textbox',{name:'Document content'}).fill('On demand');
    console.log('Data Saver skipped speculative downloads and allowed immediate editing.');
  } finally {await saver.close();}
}

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((ok,fail)=>server.once('error',fail).listen(0,'127.0.0.1',ok));
  let browser;
  try {
    browser=process.env.WEBKIT?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH});
    await verify(browser,process.env.OFFICE_TEST_URL || 'http://127.0.0.1:'+server.address().port);
  } finally {await browser?.close();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
