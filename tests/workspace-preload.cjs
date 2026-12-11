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
    await page.goto(url+'/#docs');
    await page.waitForFunction(()=>window.echarts && window.XLSX);
    await page.waitForFunction(()=>[...idleOfficeEngines].some(engine=>engine.snapshot?.id===files.find(f=>f.name==='Operating plan')?.id && engine.snapshot),null,{timeout:90000});
    const dataLoads=await page.evaluate(()=>preparedOfficeEngine(officeTarget(files.find(f=>f.name==='Operating plan'))).frame.contentWindow.performance.getEntriesByType('resource')
      .filter(r=>/\/soffice(?:\.[a-f0-9]+)?\.data$/.test(r.name)).map(r=>r.initiatorType));
    assert.deepEqual(dataLoads,['fetch'],'The engine reuses the cancellable data download');
    await page.evaluate(()=>{preparedOfficeEngine(officeTarget(files.find(f=>f.name==='Operating plan'))).frame.contentWindow.preloadTestMarker=true;});
    assert.equal(await page.locator('#editor').isVisible(),false);
    const doc=button('Operating plan');
    await doc.evaluate(el=>el.addEventListener('click',()=>{window.openAt=performance.now();},{capture:true,once:true}));
    await doc.evaluate(el=>el.click());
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

    // Import two local documents without opening either. Enter their library in a
    // fresh page with no recent-file hint, then activate the second tile without hover/focus.
    await page.evaluate(async()=>{
      for (const name of ['First imported file','Second imported file']) {
        const file={...create('Doc',name,'Original '+name),officeExtension:'docx'};
        await commitOfficeBlob(file,undefined,wordPackage(file));
      }
      sessionStorage.removeItem(recentOfficeKey);
      localStorage.removeItem(recentOfficeKey);
    });
    await page.goto(url+'/#docs');
    const unseen=await page.evaluate(()=>[...document.querySelectorAll('#files .file-name,#file-grid .library-card-open')]
      .filter(el=>el.getClientRects().length && el.getAttribute('aria-label').includes('imported file'))
      .map(el=>el.getAttribute('aria-label'))[officePreloadLimit-1]);
    assert.ok(unseen);
    await page.waitForFunction(name=>Boolean(preparedOfficeEngine(officeTarget(files.find(f=>f.name===name)))?.snapshot),unseen,{timeout:90000});
    assert.equal(await page.evaluate(()=>performance.getEntriesByType('resource').filter(r=>
      new URL(r.name).pathname.endsWith('.wasm')).length),1,'Listing two files shares the same runtime download');
    const instantMs=await button(unseen).evaluate(async el=>{
      if(el.matches(':hover,:focus')) throw Error('The unopened file already received intent');
      const start=performance.now();
      el.click();
      await Promise.resolve();
      const frame=document.querySelector('.office-frame:not([data-opening])');
      if (!frame || frame.contentDocument.activeElement?.id!=='qtcanvas') throw Error('Full editor did not take the cursor on click');
      return Math.round(performance.now()-start);
    });
    await page.keyboard.type('First-click edit ');
    await button('Save').click();
    await page.waitForFunction(name=>files.some(f=>f.name===name && f.officeExcerpt?.includes('First-click edit') &&
      f.officeExcerpt.includes('Original '+name)),unseen);
    const saved=await page.evaluate(async name=>{
      const blob=await savedOfficeBlob(files.find(file=>file.name===name));
      return (await officeContext(blob,'Doc')).officeExcerpt;
    },unseen);
    assert.ok(saved.includes('First-click edit') && saved.includes('Original '+unseen));
    console.log('Never-opened file, no hover or focus, click to focused full editor:',instantMs,'ms. First keystrokes and original content saved.');
    await button('Back to files').click();

    // Seed a normal local import and open it so that the next Home visit has a recent revision.
    await page.evaluate(async()=>{
      const file={...create('Doc','Preload test document','First version'),officeExtension:'docx'};
      await commitOfficeBlob(file,undefined,wordPackage(file));
    });
    await button('Preload test document').click();
    await button('Back to files').click();
    await page.evaluate(()=>sessionStorage.removeItem(recentOfficeKey));
    await page.goto(url);
    await page.locator('#search-toggle').focus();
    await page.waitForFunction(()=>Boolean(preparedOfficeEngine(officeTarget(files.find(f=>f.name==='Preload test document')))?.snapshot),null,{timeout:90000});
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

    // A newer revision must supersede the native session prepared for the same file.
    await page.goto(url);
    await page.waitForFunction(()=>Boolean(preparedOfficeEngine(officeTarget(files.find(f=>f.name==='Preload test document')))?.snapshot),null,{timeout:90000});
    await page.evaluate(async()=>{
      const old=files.find(f=>f.name==='Preload test document');
      const updated={...old,content:'Changed since preload'};
      await commitOfficeBlob(updated,old,wordPackage(updated));
    });
    await nav('Docs');
    await button('Preload test document').click();
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    await page.waitForFunction(async()=>{
      await activeEditor.requestContext();
      return activeEditor.readFile().officeExcerpt?.includes('Changed since preload');
    });
    assert.equal(await page.locator('.office-opening').count(),0);
    assert.deepEqual(errors,[]);
    console.log('Home preloaded editor tools, retained navigation, and opened the correct saved revision.',{fullOpenMs,recentFullOpenMs});
  } finally {await page.close();}

  const saver=await browser.newPage();
  try {
    await saver.addInitScript(()=>Object.defineProperty(navigator,'connection',{configurable:true,value:{saveData:true}}));
    await saver.goto(url);
    await saver.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>setTimeout(resolve,1400))));
    assert.equal(await saver.locator('.office-idle-engine,script[src*="vendor/charts/"]').count(),0);
    assert.equal(await saver.evaluate(()=>performance.getEntriesByType('resource').some(r=>new URL(r.name).pathname.endsWith('.wasm'))),false);
    await saver.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    await saver.getByRole('button',{name:'Operating plan',exact:true}).evaluate(el=>{
      window.coldStart=performance.now();
      el.click();
    });
    await saver.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    await saver.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor();
    const coldMs=await saver.frameLocator('.office-frame').locator('#qtcanvas').evaluate(canvas=>{
      if (canvas.ownerDocument.activeElement!==canvas) throw Error('Cold editor did not focus the native canvas');
      return Math.round(parent.performance.now()-parent.coldStart);
    });
    await saver.keyboard.type('Cold first edit ');
    await saver.getByRole('button',{name:'Save',exact:true}).click();
    await saver.waitForFunction(()=>files.some(file=>file.name==='Operating plan' && file.officeExcerpt?.includes('Cold first edit')));
    console.log('Data Saver skipped all speculative work. Cold click to verified editable canvas:',coldMs,'ms.');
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
