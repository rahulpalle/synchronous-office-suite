// Exercise real first keystrokes while the native Office engine is still downloading.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

async function verifyOpening(browser,url) {
  const page=await browser.newPage();
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  const button=name=>page.getByRole('button',{name,exact:true});
  const opening=page.locator('.office-opening:visible');
  let release;
  const engineGate=new Promise(resolve=>{release=resolve;});
  await page.route(/\/office\/runtime\/soffice(?:\.[a-f0-9]+)?\.js(?:\?|$)/,async route=>{
    await engineGate;
    if (!page.isClosed()) await route.continue().catch(()=>{});
  });
  try {
    await page.goto(url,{waitUntil:'domcontentloaded'});
    await page.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    await page.evaluate(()=>{
      applyAutosave(true);
      document.addEventListener('click',()=>{window.lastFileClick=performance.now();},true);
      document.addEventListener('focusin',event=>{
        if (event.target.closest('.office-opening-body')) window.timeToFocus=performance.now()-window.lastFileClick;
      });
    });
    await button('New doc').click();
    const doc=opening.getByRole('textbox',{name:'Document content'});
    await doc.waitFor();
    await page.keyboard.type('Typed before Office loaded');
    assert.equal(await doc.innerText(),'Typed before Office loaded');
    const newMs=await page.evaluate(()=>window.timeToFocus);
    await button('Back to files').click();
    const saved=button('Untitled doc');
    await saved.click();
    assert.equal(await doc.innerText(),'Typed before Office loaded');
    const reopenMs=await page.evaluate(()=>window.timeToFocus);
    await doc.press('End');
    await page.keyboard.type(' and after reopening');
    await button('Save').click();
    await page.waitForFunction(()=>/after reopening/.test(files.find(f=>f.name==='Untitled doc')?.officeExcerpt));
    await button('Back to files').click();
    await page.reload({waitUntil:'domcontentloaded'});
    await page.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    await saved.click();
    assert.match(await doc.innerText(),/and after reopening/);
    await button('Back to files').click();

    for (const [type,library,control] of [['Sheet','Sheets','.sheet-grid input'],['Slide','Slides','[aria-label="Slide title"]'],['Drawing','Drawings','svg']]) {
      await page.locator('#nav').getByRole('button',{name:library,exact:true}).click();
      await button('New '+type.toLowerCase()).click();
      const target=opening.locator(control).first();
      await target.waitFor();
      if (type==='Drawing') {
        const canvas=opening.getByRole('group',{name:'Drawing canvas'}).locator('svg');
        const box=await canvas.boundingBox();
        await page.mouse.move(box.x+24,box.y+24);await page.mouse.down();
        await page.mouse.move(box.x+60,box.y+60,{steps:5});await page.mouse.up();
      } else await target.fill('Immediate '+type);
      await button('Save').click();
      await page.waitForFunction(type=>files.some(f=>f.name==='Untitled '+type.toLowerCase() && f.officeBlob),type);
      await button('Back to files').click();
      await button('Untitled '+type.toLowerCase()).click();
      await target.waitFor();
      if (type==='Drawing') assert.ok(await page.evaluate(()=>activeEditor.readFile().content.length));
      else assert.equal(await target.inputValue(),'Immediate '+type);
      await button('Back to files').click();
    }
    // A protected native package must retain its original editor's access checks.
    assert.equal(await page.evaluate(async()=>{
      const f={...create('Doc','Restricted','Original'),officeExtension:'docx'};
      const pkg=await editableOfficePackage(wordPackage(f));
      pkg.saveXml('word/settings.xml',new DOMParser().parseFromString('<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>','application/xml'));
      return Boolean(await openingPackageContent(f,pkg.blob(),document.createElement('div')));
    }),false);
    const fixtures=await page.evaluate(async()=>{
      const files=[];
      for (const [type,content] of [['Doc','Original document'],['Sheet',[['Original cell']]],['Slide',[['Original slide','Body']]]]) {
        const f=create(type,'Imported '+type,content),extension=officeDefaults[type];
        const blob=nativeExport[type][3](f);
        files.push({type,extension,bytes:Array.from(new Uint8Array(await blob.arrayBuffer()))});
      }
      return files;
    });
    for (const fixture of fixtures) {
      const {type,extension,bytes}=fixture;
      await page.locator('#nav').getByRole('button',{name:({Doc:'Docs',Sheet:'Sheets',Slide:'Slides'})[type],exact:true}).click();
      const picker=page.waitForEvent('filechooser');
      await button('Import '+extension.toUpperCase()).click();
      await (await picker).setFiles({name:'Imported '+type+'.'+extension,mimeType:'application/octet-stream',buffer:Buffer.from(bytes)});
      const field=opening.getByRole('textbox',{name:({Doc:'Document text',Slide:'Slide text',Sheet:'A1'})[type],exact:true}).first();
      await field.fill('Revised '+type);
      await button('Back to files').click();
      await button('Imported '+type).click();
      assert.equal(type==='Sheet'?await field.inputValue():await field.textContent(),'Revised '+type);
      if (type!=='Slide') await button('Back to files').click();
    }
    // Keep typing across native readiness. Switch explicitly, then inspect the exact file in Impress.
    const last=opening.getByRole('textbox',{name:'Slide text'}).first();
    await last.fill('Edited through handoff');
    release();
    await page.waitForFunction(()=>document.querySelector('.office-frame')?.contentDocument?.querySelector('#ribbon [role="tab"]'),null,{timeout:90000});
    assert.equal(await last.textContent(),'Edited through handoff');
    await button('Open full editor').click();
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    assert.match(await page.evaluate(async()=>{await activeEditor.requestContext();return activeEditor.readFile().officeExcerpt;}),/Edited through handoff/);
    const supportsWarm=await page.evaluate(()=>Boolean(document.body.moveBefore));
    if (supportsWarm) {
      await page.locator('.office-frame').evaluate(frame=>{frame.contentWindow.sessionMarker='same editable session';});
      await button('Back to files').click();
      await button('Imported Slide').click();
      assert.equal(await page.locator('.office-frame:not([data-opening])').evaluate(frame=>frame.contentWindow.sessionMarker),'same editable session');
      await button('Back to files').click();
      await page.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
      await saved.click();
      assert.match(await doc.innerText(),/and after reopening/);
      assert.equal(await page.locator('.office-frame').evaluate(frame=>frame.contentWindow.sessionMarker),undefined);
    }
    assert.deepEqual(errors,[]);
    console.log('Early typing, save, reload, package edits and full-editor handoff passed.',{newMs,reopenMs});
  } finally {release();await page.close();}
}

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((ok,fail)=>server.once('error',fail).listen(0,'127.0.0.1',ok));
  let browser;
  try {
    browser=process.env.WEBKIT ? await webkit.launch() : await chromium.launch({executablePath:process.env.CHROME_PATH});
    await verifyOpening(browser,process.env.OFFICE_TEST_URL || 'http://127.0.0.1:'+server.address().port);
  } finally {await browser?.close();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
