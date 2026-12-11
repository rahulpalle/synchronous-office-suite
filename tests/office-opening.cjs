// Exercise direct entry into the native editor with a delayed download and a prepared blank document.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

async function verifyOpening(browser,url) {
  const page=await browser.newPage();
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  const button=name=>page.getByRole('button',{name,exact:true});
  let release;
  const engineGate=new Promise(resolve=>{release=resolve;});
  await page.route(/\/office\/runtime\/soffice(?:\.[a-f0-9]+)?\.js(?:\?|$)/,async route=>{
    await engineGate;
    if (!page.isClosed()) await route.continue().catch(()=>{});
  });
  try {
    await page.goto(url,{waitUntil:'domcontentloaded'});
    await page.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    const ready=page.locator('.office-frame:not([data-opening])');
    const frame=page.frameLocator('.office-frame');
    await button('New doc').click();
    await page.locator('.office-frame[data-opening]').waitFor({state:'attached'});
    assert.equal(await page.locator('.office-opening, .opening-full').count(),0);
    assert.equal(await button('Save').isEnabled(),false);
    release();
    await ready.waitFor({timeout:90000});
    await frame.getByRole('tab',{name:'Home',exact:true}).waitFor();
    assert.equal(await frame.locator('#qtcanvas').evaluate(c=>c===c.ownerDocument.activeElement),true);
    await page.keyboard.type('Typed directly in Writer');
    await button('Save').click();
    await page.waitForFunction(()=>files.some(f=>f.officeExcerpt?.includes('Typed directly in Writer')));
    await button('Back to files').click();

    // Prepare a real blank Writer in response to pointer or keyboard intent.
    // Its unsaved model is handed to a fresh file identity only on click.
    const add=button('New doc');
    await add.focus();
    await page.waitForFunction(()=>preparedOfficeEngine({type:'Doc',blank:true})?.snapshot?.blank===true,null,{timeout:90000});
    const count=await page.evaluate(()=>files.length);
    await page.evaluate(()=>{preparedOfficeEngine({type:'Doc',blank:true}).frame.contentWindow.blankMarker=true;});
    await add.evaluate(el=>el.addEventListener('click',()=>{
      const start=performance.now();
      document.addEventListener('click',()=>{
        window.blankOpenMs=document.querySelector('.office-frame:not([data-opening])') && performance.now()-start;
      },{once:true});
    },{capture:true,once:true}));
    await add.click();
    const blankOpenMs=await page.evaluate(()=>window.blankOpenMs);
    assert.equal(typeof blankOpenMs,'number');
    assert.equal(await ready.evaluate(el=>el.contentWindow.blankMarker),true);
    assert.equal(await page.locator('.office-opening').count(),0);
    await page.keyboard.type('Separate blank document');
    await button('Save').click();
    await page.waitForFunction(()=>files.some(f=>f.officeExcerpt?.includes('Separate blank document')));
    assert.equal(await page.evaluate(()=>files.length),count+1);
    assert.deepEqual(errors,[]);
    console.log('Cold and preloaded documents opened directly in Writer. First keystrokes saved to separate files.',{blankOpenMs});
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
