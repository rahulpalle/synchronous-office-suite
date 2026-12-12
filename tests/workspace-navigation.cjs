const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function verifyScoutLayout(browser,base) {
  const page=await browser.newPage({viewport:{width:900,height:800},reducedMotion:'reduce'});
  const main=page.locator('main'),scout=page.locator('#assistant-panel');
  try {
    await page.goto(base);
    const full=await main.boundingBox();
    await page.locator('#assistant').click();
    const docked=await main.boundingBox(),panel=await scout.boundingBox();
    assert.ok(Math.abs(docked.x+docked.width-panel.x)<1);
    assert.ok(Math.abs(full.width-docked.width-panel.width)<1);
    const add=await page.locator('#assistant-add-icon').boundingBox();
    const send=await page.locator('#assistant-send').boundingBox();
    assert.ok(Math.abs(add.y+add.height/2-send.y-send.height/2)<1,'Composer controls should share a row');
    await page.locator('#assistant-close').click();
    assert.equal((await main.boundingBox()).width,full.width);

    await page.setViewportSize({width:700,height:800});
    const nav=page.locator('.sidebar'),toggle=page.locator('#sidebar-toggle');
    await toggle.click();
    await page.locator('#nav button[data-view="Slides"]').click();
    assert.equal(await toggle.getAttribute('aria-expanded'),'true');
    await page.locator('#assistant').click();
    for(const width of [700,390,320]){
      await page.setViewportSize({width,height:800});
      const left=await nav.boundingBox(),center=await main.boundingBox(),chat=await scout.boundingBox();
      assert.ok(Math.abs(left.x+left.width-center.x)<1);
      assert.ok(Math.abs(left.y+left.height-chat.y)<1);
      assert.ok(Math.abs(center.y+center.height-chat.y)<1);
      assert.equal(chat.width,width);
      assert.equal(await main.evaluate(el=>el.scrollWidth-el.clientWidth),0);
    }
    await page.locator('#assistant-prompt').press('Escape');
    assert.equal(await toggle.getAttribute('aria-expanded'),'true');
    await toggle.click();
    await page.locator('#nav button[data-view="Home"]').click();
    await page.setViewportSize({width:390,height:800});
    const tall=await main.boundingBox();
    await page.locator('#assistant').click();
    const stacked=await main.boundingBox(),below=await scout.boundingBox();
    assert.equal(stacked.width,tall.width);
    assert.ok(Math.abs(stacked.y+stacked.height-below.y)<1);
    await main.evaluate(el=>el.scrollTop=160);
    await page.locator('#assistant-prompt').press('Escape');
    assert.equal((await main.boundingBox()).height,tall.height);
    assert.equal(await main.evaluate(el=>el.scrollTop),160);
  } finally {await page.close();}
}

async function verify(browser, base) {
  const context=await browser.newContext({viewport:{width:1100,height:760}});
  const page=await context.newPage();
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  const nav=name=>page.locator('#nav').getByRole('button',{name,exact:true}).click();
  const button=name=>page.getByRole('button',{name,exact:true});
  const param=name=>new URL(page.url()).searchParams.get(name);
  const route=(name,value)=>page.waitForURL(url=>url.searchParams.get(name)===value);
  const visible=loc=>loc.waitFor({state:'visible'});
  try {
    await page.goto(base);
    await nav('Docs');await route('view','Docs');
    await nav('Sheets');await route('view','Sheets');
    await page.goBack();await visible(button('Operating plan'));
    await page.goForward();await visible(button('Weekly metrics'));
    await page.reload();await visible(button('Weekly metrics'));

    await nav('Plugins');
    await page.locator('#plugin-search').fill('Google Drive');
    await page.locator('.plugin-entry').first().click();
    await route('plugin','Google Drive');
    const direct=await context.newPage();await direct.goto(page.url());
    assert.equal(await direct.locator('#plugin-detail-title').innerText(),'Google Drive');
    await direct.close();
    await page.goBack();await visible(page.locator('#plugin-search'));
    assert.equal(await page.locator('#plugin-search').inputValue(),'Google Drive');
    await page.goForward();await visible(page.locator('#plugin-detail-title'));
    await page.reload();await visible(page.locator('#plugin-detail-title'));

    await nav('Folders');await button('Weekly Review').click();await route('folder','sample-0');
    await page.reload();await visible(button('Weekly metrics'));
    assert.match(await page.locator('#crumb').innerText(),/Weekly Review/);

    await nav('Notes');await button('Team sync notes').click();await route('file','sample-6');
    await page.reload();await visible(page.getByRole('textbox',{name:'File name',exact:true}));
    assert.equal(await page.getByRole('textbox',{name:'File name',exact:true}).inputValue(),'Team sync notes');
    const autosave=page.getByRole('switch',{name:'Autosave',exact:true});
    if(await autosave.getAttribute('aria-checked')==='true')await autosave.click();
    const content=page.getByLabel('Content',{exact:true});
    const saved=await content.inputValue();
    await content.fill('Unsaved navigation test');
    await page.goBack();await button('Cancel').click();await route('file','sample-6');
    assert.equal(await content.inputValue(),'Unsaved navigation test');
    await page.goBack();await button('Discard').click();await route('view','Notes');
    await visible(button('Team sync notes'));
    await page.goForward();await visible(content);assert.equal(await content.inputValue(),saved);
    await autosave.click();await content.fill('Saved while navigating back');
    await page.goBack();await visible(button('Team sync notes'));
    await page.goForward();await visible(content);assert.equal(await content.inputValue(),'Saved while navigating back');

    await nav('Forms');await button('New form').click();await route('new','Form');
    await page.getByLabel('File name',{exact:true}).fill('Navigation form');
    await button('Save').click();await page.waitForURL(u=>u.searchParams.has('file'));
    const formUrl=page.url();await page.goBack();await visible(button('Navigation form'));
    await page.goForward();assert.equal(page.url(),formUrl);await visible(page.getByLabel('File name',{exact:true}));

    await nav('Home');await page.locator('#assistant').click();await route('chat','new');
    await page.locator('#assistant-prompt').fill('build me a mock financial dashboard');
    await page.locator('#assistant-send').click();
    await visible(button('Open Mock Financial Dashboard'));const chat=param('chat');assert.ok(chat && chat!=='new');
    await nav('Notes');await button('Team sync notes').click();await route('file','sample-6');
    const combined=page.url();await page.reload();
    await visible(content);await visible(button('Open Mock Financial Dashboard'));
    assert.equal(page.url(),combined);
    assert.equal(await page.locator('#assistant-tabs [role=tab]').count(),1);
    await page.locator('#assistant-close').click();await route('chat',null);await visible(content);
    await page.goBack();await visible(button('Open Mock Financial Dashboard'));assert.equal(param('file'),'sample-6');
    await page.goForward();await page.locator('#assistant-panel[inert]').waitFor({state:'attached'});

    await nav('Plugins');await page.locator('#plugin-search').fill('');
    const entry=page.locator('.plugin-entry').filter({has:page.getByText('Canva',{exact:true})}).first();
    await entry.hover();
    await page.waitForFunction(()=>window.scrollY>150);
    const scroll=await page.evaluate(()=>window.scrollY);
    await entry.click();await route('plugin','Canva');await page.goBack();await visible(page.locator('#plugin-search'));
    await page.waitForFunction(y=>Math.abs(window.scrollY-y)<4,scroll);
    await page.goto(base+'#docs');await visible(button('Operating plan'));await route('view','Docs');
    await page.goto(base+'?file=missing-navigation-fixture');await visible(page.getByText('This item is unavailable in this workspace.'));
    assert.deepEqual(errors,[]);
  } finally {await context.close();}
}

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({models:[],apiKey:'',anthropicKey:''}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const base='http://127.0.0.1:'+server.address().port+'/';
    await verifyScoutLayout(browser,base);
    await verify(browser,base);
    console.log('Passed workspace navigation, direct links, scroll, Scout, and unsaved-edit checks');
  } finally {await browser?.close();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
