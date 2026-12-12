const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

async function verify(browser, base, width) {
  const context = await browser.newContext({viewport:{width,height:820},hasTouch:width<760,reducedMotion:'reduce'});
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror',error=>errors.push(error.message));
  page.setDefaultTimeout(8000);
  const search = page.getByRole('dialog',{name:'Search workspace',exact:true});
  const input = search.getByRole('searchbox');
  const trigger = page.locator('#search-toggle');
  const note = search.getByRole('button',{name:'Team sync notes Note',exact:true});
  const waitHidden = () => search.waitFor({state:'hidden'});
  const waitRoute = (key,value) => page.waitForURL(url=>url.searchParams.get(key)===value);
  const focused = loc => loc.evaluate(el=>el===el.ownerDocument.activeElement);
  const scrollY = () => page.evaluate(()=>window.scrollY);
  const visit = async params => {
    await page.goto(base+'?'+new URLSearchParams(params),{waitUntil:'domcontentloaded'});
    await page.locator('#nav [data-view="Home"]').waitFor({state:'attached'});
  };
  async function checkOverlay(label,opener,origin) {
    const before = page.url();
    const y = await scrollY();
    const historyCount = await page.evaluate(()=>history.length);
    await opener();
    await search.waitFor();
    assert.ok(await focused(input),label+' focuses the workspace search field');
    await input.fill('objectives, owners');
    await search.getByRole('button',{name:'Operating plan Doc',exact:true}).waitFor();
    await input.fill('no matches zzxxyy');
    await search.getByText('No matching workspace items.').waitFor();
    await input.fill('Team sync notes');
    await input.press('ArrowDown');
    assert.ok(await focused(note),label+' allows keyboard selection');
    await page.keyboard.press('Escape');
    await waitHidden();
    assert.equal(page.url(),before,label+' preserves URL');
    assert.equal(await page.evaluate(()=>history.length),historyCount,label+' preserves browser history');
    assert.equal(await scrollY(),y,label+' preserves scroll position');
    assert.ok(await focused(origin),label+' restores keyboard focus');
  }
  const slash = () => page.keyboard.press('/');
  try {
    await visit({});
    const views = await page.locator('#nav [data-view]').evaluateAll(nodes=>nodes.map(n=>n.dataset.view));
    assert.ok(views.length>=20);
    for (const view of views) {
      await page.locator('#nav [data-view]').filter({has:page.getByText(view,{exact:true})}).click();
      await waitRoute('view',view==='Home'?null:view);
      const origin=page.locator('#settings');
      await checkOverlay(view+' icon',()=>trigger.click(),trigger);
      await origin.focus();
      await checkOverlay(view+' slash',slash,origin);
    }

    await visit({view:'Plugins'});
    const catalog = page.locator('#plugin-search');
    await catalog.fill('Gmail');
    await catalog.press('/');
    assert.equal(await catalog.inputValue(),'Gmail/');
    await catalog.fill('Gmail');
    await checkOverlay('Filtered catalog',()=>trigger.click(),trigger);
    assert.equal(await catalog.inputValue(),'Gmail');
    await page.locator('.plugin-entry').first().click(); await waitRoute('plugin','Gmail');
    await checkOverlay('Gmail details',()=>trigger.click(),trigger);
    const title = page.locator('#plugin-detail-title');
    await title.focus(); await page.evaluate(()=>window.scrollTo(0,180));
    assert.ok(await scrollY()>0,'Plugin detail is scrolled');
    await checkOverlay('Scrolled Gmail details',slash,title);
    await slash(); await input.fill('Team sync notes'); await input.press('Enter'); await waitRoute('file','sample-6');
    await page.goBack(); await waitRoute('plugin','Gmail'); await waitHidden();
    await page.goBack(); await waitRoute('view','Plugins');
    assert.equal(await catalog.inputValue(),'Gmail');

    await visit({folder:'sample-0'});
    await page.getByRole('button',{name:'Weekly metrics',exact:true}).waitFor();
    await checkOverlay('Folder',()=>trigger.click(),trigger);
    await visit({view:'Sheets'});
    const library=page.getByRole('searchbox',{name:'Search sheets',exact:true});
    await library.fill('Weekly');
    await trigger.click(); await input.fill('Gmail');
    const gmail=search.getByRole('button',{name:'Gmail Plugin',exact:true});
    await gmail.click(); await waitRoute('plugin','Gmail'); await page.goBack(); await waitRoute('view','Sheets');
    assert.equal(await library.inputValue(),'Weekly');

    const editorTypes = ['Doc','Slide','Sheet','Drawing','Chart','Chat','Form','Folder','Project'];
    for (const type of editorTypes) {
      await visit({new:type});
      await page.locator('#active-file-form').waitFor({state:'attached'});
      await checkOverlay(type+' editor',()=>trigger.click(),trigger);
      const back = page.getByRole('button',{name:'Back to files',exact:true});
      await back.focus(); await checkOverlay(type+' editor shortcut',slash,back);
      if (width>=1000 && ['Doc','Slide','Sheet','Drawing'].includes(type)) {
        await page.locator('iframe.office-frame:not([inert])').waitFor({timeout:90000});
        const ribbon = page.frameLocator('iframe.office-frame').getByRole('tab').first();
        await ribbon.focus(); await checkOverlay(type+' ribbon shortcut',slash,ribbon);
      }
    }

    await visit({file:'sample-6'});
    const editor=page.getByLabel('Content',{exact:true});
    const autosave=page.getByRole('switch',{name:'Autosave',exact:true});
    if(await autosave.getAttribute('aria-checked')==='true')await autosave.click();
    await editor.fill('Keep my unsaved note'); await editor.press('End'); await editor.press('/');
    assert.equal(await editor.inputValue(),'Keep my unsaved note/');
    await checkOverlay('Unsaved note',()=>trigger.click(),trigger);
    assert.equal(await editor.inputValue(),'Keep my unsaved note/');
    await trigger.click(); await input.fill('Weekly Review');
    await search.getByRole('button',{name:'Weekly Review Folder',exact:true}).click();
    await page.getByRole('button',{name:'Cancel',exact:true}).click();
    assert.equal(await editor.inputValue(),'Keep my unsaved note/');

    await page.locator('#assistant').click(); await waitRoute('chat','new');
    const chatUrl = page.url();
    const chatOrigin=page.locator('#assistant-new');
    await chatOrigin.focus(); await checkOverlay('Scout over editor',slash,chatOrigin);
    if (width<=1000) {
      await page.locator('#assistant-history-toggle').click();
      const scoutSearch=page.locator('#assistant-history-search');
      assert.equal(await scoutSearch.isVisible(),false);
      await page.locator('#assistant-history-find').click();
      await scoutSearch.waitFor({state:'visible'});
      assert.equal(await scoutSearch.getAttribute('placeholder'),'Search');
    }
    assert.equal(page.url(),chatUrl);
    assert.equal(await editor.inputValue(),'Keep my unsaved note/');
    assert.deepEqual(errors,[]);
    console.log(width+'px: both search entry points and Escape passed across '+views.length+' sidebar views, plugin details, folder, editor, and Scout.');
  } finally {
    await context.close();
  }
}

(async()=>{
  let server,browser;
  try {
    let base=process.env.WORKSPACE_SEARCH_URL;
    if (!base) {
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({models:[],apiKey:'',anthropicKey:''}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      base='http://127.0.0.1:'+server.address().port+'/';
    }
    const useWebkit=process.env.SEARCH_BROWSER==='webkit';
    browser=await (useWebkit?webkit:chromium).launch(useWebkit?{}:{executablePath:process.env.CHROME_PATH || undefined});
    for (const width of [1366,390]) await verify(browser,base,width);
  } finally {
    await browser?.close();
    server?.closeAllConnections();server?.close();
  }
})().catch(error=>{console.error(error);process.exitCode=1;});
