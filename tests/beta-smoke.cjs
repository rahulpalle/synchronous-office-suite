// Run with Playwright installed and a Chromium browser available.
const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { chromium } = require('playwright');

async function verifyWorkspace(browser, url, width, signIn) {
  const context = await browser.newContext({ viewport: { width, height: 850 } });
  try {
    await context.route('https://**/*', route => route.abort());
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    if(signIn)await signIn(page);else await page.goto(url);
    const button = (name, parent = page) => parent.getByRole('button', { name, exact: true });
    const editor = page.locator('#editor');
    const navigate = name => page.locator('#nav').getByRole('button', { name, exact: true }).click();

    const toggle=page.locator('#sidebar-toggle');
    assert.equal(await toggle.getAttribute('aria-expanded'),String(width>760));
    async function checkSidebar(expanded){
      const layout=await page.evaluate(()=>{
        const box=selector=>document.querySelector(selector).getBoundingClientRect();
        const center=selector=>{const b=box(selector);return b.top+b.height/2;};
        const wordmark=document.createRange();wordmark.selectNodeContents(document.querySelector('#brand'));
        return {
          brand:wordmark.getBoundingClientRect().left,icon:box('#new svg').left,
          navIcons:Array.from(document.querySelectorAll('#nav button svg'),i=>i.getBoundingClientRect().left),
          centerlines:['#sidebar-toggle','#search-toggle','#settings','#assistant'].map(center),
          brandCenter:center('#brand')
        };
      });
      assert.ok(layout.navIcons.every(left=>Math.abs(left-layout.icon)<=1),'Sidebar icons should share a left edge');
      const centers=expanded?[...layout.centerlines,layout.brandCenter]:layout.centerlines;
      assert.ok(Math.max(...centers)-Math.min(...centers)<=1,'Header controls should share a centerline: '+centers);
      if(expanded)assert.ok(Math.abs(layout.brand-layout.icon)<=1,'Wordmark and sidebar icons should share a left edge: '+[layout.brand,layout.icon]);
    }
    await checkSidebar(width>760);
    // Sample the rail itself. A changing opacity alone still leaves the workspace jumping.
    const railMotion = await toggle.evaluate(async toggle => {
      const rail = document.querySelector('.sidebar');
      const samples = [rail.getBoundingClientRect().width];
      const mainLeft = document.querySelector('main').getBoundingClientRect().left;
      toggle.click();
      const start = performance.now();
      while (performance.now() - start < 300) {
        await new Promise(requestAnimationFrame);
        samples.push(rail.getBoundingClientRect().width);
      }
      return {samples, shift:document.querySelector('main').getBoundingClientRect().left-mainLeft};
    });
    const first=railMotion.samples[0], last=railMotion.samples.at(-1);
    assert.ok(railMotion.samples.some(n=>n>Math.min(first,last)+1 && n<Math.max(first,last)-1),'Sidebar slides between its two widths');
    assert.ok(Math.abs(railMotion.shift-(last-first))<=1,'The workspace moves with the left sidebar');
    await checkSidebar(width<=760);
    await page.emulateMedia({reducedMotion:'reduce'});
    if(width<=760) {
      await page.keyboard.press('Escape');
      assert.equal(await toggle.getAttribute('aria-expanded'),'false');
      await toggle.click();
      await page.locator('#assistant').click();
      assert.equal(await toggle.getAttribute('aria-expanded'),String(width>560));
      await page.keyboard.press('Escape');
      assert.equal(await toggle.getAttribute('aria-expanded'),'true');
      await toggle.click();
    } else await toggle.click();
    assert.equal(await toggle.getAttribute('aria-expanded'),String(width>760));
    assert.equal(await page.locator('.sidebar').evaluate(el=>getComputedStyle(el).transitionDuration),'0s');
    await page.emulateMedia({reducedMotion:'no-preference'});
    const pages = await page.locator('#nav button[data-view]').evaluateAll(nodes => nodes.map(node => node.title));
    for (const name of pages) {
      await navigate(name);
      assert.equal(await page.locator('#crumb').innerText(), name);
      assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true, name);
      const unnamed = await page.getByRole('button',{name:'',exact:true})
        .evaluateAll(buttons=>buttons.map(button=>button.outerHTML.slice(0,180)));
      assert.deepEqual(unnamed,[],name+' has a button without an accessible name');
      const appearance=await page.evaluate(()=>{
        const root=getComputedStyle(document.documentElement);
        const inconsistent=[...document.querySelectorAll('button,input,textarea,select')].filter(el=>
          el.getClientRects().length && !getComputedStyle(el).fontFamily.includes('Inter'));
        return {background:root.backgroundColor,controls:inconsistent.map(el=>el.ariaLabel || el.title || el.tagName)};
      });
      assert.deepEqual(appearance,{background:'rgb(0, 0, 0)',controls:[]},name+' workspace theme');
    }

    assert.equal(await page.locator('.home-panel').count(),16);
    await navigate('Plugins');
    const marks = await page.evaluate(async () => {
      if(pluginApps.length < 500) throw Error('Incomplete plugin directory');
      const icons = pluginApps.map(pluginIcon);
      if(icons.some(icon=>!icon.querySelector('img, svg') || icon.textContent.trim()))throw Error('Missing plugin artwork');
      return Promise.all(icons.flatMap(icon=>[...icon.querySelectorAll('img')]).map(async img => {
      img.loading = 'eager';
      await img.decode();
      if (!img.naturalWidth || !img.src.startsWith('data:image/')) throw Error('Missing local plugin logo');
      return img.src;
      }));
    });
    assert(marks.length >= 87, 'Existing branded logos remain available');
    await page.getByRole('searchbox',{name:'Search apps'}).fill('Figma');
    await page.locator('.plugin-entry').filter({has:page.getByText('Figma',{exact:true})}).click();
    await button('Add Figma to workspace').click();
    await button('Figma options').click();
    await button('Remove from workspace').waitFor();
    await page.keyboard.press('Escape');

    const record = page.locator('#file-action-dialog');
    async function assertCreateRow(search,create) {
      const searchBox=await page.getByRole('searchbox',{name:search,exact:true}).boundingBox();
      const createBox=await button(create).boundingBox();
      assert.ok(searchBox && createBox,create+' and search are visible');
      assert.ok(Math.abs(searchBox.y+searchBox.height/2-createBox.y-createBox.height/2)<3,create+' shares the search row');
    }
    await navigate('Messages');
    await assertCreateRow('Search messages','New message');
    await button('New message').click();
    assert.equal(await page.getByRole('textbox',{name:'To',exact:true}).evaluate(input=>input===document.activeElement),true);
    await navigate('Meetings');
    await assertCreateRow('Search meetings','New meeting');
    await button('Schedule meeting').click();
    await record.getByLabel('Title',{exact:true}).fill('Pilot review');
    await record.getByLabel('Start',{exact:true}).fill('2031-09-18T11:00');
    await record.getByLabel('Notes',{exact:true}).fill('Review the export.');
    await button('Save',record).click();
    await record.waitFor({state:'hidden'});
    await navigate('Scheduled');
    await page.getByRole('button',{name:/Pilot review/}).click();
    assert.match(await record.getByRole('link',{name:'Start as host'}).getAttribute('href'),/\/call\.html#[a-f0-9-]{36}~[a-f0-9-]{36}$/i);
    await button('Draft follow-up',record).click();
    await record.getByLabel('To',{exact:true}).fill('pilot@example.test');
    await button('Save',record).click();
    for (const view of ['Drafts','Email']) {
      await navigate(view);
      await page.getByRole('searchbox',{name:'Search drafts'}).fill('Pilot review');
      await page.getByRole('button',{name:/Follow-up · Pilot review/}).click();
      assert.match(await record.getByLabel('Message',{exact:true}).inputValue(),/Review the export/);
      await button('Close draft',record).click();
    }

    for (const [view,type] of [['Project','project'],['Folders','folder']]) {
      await navigate(view);
      await button('New '+type).click();
      await page.getByRole('textbox',{name:'File name',exact:true}).fill('Pilot '+type);
      await button('Save',editor).click();
      await navigate(view);
      await button('Pilot '+type).click();
      await page.getByRole('button',{name:/Back to Home/}).waitFor();
    }
    await navigate('Notes');
    await button('Actions for Team sync notes').click();
    await button('Move to folder',page.locator('#file-menu')).click();
    await record.locator('select').selectOption({label:'Pilot folder'});
    await button('Move',record).click();
    await navigate('Folders'); await button('Pilot folder').click();
    await button('Team sync notes').click();
    await editor.getByLabel('Content',{exact:true}).fill('Launch checklist');
    await button('Checklist item',editor).click();
    await button('Save',editor).click();
    await button('Back to files').click();
    await navigate('Recent'); await button('Team sync notes').waitFor();
    await button('Actions for Team sync notes').click();
    await button('Add to Starred',page.locator('#file-menu')).click();
    await navigate('Starred'); await button('Team sync notes').waitFor();
    await navigate('Chats'); await button('New chat').click(); await button('Workspace chat').click();
    await editor.getByLabel('Message',{exact:true}).fill('Ship the revised presentation');
    await button('Post message',editor).click();
    await button('Back to files').click();
    await button('Untitled chat').click();
    assert.match(await editor.locator('.chat-messages').innerText(),/revised presentation/);
    await button('Back to files').click();
    if(!signIn){
    await navigate('Docs');
    await button('Actions for Operating plan').click();
    assert.equal(await button('Open lightweight editor',page.locator('#file-menu')).count(),0);
    await button('Open file',page.locator('#file-menu')).click();
    await page.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    await button('Back to files').click();
    }

    await navigate('Notes');
    await button('Actions for Team sync notes').click();
    await button('Move to Trash', page.locator('#file-menu')).click();
    await navigate('Trash');
    await button('Actions for Team sync notes').click();
    await button('Restore', page.locator('#file-menu')).click();
    await navigate('Notes');
    assert.equal(await button('Team sync notes').count(), 1);

    await navigate('Forms');
    await button('New form').click();
    await editor.getByRole('textbox', { name: 'Question', exact: true }).fill('What changed?');
    await button('Add question').click();
    const second = editor.locator('.form-question').nth(1);
    await second.getByLabel('Question',{exact:true}).fill('Departments');
    await second.getByLabel('Answer type').selectOption('checkbox');
    await second.getByLabel('Choices (one per line)').fill('Design\nOperations');
    await second.getByLabel('Required').check();
    await button('Preview questions').click();
    await editor.getByPlaceholder('Your answer').fill('Review flow');
    await button(signIn?'Save response':'Save local response').click();
    await editor.getByRole('alert').filter({hasText:'Answer this required question.'}).waitFor();
    assert.equal(await editor.getByLabel('Operations',{exact:true}).isVisible(),true);
    await editor.getByLabel('Operations',{exact:true}).check();
    assert.equal(await editor.getByText('Answer this required question.',{exact:true}).isVisible(),false);
    await editor.getByLabel('Design',{exact:true}).check();
    await button(signIn?'Save response':'Save local response').click();
    if(signIn)await page.evaluate(()=>betaFlush());
    await page.reload();
    await navigate('Forms');
    await button('Untitled form').click();
    await button('Responses', editor).click();
    await editor.locator('.form-detail summary').click();
    assert.match(await editor.locator('.form-detail').innerText(), /Review flow/);
    assert.match(await editor.locator('.form-detail').innerText(),/Design, Operations/);
    const csv = page.waitForEvent('download');
    await button('Download responses as CSV').click();
    assert.match((await csv).suggestedFilename(),/responses\.csv$/);
    await button('Scout').click();
    await page.locator('#assistant-document-context').click();
    await page.getByRole('radio',{name:'Read this page only',exact:true}).check();
    const prompt=page.locator('#assistant-prompt');
    await prompt.fill('Summarize this file');
    await prompt.press('Enter');
    await page.locator('#assistant-thread .assistant-assistant').getByText(/Untitled form/i).waitFor();
    await button('Close Scout').click();
    assert.deepEqual(errors, []);
    console.log(width + 'px passed for ' + pages.length + ' routes, file organization, meetings, drafts, chats, forms and assistant context');
  } finally {
    await context.close();
  }
}

async function main() {
  const { createWorkspaceHandler } = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({ apiKey: '', models: [] }));
  await new Promise((resolve, reject) => server.once('error', reject).listen(0, '127.0.0.1', resolve));
  let browser;
  try {
    const url = 'http://127.0.0.1:' + server.address().port;
    browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || undefined });
    for (const width of [1366, 390]) await verifyWorkspace(browser, url, width);
  } finally {
    if (browser) await browser.close();
    server.close();
  }
}

module.exports={verifyWorkspace};
if(require.main===module)main().catch(error => { console.error(error); process.exitCode = 1; });
