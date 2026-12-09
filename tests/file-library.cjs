const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { chromium } = require('playwright');

async function verifyLibrary(browser, url, width) {
  const context = await browser.newContext({ viewport: { width, height: 850 } });
  try {
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    const now = Date.now();
    function file(id, name, type, days, extra = {}) {
      return {id, name, type, content: '', parent: null, updated: now - days * 86400000, ...extra};
    }
    const fixtures = [
      file('a', 'Budget 2', 'Doc', 3, {content: 'approval requested', starred: true}),
      file('b', 'Budget 10', 'Doc', 17, {starred: true}),
      file('c', 'Brief', 'Doc', 0, {parent: 'folder'}),
      file('slide', 'Budget slides', 'Slide', 0, {content: [['Budget', '']] }),
      file('note', 'Budget note', 'Note', 0, {note: {labels: ['Review']}}),
      file('folder', 'Launch folder', 'Folder', 0),
      file('gone', 'Old memo', 'Doc', 25, {trash: {root: 'gone', at: now}})
    ];
    await page.addInitScript(files => {
      if (!localStorage.getItem('synchronous.files')) localStorage.setItem('synchronous.files', JSON.stringify(files));
    }, fixtures);
    await page.goto(url);
    const btn = (name, host = page) => host.getByRole('button', {name, exact: true});
    const nav = name => btn(name, page.locator('#nav')).click();
    const bar = page.getByRole('group', {name: 'Library controls', exact: true});
    const filter = () => btn('Filter files', bar).click();
    const sort = async name => { await btn('Sort files', bar).click(); await btn(name, bar).click(); };
    const names = () => page.locator('#files .file-name, #file-grid .library-card-open').evaluateAll(nodes => nodes.map(node => node.ariaLabel));

    const palette=await page.evaluate(()=>{
      const root=getComputedStyle(document.documentElement);
      const selected=getComputedStyle(document.body,'::selection');
      return [root.accentColor,root.webkitTapHighlightColor,selected.backgroundColor,selected.color];
    });
    assert.deepEqual(palette,['rgb(198, 198, 198)','rgba(255, 255, 255, 0.12)','rgb(85, 85, 85)','rgb(255, 255, 255)']);
    const creationSymbols = new Set();
    for (const [view, kind] of Object.entries({Project:'project',Folders:'folder',Chats:'chat',Docs:'doc',Slides:'slide',Sheets:'sheet',Charts:'chart',Notes:'note',Forms:'form',Drawings:'drawing'})) {
      await nav(view);
      await bar.getByRole('searchbox').waitFor();
      const create=btn('New ' + kind, bar);
      await create.waitFor();
      assert.equal((await create.innerText()).trim(),'');
      const icon = create.locator('.creation-icon');
      assert.equal(await icon.locator('path').count(), 2);
      creationSymbols.add(await icon.locator('path').first().getAttribute('d'));
      await btn('More file actions', bar).click();
      const more=bar.locator('.library-popup:popover-open');
      const menuLabels=await more.getByRole('button').allTextContents();
      assert.ok(menuLabels.every(label=>!/(…|\.\.\.)$/.test(label)));
      if (view==='Project') assert.deepEqual(menuLabels,['Financial planning pack','Import from CSV','Export list','Move to folder','Download']);
      if (view === 'Notes') await btn('Export as text', more).waitFor();
      else {
        await btn('Download', more).click();
        await page.getByRole('textbox',{name:'Find file'}).waitFor();
      }
      await page.keyboard.press('Escape');
      if (view === 'Sheets') {
        if (width <= 760) await btn('More file actions', bar).click();
        await btn('Import CSV', bar).waitFor();
        if (width <= 760) await page.keyboard.press('Escape');
      }
      await btn('Grid view', bar).click();
      assert.equal(await btn('Grid view', bar).getAttribute('aria-pressed'), 'true');
      assert.equal(await btn('Grid view',bar).evaluate(el=>getComputedStyle(el).backgroundColor),'rgb(56, 56, 56)');
      await filter();
      await bar.getByRole('combobox', {name: 'Last updated'}).waitFor();
      const bounds = await page.locator('.library-popup:popover-open').boundingBox();
      assert.ok(bounds.x >= 0 && bounds.x + bounds.width <= width, view + ' filter fits');
      await page.keyboard.press('Escape');
      await sort('Name Z–A');
      await btn('List view', bar).click();
    }
    assert.equal(creationSymbols.size, 10);

    async function loadCsv(menu,action,csv){
      await btn(menu).click();await btn(action).click();
      const dialog=page.locator('#file-action-dialog');
      await dialog.getByLabel('CSV file').setInputFiles({name:'example.csv',mimeType:'text/csv',buffer:Buffer.from(csv)});
      await btn('Import',dialog).click();
      await dialog.waitFor({state:'hidden'});
    }
    await nav('Project');
    const projectsCsv='Project,Task,Status,Assignee,Due date\nImported launch,Prepare agenda,In progress,Alex,2026-12-12';
    for(let i=0;i<2;i++)await loadCsv('More file actions','Import from CSV',projectsCsv);
    await btn('Imported launch').click();
    await btn('Prepare agenda').waitFor();
    assert.equal(await btn('Prepare agenda').count(),1);

    await nav('Messages');
    const historyCsv='Contact,Message,Date,Direction\nalex@example.com,"Hello, Alex",2026-12-02T10:00:00Z,outgoing\nalex@example.com,Hi!,2026-12-02T10:01:00Z,incoming';
    for(let i=0;i<2;i++)await loadCsv('More message actions','Import history from CSV',historyCsv);
    await nav('Project');await nav('Messages');
    await page.locator('.messages-conversation').filter({hasText:'alex@example.com'}).click();
    assert.deepEqual(await page.locator('.messages-bubble p').allTextContents(),['Hello, Alex','Hi!']);
    assert.equal(await page.locator('.messages-bubble.outgoing').count(),1);

    await nav('Docs');
    const search = bar.getByRole('searchbox', {name: 'Search docs'});
    await search.pressSequentially('approval');
    assert.equal(await search.inputValue(), 'approval');
    assert.deepEqual(await names(), ['Budget 2']);
    await search.fill('Budget');
    assert.deepEqual(await names(), ['Budget 2', 'Budget 10']);
    await sort('Name Z–A');
    assert.deepEqual(await names(), ['Budget 10', 'Budget 2']);
    await filter();
    await page.getByLabel('Starred only').check();
    await page.getByRole('combobox', {name: 'Last updated'}).selectOption('7');
    await page.keyboard.press('Escape');
    await btn('Grid view', bar).click();
    assert.deepEqual(await names(), ['Budget 2']);
    await btn('Actions for Budget 2').click();
    await btn('Remove from Starred',page.locator('#file-menu')).click();
    assert.deepEqual(await names(), []);
    assert.equal(await page.locator('#empty').innerText(), 'No matching files.');
    await filter(); await btn('Clear filters').click();
    assert.deepEqual(await names(), ['Budget 10', 'Budget 2']);
    await sort('Oldest first');
    await search.fill('');
    assert.deepEqual(await names(), ['Budget 10', 'Budget 2', 'Brief']);
    await btn('List view', bar).click();
    await page.locator('#sort').click();
    assert.deepEqual(await names(), ['Brief', 'Budget 2', 'Budget 10']);
    await btn('Grid view',bar).click();
    await nav('Slides');
    assert.equal(await btn('List view',bar).getAttribute('aria-pressed'), 'true');
    await page.reload(); await nav('Docs');
    assert.equal(await btn('Grid view',bar).getAttribute('aria-pressed'), 'true');
    assert.equal(await search.inputValue(), '');

    await nav('Recent');
    assert.equal(await btn('Create a file',bar).count(),0);
    await nav('Starred');
    await btn('Create a file',bar).click();
    await btn('New Folder',bar).click();
    await page.getByRole('textbox',{name:'File name',exact:true}).fill('Release assets');
    await btn('Save',page.locator('#editor')).click();
    await nav('Folders'); await btn('Release assets').waitFor();
    await nav('Recent'); await filter();
    await page.getByLabel('File type', {exact:true}).selectOption('Slide');
    await page.keyboard.press('Escape');
    assert.deepEqual(await names(), ['Budget slides']);
    await nav('Folders'); await btn('Grid view',bar).click();
    await btn('Launch folder').click();
    assert.deepEqual(await names(), ['Brief']);
    await bar.getByRole('searchbox').fill('Budget');
    assert.deepEqual(await names(), []);

    await nav('Trash'); await btn('Grid view',bar).click(); await btn('Old memo').click();
    await btn('Restore',page.locator('#file-menu')).click();
    assert.deepEqual(await names(), []);
    await nav('Docs'); await btn('Old memo').waitFor();
    assert.deepEqual(errors, []);
    console.log(width + 'px passed file-library controls, scoped search, filter combinations, sorting, persistence, folder navigation and Trash restore.');
  } finally {
    await context.close();
  }
}

async function main() {
  const { createWorkspaceHandler } = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({apiKey:'', models:[]}));
  await new Promise((resolve, reject) => server.once('error', reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser = await chromium.launch({executablePath: process.env.CHROME_PATH || undefined});
    for (const width of [1366, 390]) await verifyLibrary(browser, 'http://127.0.0.1:' + server.address().port, width);
  } finally {
    await browser?.close();
    server.close();
  }
}
main().catch(error => { console.error(error); process.exitCode = 1; });
