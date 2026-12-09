const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { join } = require('node:path');
const { mkdir } = require('node:fs/promises');
const { chromium } = require('playwright');

(async () => {
  let server, browser;
  try {
    let url = process.env.WORKSPACE_TEST_URL;
    if (!url) {
      const { createWorkspaceHandler } = await import('../server.mjs');
      server = createServer(createWorkspaceHandler({apiKey:'', models:[]}));
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      url = 'http://127.0.0.1:' + server.address().port;
    }
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page = await browser.newPage({viewport:{width:1440, height:1000}});
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    page.setDefaultTimeout(15000);
    const button = (name, scope = page) => scope.getByRole('button', {name, exact:true});
    const label = name => page.getByLabel(name, {exact:true});
    const nav = name => button(name, page.locator('#nav')).click();
    const dialog = page.locator('#file-action-dialog[open]');
    const back = () => button('Back to files').click();
    const shot = async name => {
      if (!process.env.WORKFLOW_SCREENSHOTS) return;
      await mkdir(process.env.WORKFLOW_SCREENSHOTS, {recursive:true});
      await page.screenshot({path:join(process.env.WORKFLOW_SCREENSHOTS, name+'.png')});
    };
    const title = 'Capital requests';
    const open = name => button(title + ' · ' + name).click();
    await page.goto(url);
    await nav('Project');
    await button('Build workflow').click();
    await label('Project name').fill(title);
    await label('Objective (optional)').fill('Track investment requests and total requested spend by team.');
    const fields = dialog.getByLabel('Field name', {exact:true});
    await fields.nth(0).fill('Request');
    await fields.nth(1).fill('Budget');
    await button('Add field', dialog).click();
    await fields.nth(2).fill('Budget');
    await button('Build workflow', dialog).click();
    await dialog.getByRole('status').getByText(/already used/).waitFor();
    await fields.nth(2).fill('Team');
    await label('Group report by').selectOption({label:'Team'});
    await label('Report measure').selectOption({label:'Sum of Budget'});
    await label('Create a task for each saved response').check();
    await shot('01-workflow-builder');
    await button('Build workflow', dialog).click();
    await page.locator('.project-board').waitFor();
    assert.equal(await page.locator('#files tr').count(), 6);
    console.log('PASS built an empty six-file project with a custom schema, report bindings and task rule');

    async function submit(request, budget, team) {
      await open('Intake');
      await button('Preview questions').click();
      await label('Request').fill(request);
      await label('Budget').fill(budget);
      await label('Team').fill(team);
      await button('Save local response').click();
      await page.getByRole('heading', {name:/Responses \(\d+\)/}).waitFor();
      await back();
      assert.equal(await button(request, page.locator('.project-board')).count(), 1);
    }
    await submit('Warehouse scanners', '1200', 'Operations');
    await submit('Label printer', '300', 'Operations');
    await shot('02-project-board');
    await open('Responses');
    await page.getByText('2 responses · Linked to the form', {exact:true}).waitFor();
    await back();
    async function report(expectedRows, expectedSum) {
      await open('Report');
      await page.locator('.report-meta').getByText(new RegExp(expectedRows+' rows')).waitFor();
      await page.locator('.report-card svg').first().waitFor();
      // The export menu reads the displayed visual's aggregation and field bindings.
      const download = page.waitForEvent('download');
      await button('Export visual values').click();
      const stream = await (await download).createReadStream(), chunks = [];
      for await (const chunk of stream) chunks.push(chunk);
      assert.match(Buffer.concat(chunks).toString(), new RegExp('Operations[^\\n]*'+expectedSum));
    }
    await report(2,1500);
    await shot('03-linked-report');
    await back();
    await nav('Project');
    await button('Actions for '+title).click();
    await button('Make a copy').click();
    await button(title+' copy').click();
    await submit('Forklift service','100','Operations');
    await report(3,1600);
    await back();
    await page.reload();
    await nav('Project');
    await button(title).click();
    await report(2,1500);
    await back();
    console.log('PASS two form submissions created two tasks, a response table and a 1,500 report; the copy reached 1,600 independently after reopening');

    const create = () => button('Create a file').click();
    await create();
    await button('Build workflow',page.locator('.library-popup:popover-open')).click();
    await label('Workflow name').fill('Forecast');
    await label('Collect data in').selectOption('sheet');
    for (const name of ['Project brief','Review slides','Decision log']) await label(name).uncheck();
    await button('Build workflow',dialog).click();
    await button('Forecast · Data').click();
    const frame = page.frameLocator('.office-frame');
    const ready = () => frame.locator('#commands[aria-busy="false"]').waitFor({timeout:100000});
    await ready();
    async function setCell(cell, value) {
      const address = frame.getByLabel('Cell address', {exact:true});
      await address.fill(cell); await address.press('Enter');
      await frame.locator('#cell-address[data-selection="'+cell+'"]').waitFor();
      const expression = frame.getByLabel('Cell value or formula', {exact:true});
      await expression.fill(value); await expression.press('Enter');
    }
    await setCell('A2','Operations');
    await setCell('B2','=700+200');
    await button('Save').click();
    await page.locator('.office-status').getByText('Saved',{exact:true}).waitFor();
    await back();
    await button('Forecast · Report').click();
    await page.locator('.report-meta').getByText(/1 rows?/).waitFor();
    await button('Data',page.locator('.report-ribbon')).click();
    await page.getByRole('cell',{name:'900',exact:true}).waitFor();
    await back();

    // Connect a hand-authored form and a chart before collecting any responses.
    await create(); await button('New Form', page.locator('.library-popup:popover-open')).click();
    await label('File name').fill('Service desk');
    await label('Question').fill('Customer');
    await button('Responses').click(); await button('Link responses to Sheets').click();
    await page.getByText('0 responses · Linked to the form', {exact:true}).waitFor();
    await button('Build report').click();
    await label('Worksheet').selectOption({label:'Responses'});
    await button('Use worksheet').click();
    await page.locator('.report-meta').getByText(/0 rows/).waitFor();
    await label('File name').fill('Customer volume'); await button('Save',page.locator('#editor')).click();
    await button('Service desk · Linked responses',page.locator('.report-meta')).click();
    await button('Open source form').click();
    assert.equal(await label('File name').inputValue(),'Service desk');
    await back();
    for (const companion of ['Brief','Review']) {
      await open(companion); await ready(); await back();
    }
    await open('Decisions');
    await page.locator('.note-writing-area').fill('Approved the scanner request.');
    await button('Save',page.locator('#editor')).click(); await back(); await open('Decisions');
    assert.equal(await page.locator('.note-writing-area').inputValue(),'Approved the scanner request.');
    assert.deepEqual(errors,[]);
    console.log('PASS full native worksheet formula fed the report; preset-free form and chart connected at zero rows; Docs, Slides and Notes opened from the project');
  } finally {
    await browser?.close();
    server?.closeAllConnections(); server?.close();
  }
})().catch(error => {console.error(error); process.exitCode = 1;});
