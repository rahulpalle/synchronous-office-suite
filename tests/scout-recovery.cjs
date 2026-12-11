const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function main() {
  let server;
  let base = process.env.SCOUT_TEST_URL;
  if (!base) {
    const {createWorkspaceHandler} = await import('../server.mjs');
    server = createServer(createWorkspaceHandler());
    await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
    base = 'http://127.0.0.1:' + server.address().port;
  }
  let browser;
  try {
    browser = await chromium.launch(process.env.CHROME_PATH ? {executablePath:process.env.CHROME_PATH} : {});
    const page = await browser.newPage({viewport:{width:390,height:780}});
    page.setDefaultTimeout(15000);
    let modelCalls = 0;
    await page.route(/(?:action=scout|\/api\/assistant)$/, route => {
      modelCalls++;
      return route.fulfill({status:502,json:{error:'Simulated provider failure'}});
    });
    await page.goto(base);
    await page.locator('#assistant').click();
    const ask = async text => {
      await page.getByPlaceholder('Work with Scout').fill(text);
      await page.locator('#assistant-send').click();
    };
    const prompt = 'build me a mock financial dasbaord w revenue forecast and income balance sehett cashflow exterprise level';
    const dashboard = page.getByRole('button',{name:'Open Mock Financial Dashboard',exact:true});
    await ask(prompt);
    await dashboard.waitFor();
    await page.evaluate(() => setWorkspacePreference('assistantContext','workspace'));
    await ask('do it in sheet w multiple pages');
    await page.getByRole('button',{name:'Open Mock Financial Dashboard Workbook',exact:true}).waitFor();
    assert.equal(await page.evaluate(() => files.find(file => file.type==='Sheet' && file.name==='Mock Financial Dashboard Workbook').content.worksheets.length),6);

    async function reopenInterruptedRequest() {
      const id = await page.evaluate(prompt => {
        openAssistantThread(null);
        const thread = {...create('Chat','Interrupted dashboard',[]),id:assistantThreadId,assistantChat:true};
        writeAssistantMessage(thread,'user',prompt);
        return thread.id;
      },prompt);
      await page.reload();
      await page.evaluate(id => openAssistantThread(id),id);
      assert.equal(await page.getByRole('button',{name:'Retry request',exact:true}).count(),0);
    }

    await reopenInterruptedRequest();
    await ask('finhh above task');
    await dashboard.waitFor();
    assert.equal(await page.getByRole('button',{name:'Retry request',exact:true}).count(),0);

    await reopenInterruptedRequest();
    await ask('finish task above');
    await dashboard.waitFor();
    assert.equal(modelCalls,0,'Local dashboard regeneration should not call Claude');
    console.log('PASS dashboard creation, multi-tab Sheets follow-up, and conversational recovery after reload');
  } finally {
    await browser?.close();
    if (server) await new Promise(resolve => server.close(resolve));
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
