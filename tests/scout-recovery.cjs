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

    // Hold provider responses so the pending UI can be checked independently of network speed.
    await page.route(/(?:action=scout-models|\/api\/assistant\/models)$/,route=>
      route.fulfill({json:{models:['fixture-model'],guest:true}}));
    await page.evaluate(()=>loadAssistantModels());
    await page.getByRole('button',{name:'New Scout conversation'}).click();
    const thinking=page.locator('#assistant-thread .assistant-progress').filter({hasText:/^Thinking$/});
    const nextModelCall=async ()=>{
      const incoming=Promise.withResolvers();
      await page.route(/(?:action=scout|\/api\/assistant)$/,route=>incoming.resolve(route),{times:1});
      return incoming;
    };
    const pending=async prompt=>{
      const incoming=await nextModelCall();
      await ask(prompt);
      const route=await incoming.promise;
      await thinking.waitFor();
      assert.equal(await thinking.evaluate(line=>getComputedStyle(line,'::before').content),'none');
      assert.ok(!route.request().postDataJSON().messages.some(message=>message.content==='Thinking'));
      return route;
    };
    await page.emulateMedia({reducedMotion:'no-preference',forcedColors:'none'});
    const reply=await pending('Explain a quarterly close in one sentence.');
    await thinking.evaluate(async label => {
      const animation = label.getAnimations().find(item => item.animationName === 'scout-thinking-shimmer');
      animation.pause();
      await animation.ready;
      animation.currentTime = 0;
    });
    const resting = await thinking.screenshot();
    await thinking.evaluate(label => { label.getAnimations()[0].currentTime = 850; });
    assert.ok(!resting.equals(await thinking.screenshot()), 'The highlight should move through the rendered label');
    for (const media of [{reducedMotion:'reduce'}, {reducedMotion:'no-preference',forcedColors:'active'}]) {
      await page.emulateMedia(media);
      const [animation, color] = await thinking.evaluate(label => {
        const style = getComputedStyle(label);
        return [style.animationName, style.color];
      });
      assert.equal(animation, 'none');
      assert.notEqual(color, 'rgba(0, 0, 0, 0)');
    }
    await page.emulateMedia({reducedMotion:'no-preference',forcedColors:'none'});
    const id=await page.evaluate(()=>assistantThreadId);
    await page.getByRole('button',{name:'New Scout conversation'}).click();
    assert.equal(await thinking.count(),0);
    await page.evaluate(id=>openAssistantThread(id),id);
    await thinking.waitFor();
    await reply.fulfill({json:{text:'A quarterly close finalizes the books for the quarter.'}});
    await page.getByText('A quarterly close finalizes the books for the quarter.',{exact:true}).waitFor();
    assert.equal(await thinking.count(),0);

    const artifact=await pending('Prepare a summary of that process.');
    await artifact.fulfill({json:{actions:[{action:'write_file',fileType:'Sheet',name:'Close checklist',text:'[["Task"],["Reconcile balances"]]',destination:''}]}});
    await page.getByRole('button',{name:'Open Close checklist',exact:true}).waitFor();
    assert.equal(await thinking.count(),0);
    assert.ok(await page.evaluate(()=>assistantConversation().content.every(message=>message.text!=='Thinking')));

    const failed=await pending('Explain the last step in detail.');
    await failed.fulfill({status:503,json:{error:'Fixture unavailable.'}});
    await page.locator('#assistant-status').filter({hasText:'Fixture unavailable.'}).waitFor();
    assert.equal(await thinking.count(),0);
    const stopped=await pending('Explain another step.');
    await page.getByRole('button',{name:'Stop response'}).click();
    await page.locator('#assistant-status').filter({hasText:'Stopped.'}).waitFor();
    await stopped.abort();
    assert.equal(await thinking.count(),0);
    console.log('PASS transient Thinking status, chat switching, reply text, file links, failure and Stop');

    const progress=page.locator('#assistant-thread [role="status"]');
    async function expectActivity(label) {
      await page.waitForFunction(label=>{
        const line=document.querySelector('#assistant-thread .assistant-progress');
        return line?.textContent===label && line.getAnimations().some(animation=>
          animation.animationName==='scout-thinking-shimmer' && animation.currentTime>320);
      },label);
      assert.equal(await progress.count(),1);
    }
    async function finishActivity(route,text) {
      await route.fulfill({json:{text}});
      await page.getByText(text,{exact:true}).waitFor();
      assert.equal(await progress.count(),0);
    }

    await page.getByRole('button',{name:'New Scout conversation'}).click();
    const inspect=await pending('Look up the task in my checklist.');
    const file=JSON.parse(inspect.request().postDataJSON().context).files.find(file=>file.name==='Close checklist');
    assert.ok(file,'Checklist should be available in the selected workspace');
    const reading=await nextModelCall();
    await inspect.fulfill({json:{readFiles:[file.id]}});
    const followup=await reading.promise;
    await expectActivity('Reading Close checklist');
    assert.match(JSON.parse(followup.request().postDataJSON().context).attachments[0].text,/Reconcile balances/);
    await finishActivity(followup,'The checklist says to reconcile balances.');

    await page.getByRole('button',{name:'New Scout conversation'}).click();
    await page.locator('#assistant-file').setInputFiles({
      name:'agenda.txt',mimeType:'text/plain',buffer:Buffer.from('Review the launch schedule.')
    });
    await page.getByRole('button',{name:'Remove attachment agenda.txt'}).waitFor();
    await page.evaluate(()=>setPluginAdded(pluginApps.find(app=>app.name==='Gmail'),true));
    await page.locator('#assistant-add-icon').click();
    await page.locator('#assistant-add-plugin').click();
    await page.locator('#assistant-attach-dialog').getByRole('button',{name:'Gmail',exact:true}).click();
    const mixed=await nextModelCall();
    await ask('Draft a reply using these notes.');
    const composing=await mixed.promise;
    await expectActivity('Using Gmail reference with agenda.txt');
    const input=JSON.parse(composing.request().postDataJSON().context);
    assert.ok(input.attachments.some(item=>item.name==='agenda.txt' && item.text.includes('launch schedule')));
    await page.getByRole('button',{name:'Stop response'}).click();
    await page.getByText('Stopped.',{exact:true}).waitFor();
    await composing.abort();
    assert.equal(await progress.count(),0);

    // Use the plugin detail entry point, including the public workflow available to guests.
    await page.evaluate(async ()=>{
      await loadAssistantModels();
      toggleAssistant(false);
      openPluginDetail(pluginApps.find(app=>app.name==='Gmail'));
    });
    await page.locator('.plugin-example').first().click();
    await page.getByRole('button',{name:'Remove attachment Gmail',exact:true}).waitFor();
    const plugin=await nextModelCall();
    await page.locator('#assistant-send').click();
    const drafting=await plugin.promise;
    await expectActivity('Using Gmail reference');
    const guestRequest=drafting.request().postDataJSON();
    assert.ok(JSON.parse(guestRequest.context).attachments.some(item=>item.name==='Gmail' && item.text));
    await finishActivity(drafting,'Paste the thread you want summarized.');
    console.log('PASS named file read and guest plugin workflow shimmer in chat until the reply arrives');

    await page.route('**/api/accounts/status',route=>route.fulfill({json:{gmail:{configured:true,connected:true}}}));
    await page.route('**/api/accounts/gmail/list?*',route=>{
      assert.equal(new URL(route.request().url()).searchParams.get('q'),'launch');
      return route.fulfill({json:{items:[{id:'launch-thread'}]}});
    });
    await page.route('**/api/accounts/gmail/message?id=launch-thread',route=>
      route.fulfill({json:{subject:'Launch',from:'Sam',body:'Launch moves to Thursday.'}}));
    await page.evaluate(()=>startPluginScout(pluginApps.find(app=>app.name==='Gmail'),'Find the launch date in my inbox.'));
    const lookup=await nextModelCall();
    await page.locator('#assistant-send').click();
    const search=await lookup.promise;
    assert.deepEqual(search.request().postDataJSON().connectedApps,['gmail']);
    const next=await nextModelCall();
    await search.fulfill({json:{appSearch:{app:'gmail',query:'launch'}}});
    const result=await next.promise;
    assert.match(result.request().postDataJSON().context,/Launch moves to Thursday/);
    assert.deepEqual(result.request().postDataJSON().connectedApps,[]);
    await finishActivity(result,'The launch is Thursday.');
    console.log('PASS authorized guest Gmail lookup supplies the selected message to Scout');
  } finally {
    await browser?.close();
    if (server) await new Promise(resolve => server.close(resolve));
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
