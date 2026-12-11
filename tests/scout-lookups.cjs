const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function main() {
  let base = process.env.SCOUT_LIVE_LOOKUP_URL;
  let server, browser;
  const source = 'https://www.iana.org/time-zones';
  const question = 'Search the web for the official IANA Time Zone Database page. Answer in one short sentence with a source.';
  try {
    if (!base) {
      const {createWorkspaceHandler} = await import('../server.mjs');
      server = createServer(createWorkspaceHandler({
        anthropicKey:'fixture', models:['claude-opus-5-5'],
        async queryModel(url, request) {
          const body = JSON.parse(request.body);
          if (body.tools.some(tool => tool.name === 'request_web_search')) {
            return Response.json({content:[{type:'tool_use', name:'request_web_search', input:{query:question, continueTask:false}}]});
          }
          assert.equal(body.tools[0].name,'web_search');
          assert.deepEqual(body.messages,[{role:'user',content:question}]);
          return Response.json({content:[{type:'text',text:'IANA publishes the Time Zone Database.',citations:[
            {type:'web_search_result_location',url:source,title:'Time Zone Database'}
          ]}]});
        }
      }));
      await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
      base = 'http://127.0.0.1:' + server.address().port;
    }
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page = await browser.newPage({timezoneId:'America/New_York',locale:'en-US'});
    let posts = 0;
    page.on('request',request=>{
      if(request.method()==='POST' && /(?:action=scout|\/api\/assistant)$/.test(request.url()))posts++;
    });
    await page.goto(base);
    await page.locator('#assistant').click();
    await page.evaluate(()=>loadAssistantModels());
    if(process.env.SCOUT_LIVE_LOOKUP_URL){
      const session=await page.evaluate(()=>({guest:assistantGuestMode,model:resolvedAssistantModel()}));
      assert.ok(session.guest && session.model.startsWith('claude-'),JSON.stringify(session));
      console.log('Live guest model:',session.model);
    }
    await page.getByRole('button',{name:'New Scout conversation'}).click();
    const ask = async prompt => {
      await page.getByPlaceholder('Work with Scout').fill(prompt);
      await page.locator('#assistant-send').click();
    };
    const reply = page.locator('#assistant-thread .assistant-assistant');
    async function checkClock(prompt,zone) {
      const before=await reply.count();
      const start=Date.now();
      await ask(prompt);
      await reply.nth(before).waitFor({timeout:7000});
      const format=new Intl.DateTimeFormat('en-US',{timeZone:zone,hour:'numeric',minute:'2-digit',timeZoneName:'short'});
      const text=await reply.nth(before).innerText();
      assert.ok([start,Date.now()].some(value=>text.includes(format.format(value))),text);
      assert.equal(await page.locator('#assistant-status').textContent(),'');
      assert.equal(await page.locator('#assistant-thread .assistant-progress').count(),0);
      assert.equal(posts,0);
      return text;
    }
    assert.match(await checkClock('What time is it in Tokyo?','Asia/Tokyo'),/Tokyo/);
    await page.evaluate(()=>{
      setWorkspacePreference('assistantContext','workspace');
      const file=create('Note','Clock context example','Sample notes');
      save([...files,file]);
      writeAssistantMessage(assistantConversation(),'assistant','Created Clock context example.',{links:[{id:file.id,name:file.name}]});
      syncAssistantConversation();
    });
    await checkClock('What time is it?','America/New_York');
    assert.deepEqual(await page.evaluate(()=>assistantConversation().content.at(-2).sources),[]);
    await checkClock('can u tell me the time rn','America/New_York');
    console.log('PASS guest clock returned local and Tokyo times, including after a file result, with zero model requests');

    if(process.env.SCOUT_CLOCK_ONLY==='1'){
      const endpoint=process.env.SCOUT_LIVE_LOOKUP_URL?'/api/collab?space=files&action=scout':'/api/assistant';
      const model=await page.evaluate(()=>resolvedAssistantModel());
      const legacy=await page.request.post(base+endpoint,{headers:{origin:new URL(base).origin},data:{
        model,context:'',messages:[{role:'user',content:'what time is it?'}]
      }});
      const result=await legacy.json();
      assert.equal(legacy.status(),200,JSON.stringify(result));
      assert.match(result.text,/\d{1,2}:\d{2}/);
      assert.ok(!result.clockZones);
      console.log('PASS older guest request received a complete time answer:',result.text);
      return;
    }

    const previousReplies=await reply.count();
    await ask(question);
    await page.waitForFunction(count=>document.querySelectorAll('#assistant-thread .assistant-assistant').length>count ||
      (!assistantRequests.size && document.querySelector('#assistant-status').textContent),previousReplies,{timeout:105000});
    const citations = reply.locator('a.scout-web-citation');
    assert.ok(await citations.count(),await page.locator('#assistant-status').textContent() || await reply.last().innerText());
    const urls = await citations.evaluateAll(links=>links.map(link=>link.href));
    assert.ok(urls.some(url=>/^(www\.)?iana\.org$/.test(new URL(url).hostname)),JSON.stringify(urls));
    assert.equal(await page.locator('#assistant-thread .assistant-progress').count(),0);
    console.log('PASS cited web answer:',urls[0], '('+posts+' Scout requests)');
    const thread = await page.evaluate(()=>assistantThreadId);
    await page.reload();
    await page.evaluate(id=>openAssistantThread(id),thread);
    await citations.first().waitFor();
    console.log('PASS citation survives reopening the chat');
  } finally {
    await browser?.close();
    server?.closeAllConnections();
    if(server)await new Promise(resolve=>server.close(resolve));
  }
}
main().catch(error=>{console.error(error);process.exitCode=1;});
