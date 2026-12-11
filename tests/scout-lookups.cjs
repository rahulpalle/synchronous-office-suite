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
          const prompt=body.messages.at(-1).content;
          if(Array.isArray(prompt)){
            const current=prompt[0].text.split('User request:\n').at(-1);
            if(current==='What time is it?'){
              if(body.tools.some(tool=>tool.name==='get_current_time'))
                return Response.json({content:[{type:'tool_use',name:'get_current_time',input:{zones:['America/New_York']}}]});
              assert.match(body.system,/Clock readings: America\/New_York = /);
              return Response.json({content:[{type:'text',text:body.system.split('Clock readings: ')[1]}]});
            }
            if(current==='what 14 squared'){
              assert.doesNotMatch(body.system,/Clock readings:|Current UTC time:/);
              assert.ok(body.messages.some(message=>message.role==='assistant'));
              return Response.json({content:[{type:'text',text:'14² = **196**.'}]});
            }
            if(current==='and half of that?'){
              assert.ok(body.messages.some(message=>message.role==='assistant' && JSON.stringify(message).includes('196')));
              return Response.json({content:[{type:'text',text:'Half is **98**. In code, write `196 ** 1`.'}]});
            }
          }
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
    async function modelAnswer(prompt){
      const before=await reply.count(),requests=posts;
      await ask(prompt);
      await page.waitForFunction(count=>document.querySelectorAll('#assistant-thread .assistant-assistant').length>count ||
        (!assistantRequests.size && document.querySelector('#assistant-status').textContent),before,{timeout:95000});
      assert.equal(await page.locator('#assistant-status').textContent(),'');
      assert.ok(posts>requests,'Expected a connected-model request for '+prompt);
      assert.equal(await page.locator('#assistant-thread .assistant-progress').count(),0);
      return reply.nth(before).locator('p').innerText();
    }
    const start=Date.now();
    const time=await modelAnswer('What time is it?');
    const format=new Intl.DateTimeFormat('en-US',{timeZone:'America/New_York',hour:'numeric',minute:'2-digit'});
    const normalized=time.replace(/[\u00a0\u202f]/g,' ').toUpperCase();
    assert.ok([start,Date.now()].some(now=>{
      const [hour,period]=format.format(now).replace(/[\u00a0\u202f]/g,' ').split(' ');
      return normalized.includes(hour) && normalized.includes(period);
    }),time);
    const math=await modelAnswer('what 14 squared');
    assert.match(math,/\b196\b/);
    assert.doesNotMatch(math,/\*\*|\b(?:AM|PM|EST|EDT|UTC|time|December)\b|\d:\d{2}/i);
    console.log('PASS new question answered separately:',math,'('+posts+' Scout requests across both turns)');
    if(process.env.SCOUT_CLOCK_ONLY==='1')return;
    if(!process.env.SCOUT_LIVE_LOOKUP_URL){
      assert.equal(await reply.last().locator('p strong').textContent(),'196');
      const followup=await modelAnswer('and half of that?');
      assert.ok(followup.includes('98'));
      assert.equal(await reply.last().locator('code').innerText(),'196 ** 1');
      console.log('PASS a genuine follow-up retained context and formatted text rendered correctly');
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
