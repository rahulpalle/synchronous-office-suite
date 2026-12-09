const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {mkdtemp,rm} = require('node:fs/promises');
const {tmpdir} = require('node:os');
const {join} = require('node:path');
const {randomUUID} = require('node:crypto');
const {chromium} = require('playwright');

(async()=>{
  const {createBetaHandler}=await import('../beta/server.mjs');
  const {issueInvite}=await import('../beta/database.mjs');
  const directory=await mkdtemp(join(tmpdir(),'messages-browser-'));
  let handler,db,browser;
  const server=createServer((req,res)=>handler(req,res));
  try {
    await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
    const origin='http://127.0.0.1:'+server.address().port;
    ({db,handler}=createBetaHandler({directory,origin,editorOrigin:'http://localhost:9980',env:{}}));
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    async function signIn(email){
      const page=await browser.newPage();
      const login=await page.request.post(origin+'/beta/login',{headers:{Origin:origin},form:{
        email,password:randomUUID(),invite:issueInvite(db,email)
      }});
      assert.equal(login.status(),200);
      await page.goto(origin);
      await page.locator('#nav').getByRole('button',{name:'Messages',exact:true}).click();
      await page.getByRole('button',{name:'New message',exact:true}).waitFor();
      return page;
    }
    const first='one@example.test',second='two@example.test';
    const alice=await signIn(first),bob=await signIn(second);
    const button=(page,name)=>page.getByRole('button',{name,exact:true});
    await button(alice,'New message').click();
    await alice.getByRole('textbox',{name:'To',exact:true}).fill(second);
    await alice.getByRole('textbox',{name:'Message',exact:true}).fill('Review slide three?');
    await button(alice,'Send').click();
    await bob.getByRole('button',{name:new RegExp(first)}).click();
    await button(bob,'Reply').click();
    await button(bob,'Remove quote').click();
    assert.equal(await bob.locator('.messages-reply-preview').isHidden(),true);
    await button(bob,'Reply').click();
    await bob.getByRole('textbox',{name:'Message',exact:true}).fill('The chart looks good.');
    await button(bob,'Send').click();
    for(const [page,author] of [[alice,'You'],[bob,first]]){
      const response=page.locator('.messages-bubble').filter({hasText:'The chart looks good.'});
      await response.getByText('Review slide three?',{exact:true}).waitFor();
      assert.equal(await response.locator('blockquote strong').textContent(),author);
    }
    await bob.reload();
    await bob.locator('#nav').getByRole('button',{name:'Messages',exact:true}).click();
    await bob.getByRole('button',{name:new RegExp(first)}).click();
    assert.equal(await bob.locator('blockquote').first().innerText(),first+'\nReview slide three?');
    console.log('Two signed-in browsers sent, received, quoted and reopened a direct message.');
  } finally {
    await browser?.close();server.closeAllConnections();
    await new Promise(resolve=>server.close(resolve));db?.close();
    await rm(directory,{recursive:true,force:true});
  }
})().catch(error=>{console.error(error);process.exitCode=1;});
