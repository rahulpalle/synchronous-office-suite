const assert=require('node:assert/strict');
const {randomBytes}=require('node:crypto');
const {chromium}=require('playwright');

(async()=>{
  const base=process.env.WORKSPACE_TEST_URL;
  if(!base)throw Error('Set WORKSPACE_TEST_URL to the deployment under test.');
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
  const pages=[],suffix=randomBytes(5).toString('hex'),group='Team '+suffix;
  const names=['alex','sam','kim','lee'].map(name=>name+suffix);
  const password=randomBytes(24).toString('hex');
  const btn=(p,name)=>p.getByRole('button',{name,exact:true});
  async function select(p,label){await p.locator('.messages-conversation').filter({has:p.getByText(label,{exact:true})}).click();}
  const bodies=new Map();
  function fileBytes(name){
    if(!bodies.has(name))bodies.set(name,name==='agenda.bin'?randomBytes(10*1024*1024+37):name==='minutes.bin'?randomBytes(6*1024*1024+17):Buffer.from(name+' '+suffix));
    return bodies.get(name);
  }
  async function send(p,text,filename){
    await p.locator('.messages-workspace').getByLabel('Message',{exact:true}).fill(text);
    if(filename)await p.getByLabel('Attach files (64 MB total)').setInputFiles([filename].flat().map(name=>({name,mimeType:'text/plain',buffer:fileBytes(name)})));
    await btn(p,'Send').click();await p.getByRole('log').getByText(text,{exact:true}).waitFor();
  }
  async function receive(p,text,filename){
    await p.getByRole('log').getByText(text,{exact:true}).waitFor();
    if(!filename)return;
    const link=p.getByRole('link',{name:filename,exact:true});
    const [download]=await Promise.all([p.waitForEvent('download'),link.click()]);
    assert.equal(download.suggestedFilename(),filename);const chunks=[];
    for await(const c of await download.createReadStream())chunks.push(c);
    assert.ok(Buffer.concat(chunks).equals(fileBytes(filename)), 'attachment bytes changed');return link.getAttribute('href');
  }
  try{
    for(const name of names){
      const ctx=await browser.newContext(),p=await ctx.newPage();pages.push(p);p.setDefaultTimeout(65000);
      p.on('pageerror',e=>console.error('Browser error:',e.message));
      await p.goto(base+'/#messages');await p.getByLabel('Username',{exact:true}).fill(name);await p.getByLabel('Password',{exact:true}).fill(password);
      await btn(p,'Create account').click();await btn(p,'New message').waitFor();
    }
    const [a,b,c,d]=pages;
    await btn(a,'New message').click();await a.getByLabel('Recipient username').fill(names[1]);await btn(a,'Open conversation').click();
    await send(a,'Direct hello');await select(b,names[0]);await receive(b,'Direct hello');await send(b,'Direct reply');await receive(a,'Direct reply');
    console.log('PASS two independent users received direct messages in both directions');
    await btn(a,'New group').click();await a.getByLabel('Group name').fill(group);await a.getByLabel('Member usernames').fill(names.slice(1,3).join(', '));
    await a.getByLabel('Group manager').selectOption('vote');
    await btn(a,'Create group').click();await send(a,'From Alex',['agenda.bin','budget.csv']);
    await btn(b,'Back to messages').click();await select(b,group);const link=await receive(b,'From Alex','agenda.bin');await receive(b,'From Alex','budget.csv');
    await send(b,'From Sam','minutes.bin');await receive(a,'From Sam','minutes.bin');await select(c,group);await receive(c,'From Alex','agenda.bin');await receive(c,'From Sam','minutes.bin');
    await b.getByRole('log').locator('li').filter({hasText:'From Alex'}).getByRole('button',{name:'View thread'}).click();
    await send(b,'Threaded reply');assert.equal(await b.getByRole('log').getByText('From Sam',{exact:true}).count(),0);
    await receive(a,'Threaded reply');
    await a.getByRole('log').locator('li').filter({hasText:'Threaded reply'}).getByRole('button',{name:'View thread'}).click();
    await receive(a,'From Alex','agenda.bin');assert.equal(await a.getByRole('log').getByText('From Sam',{exact:true}).count(),0);
    await btn(a,'Show all messages').click();await btn(b,'Show all messages').click();
    await Promise.all([send(a,'Concurrent A'),send(b,'Concurrent B')]);
    await receive(b,'Concurrent A');await receive(a,'Concurrent B');
    const denied=await d.request.get(base+link);assert.equal(denied.status(),404);
    await b.context().clearCookies();await b.reload();await b.getByLabel('Username',{exact:true}).fill(names[1]);
    await b.getByLabel('Password',{exact:true}).fill(password);await btn(b,'Sign in').click();await select(b,group);await receive(b,'From Alex','agenda.bin');
    console.log('PASS group received attachments both ways, exact bytes verified; third member received both; outsider denied; history survived reload');
    for(const p of [a,b]){
      await p.getByText('Choose group manager',{exact:true}).click();
      await p.getByLabel('Proposed manager').selectOption(names[0]);await btn(p,'Endorse manager').click();
      if(p===a)await p.getByText('1 of 2 endorsements received.').waitFor();
    }
    console.log('PASS existing ownerless group elected its manager after two independent endorsements');
    await a.getByText('Manage members',{exact:true}).click();await a.getByLabel('Member username',{exact:true}).fill(names[3]);
    await btn(a,'Add member').click();await select(d,group);await receive(d,'From Alex','budget.csv');
    await send(d,'New member received the files');await receive(a,'New member received the files');
    await a.getByLabel('Member username',{exact:true}).fill(names[3]);await btn(a,'Remove member').click();
    await btn(d,'Back to messages').waitFor({state:'hidden'});assert.equal((await d.request.get(base+link)).status(),404);
    console.log('PASS two-file message, adding a group member, delivery to the new member and revoked history/file access');
    async function boardList(p){
      await btn(p.locator('#nav'),'Drawings').click();await btn(p,'Shared whiteboards').click();
      return p.locator('#file-action-dialog');
    }
    const ad=await boardList(a);await btn(ad,'New whiteboard').click();await ad.getByLabel('Board name').fill(group);
    await ad.getByLabel('Member usernames').fill(names[1]);await btn(ad,'Create board').click();
    await ad.locator('canvas[aria-busy=false]').waitFor();await btn(ad,'Note').click();await ad.getByLabel('Sticky note text').fill('Review the agenda');
    await ad.locator('canvas').click({position:{x:40,y:40}});await ad.getByText('Saved',{exact:true}).waitFor();
    const bd=await boardList(b);await btn(bd,group).click();await bd.locator('canvas[aria-busy=false]').waitFor();
    await bd.getByText('Board items',{exact:true}).click();await bd.getByText('Review the agenda',{exact:true}).waitFor();
    await btn(bd,'Rectangle').click();const box=await bd.locator('canvas').boundingBox();
    await b.mouse.move(box.x+150,box.y+140);await b.mouse.down();await b.mouse.move(box.x+230,box.y+230);await b.mouse.up();
    await bd.getByText('Saved',{exact:true}).waitFor();await ad.getByText('Board items',{exact:true}).click();
    await ad.locator('li').getByText('Rectangle',{exact:true}).waitFor();
    await btn(bd,'Ellipse').click();await bd.getByLabel('Stroke color').fill('#ff7755');
    await b.mouse.move(box.x+20,box.y+130);await b.mouse.down();await b.mouse.move(box.x+94,box.y+165);await b.mouse.up();
    await ad.locator('li').getByText('Ellipse',{exact:true}).waitFor();await btn(bd,'Pen').click();
    await b.mouse.move(box.x+240,box.y+40);await b.mouse.down();await b.mouse.move(box.x+260,box.y+60,{steps:5});await b.mouse.move(box.x+278,box.y+30,{steps:4});await b.mouse.up();
    await ad.locator('li').getByText('Pen stroke',{exact:true}).waitFor();
    const [png]=await Promise.all([a.waitForEvent('download'),btn(ad,'Export PNG').click()]);const chunks=[];
    for await(const c of await png.createReadStream())chunks.push(c);const bytes=Buffer.concat(chunks);assert.equal(bytes.subarray(1,4).toString(),'PNG');
    const hasStroke=await a.evaluate(async data=>{const bitmap=await createImageBitmap(new Blob([new Uint8Array(data)])),canvas=document.createElement('canvas');
      canvas.width=bitmap.width;canvas.height=bitmap.height;const ctx=canvas.getContext('2d');ctx.drawImage(bitmap,0,0);const pixels=ctx.getImageData(0,0,canvas.width,canvas.height).data;
      for(let i=0;i<pixels.length;i+=4)if(pixels[i]===255 && pixels[i+1]===119 && pixels[i+2]===85)return true;return false;},Array.from(bytes));assert.ok(hasStroke);
    await a.reload();const again=await boardList(a);await btn(again,group).click();await again.getByText('Board items',{exact:true}).click();
    await again.getByText('Review the agenda',{exact:true}).waitFor();await again.locator('li').getByText('Rectangle',{exact:true}).waitFor();
    await again.locator('li').getByText('Pen stroke',{exact:true}).waitFor();console.log('PASS shared notes, shapes and freehand drawing, saved color in exported PNG, and reopening from another session');
  }catch(error){for(const p of pages)console.log('Status:',await p.locator('.messages-status:visible').allTextContents().catch(()=>[]));throw error;}
  finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
