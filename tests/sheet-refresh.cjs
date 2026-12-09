const assert=require('node:assert/strict');
const {readFileSync}=require('node:fs');
const {randomBytes}=require('node:crypto');
const {chromium}=require('playwright');
(async()=>{
  const base='https://synchronousoffice.vercel.app';
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH}),ctx=await browser.newContext();
  let p=await ctx.newPage();p.setDefaultTimeout(25000);
  p.on('response',async response=>{
    if(response.url().includes('/api/') && response.status()>=400){
      const result=await response.json().catch(()=>({}));
      console.error(new URL(response.url()).pathname,response.status(),result.error || 'Request failed');
    }
  });
  const button=(name,scope=p)=>scope.getByRole('button',{name,exact:true});
  const stamp='#table(type table [UTC=text, Total=number],{{Text.From(DateTimeZone.FixedUtcNow()),List.Sum({2..5})}})';
  const before=async name=>await p.evaluate(async name=>{const f=files.find(v=>v.name===name);return {row:(await chartWorkbook(f)).read('Data')[1],id:f.sheetQuery.cloudId,at:f.sheetQuery.refreshedAt};},name);
  let job;
  try{
    const username='refresh'+randomBytes(5).toString('hex'),password=randomBytes(20).toString('hex');
    await p.goto(base+'/#messages');await p.getByLabel('Username',{exact:true}).fill(username);
    await p.getByLabel('Password',{exact:true}).fill(password);await button('Create account').click();await button('New message').waitFor();
    await button('Sheets',p.locator('#nav')).click();
    async function workbook(name,schedule,source='inline',script=stamp){
      await button('More file actions').click();await button('Power Query M editor').click();const dialog=p.locator('#file-action-dialog');
      await dialog.getByLabel('Workbook name').fill(name);await dialog.getByLabel('Source',{exact:true}).selectOption(source);
      if(source==='web')await dialog.getByLabel('Feed URL').fill('https://raw.githubusercontent.com/plotly/datasets/master/2014_apple_stock.csv');
      await dialog.getByLabel('M script',{exact:true}).fill(script);await dialog.getByLabel('Automatic refresh').selectOption(schedule);
      await button('Create connected workbook',dialog).click();
      try{await dialog.waitFor({state:'hidden'});}catch(e){throw Error(await dialog.locator('[role=status]').innerText());}
      return before(name);
    }
    const live=await workbook('Market refresh','daily','web','let Raw=Csv.Document(Web.Contents("https://raw.githubusercontent.com/plotly/datasets/master/2014_apple_stock.csv"),[Delimiter=",",Encoding=65001]), t=Table.FirstN(Table.PromoteHeaders(Raw),2) in Table.AddColumn(t,"Run",each Text.From(DateTimeZone.FixedUtcNow()))');job=live.id;
    assert.ok(live.row[0] && Date.parse(live.row.at(-1)));console.log('PASS signed-in daily cloud schedule fetched a public CSV, executed M and produced XLSX');
    const secondDevice=await browser.newContext(),other=await secondDevice.newPage();
    try{
      await other.goto(base+'/#messages');await other.getByLabel('Username',{exact:true}).fill(username);await other.getByLabel('Password',{exact:true}).fill(password);
      await button('Sign in',other).click();await button('New message',other).waitFor();
      await button('Sheets',other.locator('#nav')).click();await button('More file actions',other).click();await button('Cloud refresh schedules',other).click();
      await button('Restore query workbook',other).click();await other.locator('#file-action-dialog').waitFor({state:'hidden'});
      const restored=await other.evaluate(async()=>{const f=files.find(f=>f.name==='Market refresh');return {id:f.sheetQuery.cloudId,row:(await chartWorkbook(f)).read('Data')[1]};});
      assert.equal(restored.id,job);assert.deepEqual(restored.row,live.row);
      console.log('PASS restored the query and its saved result on a separately signed-in browser');
    }finally{await secondDevice.close();}
    if(process.env.RESTORE_ONLY)return;
    const every=await workbook('Minute refresh','1');assert.equal(every.row[1],14);
    await p.waitForFunction(at=>files.find(f=>f.name==='Minute refresh')?.sheetQuery.refreshedAt>at,every.at,{timeout:95000});
    const second=await before('Minute refresh');assert.notEqual(every.row[0],second.row[0]);console.log('PASS real one-minute refresh updated cells with the editor closed');
    const onOpen=await workbook('On open','open');
    await p.close();
    if(process.env.WAIT_FOR_SCHEDULE){
      // The workspace stays closed. Only read the saved result while Vercel's own clock runs.
      const deadline=Date.now()+Number(process.env.WAIT_FOR_SCHEDULE)*60000;
      let updated=false;
      do{
        await new Promise(resolve=>setTimeout(resolve,15000));
        const reply=await ctx.request.get(base+'/api/sheet-refresh?action=result&id='+job,{timeout:15000}).catch(()=>null);
        if(!reply || reply.status()>=500)continue;
        assert.equal(reply.status(),200);const result=await reply.json();
        if(result.error)throw Error(result.error);
        updated=result.trigger==='timer' && Date.parse(result.rows[1].at(-1))>Date.parse(live.row.at(-1));
      }while(Date.now()<deadline && !updated);
      assert.ok(updated,'No scheduled Vercel run was observed before the test deadline.');
      console.log('PASS Vercel cron fired automatically with every workspace tab closed');
    }else{
      if(!process.env.SHEET_CRON_SECRET_FILE)throw Error('Set the scheduler credential file or WAIT_FOR_SCHEDULE in minutes.');
      const result=await fetch(base+'/api/sheet-refresh',{headers:{Authorization:'Bearer '+readFileSync(process.env.SHEET_CRON_SECRET_FILE,'utf8').trim()}});
      assert.equal(result.status,200);const run=await result.json();console.log('Cron response',run);assert.ok(run.updated>0);
    }
    p=await ctx.newPage();await p.goto(base+'/#sheets');
    await p.waitForFunction(at=>files.find(f=>f.name==='Market refresh')?.sheetQuery.refreshedAt>at,live.at);
    const later=await before('Market refresh');assert.equal(later.row[0],live.row[0]);assert.ok(Date.parse(later.row.at(-1))>Date.parse(live.row.at(-1)));
    await p.waitForFunction(at=>files.find(f=>f.name==='On open')?.sheetQuery.refreshedAt>at,onOpen.at);
    assert.equal((await fetch(base+'/api/sheet-refresh')).status,401);
    const signedOut=await browser.newContext();
    assert.equal((await signedOut.request.get(base+'/api/sheet-refresh?action=result&id='+job)).status(),401);await signedOut.close();
    await button('More file actions').click();await button('Cloud refresh schedules').click();
    const d=p.locator('#file-action-dialog');await d.getByText('Market refresh',{exact:true}).waitFor();
    await button('Stop refresh',d).click();await d.getByText('No cloud refresh schedules.').waitFor();
    assert.equal(await p.evaluate(()=>files.find(f=>f.name==='Market refresh').sheetQuery.schedule),'manual');job=null;
    console.log('PASS hosted scheduler recomputed the feed without an open workspace; returning applied the cloud result and refreshed the on-open workbook');
  }finally{
    if(job)await ctx.request.post(base+'/api/sheet-refresh?action=stop&id='+job,{data:{},headers:{Origin:base}}).catch(()=>{});
    await browser.close();
  }
})().catch(e=>{console.error(e.message.split('Call log:')[0]);process.exitCode=1;});
