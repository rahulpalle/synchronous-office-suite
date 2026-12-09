const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
  const p=await browser.newPage(),btn=(name,where=p)=>where.getByRole('button',{name,exact:true});
  try{
    const base=process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
    await p.goto(base+'/#sheets');await btn('More file actions').click();await btn('Power Query M editor').click();
    const d=p.locator('#file-action-dialog');await d.getByLabel('Workbook name').fill('Live query');
    await d.getByLabel('M script',{exact:true}).fill('#table({"Sample"},{{Text.From(DateTimeZone.UtcNow())}})');
    await d.getByLabel('Automatic refresh').selectOption('1');await btn('Create connected workbook',d).click();await d.waitFor({state:'hidden'});
    const read=()=>p.evaluate(async()=>{const f=files.find(f=>f.name==='Live query');return {rev:f.officeBlob,stamp:(await chartWorkbook(f)).read('Data')[1][0]};});
    const first=await read();await btn('Live query').click();const frame=p.frameLocator('.office-frame');
    const ready=()=>frame.locator('#commands[aria-busy="false"]').waitFor({timeout:100000});
    await ready();const address=frame.getByRole('textbox',{name:'Cell address'});await address.fill('D7');await address.press('Enter');
    const selected=()=>p.waitForFunction(()=>document.querySelector('.office-frame')?.contentDocument?.querySelector('#cell-address')?.dataset.selection==='D7',null,{timeout:45000});
    await selected();
    await p.waitForFunction(old=>files.find(f=>f.name==='Live query').officeBlob!==old,first.rev,{timeout:110000});
    await ready();await selected();const after=await read();assert.ok(Date.parse(after.stamp)>Date.parse(first.stamp));
    const formula=frame.getByRole('textbox',{name:'Cell value or formula'});await formula.fill('work in progress');
    await p.waitForFunction(()=>activeEditor.dirty());
    assert.equal(await p.evaluate(async()=>{const f=files.find(f=>f.name==='Live query');return Boolean(await activeEditor.prepareQueryRefresh(f));}),false);
    assert.equal(await formula.inputValue(),'work in progress');
    console.log('PASS interval refresh in the open native workbook updated data, restored D7, and deferred an unsaved edit');
  }catch(e){
    console.error(await p.evaluate(()=>{const f=files.find(f=>f.name==='Live query');return {state:queryRefreshState.get(f?.id),dirty:activeEditor?.dirty?.(),status:document.querySelector('.office-status')?.textContent};}).catch(()=>null));throw e;
  }finally{await browser.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
