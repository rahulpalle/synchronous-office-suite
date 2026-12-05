// Exercise report authoring and persisted assistant history through their workspace entry points.
const assert = require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');
const {readFile,mkdtemp,rm}=require('node:fs/promises');
const {tmpdir}=require('node:os');
const {join}=require('node:path');
async function verify(page,url,width) {
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  await page.goto(url);
  const btn=(name,root=page)=>root.getByRole('button',{name,exact:true});
  const nav=name=>btn(name,page.locator('#nav')).click();
  const label=name=>page.getByLabel(name,{exact:true});
  const editor=page.locator('#editor');
  assert.deepEqual(await page.locator('#nav [data-view]').evaluateAll(ns=>ns.map(n=>n.title).slice(12,17)),['Docs','Slides','Sheets','Charts','Notes']);
  await nav('Charts');
  await btn('Weekly metrics').click();
  await btn('Use worksheet').click();
  await page.locator('.report-plot svg').waitFor();
  await label('File name').fill('Sales analysis');
  await btn('Data source').click();
  await label('CSV file').setInputFiles({name:'sales.csv',mimeType:'text/csv',buffer:Buffer.from('Region,Sales,Cost,Month\nEast,20,10,2026-01-01\nEast,30,15,2026-01-02\nWest,80,50,2026-02-01')});
  await page.getByText('sales.csv',{exact:true}).waitFor();
  assert.deepEqual(await page.evaluate(()=>['$1,275.25','(50.50)','12%','Region'].map(chartNumber)),[1275.25,-50.5,.12,null]);
  for(const kind of ['bar','area','stack','pie','scatter','column']) {
    await label('Visual type').selectOption(kind);
    await page.locator('.report-plot svg path').first().waitFor({state:'attached'});
  }
  await label('Category').selectOption('Region');
  await btn('Calculated field').click();
  await label('Field name').fill('Profit');
  await label('First field').selectOption('Sales');await label('Second field').selectOption('Cost');
  await label('Operation').selectOption('Subtract');await btn('Create field').click();
  await label('Value').selectOption('Profit');await label('Visual type').selectOption('table');
  assert.deepEqual(await page.locator('.report-plot tbody tr').allTextContents(),['East25','West30']);
  await label('Drill down to').selectOption('Month');
  await btn('East',page.locator('.report-plot')).click();
  assert.deepEqual(await page.locator('.report-plot tbody tr').allTextContents(),['2026-01-0110','2026-01-0215']);
  await btn('Drill up to Region').click();await label('Drill down to').selectOption('');
  await btn('Add visual').click();await label('Visual type').selectOption('kpi');
  assert.equal(await page.locator('.report-kpi strong').textContent(),'130');
  await btn('East',page.locator('.report-plot')).click();
  assert.equal(await page.locator('.report-kpi strong').textContent(),'50');
  await page.locator('.report-clear-filter').click();
  await btn('Add filter rule').click();await label('Filter field').selectOption('Sales');
  await label('Condition').selectOption('Greater than');await label('Comparison value').fill('25');await btn('Apply filter').click();
  assert.equal(await page.locator('.report-kpi strong').textContent(),'110');
  await label('Page filter').selectOption('Region');await label('Filter value').selectOption({label:'West'});
  assert.equal(await page.locator('.report-kpi strong').textContent(),'80');
  await btn('Add report page').click();await btn('Add first visual').click();
  await label('Visual type').selectOption('line');await label('Series').selectOption('Month');
  await page.locator('.report-plot svg').waitFor();
  const vector=page.waitForEvent('download');await btn('Export visual').click();
  assert.match(await readFile(await (await vector).path(),'utf8'),/<svg/);
  await btn('Data',editor).click();await label('Search data').fill('East');
  const csv=page.waitForEvent('download');await btn('Download data CSV').click();
  assert.equal((await readFile(await (await csv).path(),'utf8')).split('\r\n').length,3);
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  await btn('Save',editor).click();await btn('Back to files').click();await btn('Sales analysis').click();
  assert.equal(await page.locator('.report-kpi strong').textContent(),'80');
  await btn('Page 2').click();await page.locator('.report-plot svg').waitFor();
  await btn('Back to files').click();
  // The source reader loads the full saved workbook, including rows beyond the assistant's preview.
  await page.evaluate(async()=>{
    const lib=await chartLibrary('workbook'),book=lib.utils.book_new();
    const rows=[['Item','Price'],...Array.from({length:190},(_,i)=>['Item '+i,i+1])];
    lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet([['Header'],['First sheet']]),'Overview');
    lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet(rows),'Orders');
    const f=create('Sheet','Saved workbook'),key=crypto.randomUUID();
    await writeOfficeRevision(key,new Blob([lib.write(book,{type:'array',bookType:'xlsx'})]));
    save([...files,{...f,officeBlob:key,officeExtension:'xlsx'}]);
  });
  await btn('Saved workbook').click();await label('Worksheet').selectOption('Orders');await btn('Use worksheet').click();
  await label('Visual type').selectOption('kpi');
  assert.equal(await page.locator('.report-kpi strong').textContent(),'18,145');
  await btn('Refresh worksheet').click();await btn('Save',editor).click();await btn('Back to files').click();
  await nav('Chats');await btn('New assistant chat').click();
  const prompt=page.locator('#assistant-prompt');
  await prompt.fill('Summarize my first thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  await btn('New assistant conversation').click();
  await prompt.fill('List my second thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  if(page.url().startsWith('http') && await page.evaluate(()=>Boolean(window.betaAccount)))await page.evaluate(()=>betaFlush());
  await page.reload();await nav('Chats');await btn('Summarize my first thread',page.locator('#files')).click();
  assert.match(await page.locator('#assistant-thread').textContent(),/Summarize my first thread/);
  assert.doesNotMatch(await page.locator('#assistant-thread').textContent(),/List my second thread/);
  await btn('Close assistant').click();
  if (width<720) await page.locator('#sidebar-toggle').click();
  await btn('Resume List my second thread',page.locator('#nav')).click();
  assert.match(await page.locator('#assistant-thread').textContent(),/List my second thread/);
  assert.deepEqual(await page.evaluate(async()=>{
    const {manifest}=await inspectArchive(await makeWorkspaceBackup());
    return [manifest.files.filter(f=>f.type==='Chart').length,manifest.files.filter(f=>f.assistantChat).length];
  }),[2,2]);
  assert.deepEqual(errors,[]);
}
async function verifyPendingReply(browser,url) {
  const page=await browser.newPage();
  try {
    await page.route('**/api/assistant/models',r=>r.fulfill({json:{models:['test-model']}}));
    let release,started;
    const pending=new Promise(r=>{release=r;}),received=new Promise(r=>{started=r;});
    await page.route('**/api/assistant',async r=>{
      const request=r.request().postDataJSON();
      assert.equal(request.messages.at(-1).content,'Delayed first reply');
      started();await pending;await r.fulfill({json:{text:'Reply for the first conversation'}});
    });
    await page.goto(url);
    await page.locator('#assistant').click();
    await page.locator('#assistant-model').selectOption('test-model');
    await page.locator('#assistant-prompt').fill('Delayed first reply');
    await page.locator('#assistant-send').click();await received;
    await page.locator('#assistant-new').click();
    await page.locator('#assistant-model').selectOption('local');
    await page.locator('#assistant-prompt').fill('Summarize the second conversation');
    await page.locator('#assistant-send').click();
    release();
    await page.waitForFunction(()=>files.find(f=>f.name==='Delayed first reply').content.length===2);
    assert.doesNotMatch(await page.locator('#assistant-thread').innerText(),/Reply for the first/);
    await page.locator('#nav').getByRole('button',{name:'Resume Delayed first reply'}).click();
    assert.match(await page.locator('#assistant-thread').innerText(),/Reply for the first conversation/);
  }finally{await page.close();}
}

async function verifyAccount(browser) {
  const {createBetaHandler}=await import('../beta/server.mjs');
  const {issueInvite}=await import('../beta/database.mjs');
  const directory=await mkdtemp(join(tmpdir(),'synchronous-report-test-'));
  const server=createServer();
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  const origin='http://127.0.0.1:'+server.address().port;
  const {db,handler}=createBetaHandler({directory,origin,editorOrigin:'http://localhost:9980',env:{}});
  server.on('request',handler);
  async function sign(email,invite=true) {
    const page=await browser.newPage({viewport:{width:1440,height:900}});
    await page.goto(origin+'/beta/login'+(invite?'#invite='+issueInvite(db,email):''));
    await page.getByLabel('Email',{exact:true}).fill(email);
    await page.getByLabel('Password',{exact:true}).fill('interactive-beta-test-password');
    await page.getByRole('button',{name:invite?'Create beta account':'Sign in',exact:true}).click();
    await page.locator('#nav [data-view]').first().waitFor();
    return page;
  }
  try {
    const author=await sign('chart-owner@example.test');
    await verify(author,origin,1440);
    await author.evaluate(()=>openWorkspaceFile(create('Note','Account autosave check'),true));
    await author.getByRole('textbox',{name:'Content',exact:true}).fill('Saved between sign-ins');
    await author.waitForFunction(()=>files.some(f=>f.content==='Saved between sign-ins'));
    await author.getByRole('switch',{name:'Autosave'}).click();
    await author.getByRole('textbox',{name:'Content',exact:true}).fill('Unsaved before sign-out');
    await author.locator('#settings').click();
    const signOut=author.getByRole('button',{name:'Sign out',exact:true});
    await signOut.click();
    await author.getByRole('dialog',{name:'Discard unsaved changes?'}).getByRole('button',{name:'Cancel'}).click();
    await signOut.click();await author.getByRole('button',{name:'Discard',exact:true}).click();
    await author.waitForURL('**/beta/login');await author.close();
    const reopened=await sign('chart-owner@example.test',false);
    assert.equal(await reopened.evaluate(()=>files.find(f=>f.name==='Account autosave check')?.content),'Saved between sign-ins');
    await reopened.locator('#nav').getByRole('button',{name:'Charts',exact:true}).click();
    await reopened.getByRole('button',{name:'Sales analysis',exact:true}).click();
    assert.equal(await reopened.getByRole('switch',{name:'Autosave'}).getAttribute('aria-checked'),'false');
    assert.equal(await reopened.locator('.report-kpi strong').textContent(),'80');
    assert.equal(await reopened.locator('.assistant-history button').count(),2);
    await reopened.close();
    const separate=await sign('other-chart-owner@example.test');
    assert.equal(await separate.evaluate(()=>autosaveEnabled()),true);
    assert.equal(await separate.locator('.assistant-history button').count(),0);
    await separate.locator('#nav').getByRole('button',{name:'Charts',exact:true}).click();
    assert.equal(await separate.locator('#files tr').count(),0);
    await separate.close();
  }finally{server.closeAllConnections();await new Promise(r=>server.close(r));db.close();await rm(directory,{recursive:true,force:true});}
}
async function main(){
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=process.env.BETA_TEST_BROWSER==='webkit' ? await webkit.launch() : await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    for (const width of [1440,390]) {
      const page=await browser.newPage({viewport:{width,height:900}});
      await verify(page,'http://127.0.0.1:'+server.address().port,width);
      await page.close();console.log('Charts and assistant conversations passed at '+width+'px.');
    }
    await verifyPendingReply(browser,'http://127.0.0.1:'+server.address().port);
    await verifyAccount(browser);
    console.log('Delayed assistant replies, fresh signed-in sessions and account isolation passed.');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
}
if(require.main===module)main().catch(e=>{console.error(e);process.exitCode=1;});
module.exports={verify};
