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
  await page.evaluate(async()=>{
    const file=files.find(item=>item.name==='Saved workbook');
    const lib=await chartLibrary('workbook');
    const book=lib.read(await (await savedOfficeBlob(file)).arrayBuffer(),{type:'array'});
    book.Sheets.Orders.B2.v=2;
    delete book.Sheets.Orders.B2.w;
    const key=crypto.randomUUID();
    await writeOfficeRevision(key,new Blob([lib.write(book,{type:'array',bookType:'xlsx'})]));
    save(files.map(item=>item.id===file.id?{...file,officeBlob:key}:item));
  });
  await btn('Data',editor).click();
  await page.getByText('Worksheet changed · refresh available',{exact:true}).waitFor();
  await btn('Refresh worksheet').click();
  await page.getByText('Worksheet snapshot up to date',{exact:true}).waitFor();
  await btn('Report',editor).click();
  assert.equal(await page.locator('.report-kpi strong').textContent(),'18,146');
  await btn('Save',editor).click();await btn('Back to files').click();
  await nav('Chats');await btn('New Scout chat').click();
  const prompt=page.locator('#assistant-prompt');
  await prompt.fill('Summarize my first thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  await btn('New Scout conversation').click();
  await prompt.fill('List my second thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  if(page.url().startsWith('http') && await page.evaluate(()=>Boolean(window.betaAccount)))await page.evaluate(()=>betaFlush());
  await page.reload();await nav('Chats');await btn('Summarize my first thread',page.locator('#files')).click();
  assert.match(await page.locator('#assistant-thread').textContent(),/Summarize my first thread/);
  assert.doesNotMatch(await page.locator('#assistant-thread').textContent(),/List my second thread/);
  await btn('Close Scout').click();
  assert.equal(await page.locator('#nav [data-thread]').count(),0);
  await page.locator('#assistant').click();
  const sidebar=page.getByRole('complementary',{name:'Scout sidebar',exact:true});
  const historyToggle=btn('Conversation history',sidebar);
  const findChat=btn('Search chats',sidebar);
  const library=page.locator('#assistant-library');
  await findChat.click();
  const searchChats=label('Search conversations');
  assert.ok(await searchChats.evaluate(input=>input===document.activeElement));
  const [drawer,panel,find,toggle,add]=await Promise.all(
    [sidebar,page.locator('#assistant-panel'),findChat,historyToggle,btn('New Scout conversation')].map(control=>control.boundingBox())
  );
  assert.ok(Math.abs(drawer.y-panel.y)<1 && Math.abs(drawer.height-panel.height)<1);
  assert.ok(find.x+find.width<=toggle.x && toggle.x-find.x-find.width<=6 && Math.abs(find.y-toggle.y)<1);
  assert.ok(drawer.x+drawer.width<=add.x);
  await searchChats.press('Escape');
  assert.equal(await library.isVisible(),false);
  assert.ok(await historyToggle.evaluate(button=>button===document.activeElement));
  await historyToggle.click();
  const recent=library.getByRole('region',{name:'Recents',exact:true});
  const starred=library.getByRole('region',{name:'Starred',exact:true});
  await btn('Actions for List my second thread',recent).click();
  await btn('Add to Starred',page.locator('#file-menu')).click();
  await btn('Resume List my second thread',starred).waitFor();
  await findChat.click();
  await searchChats.fill('second');
  await btn('Resume List my second thread',page.locator('#assistant-library')).click();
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
    await page.locator('#assistant-model-trigger').click();
    await page.locator('#assistant-model').selectOption('test-model');
    await page.locator('#assistant-model-trigger').click();
    await page.locator('#assistant-prompt').fill('Delayed first reply');
    await page.locator('#assistant-send').click();await received;
    await page.locator('#assistant-new').click();
    await page.locator('#assistant-model-trigger').click();
    await page.locator('#assistant-model').selectOption('local');
    await page.locator('#assistant-model-trigger').click();
    await page.locator('#assistant-prompt').fill('Summarize the second conversation');
    await page.locator('#assistant-send').click();
    release();
    await page.waitForFunction(()=>files.find(f=>f.name==='Delayed first reply').content.length===2);
    assert.doesNotMatch(await page.locator('#assistant-thread').innerText(),/Reply for the first/);
    await page.locator('#assistant-history-toggle').click();
    await page.locator('#assistant-library').getByRole('button',{name:'Resume Delayed first reply'}).click();
    assert.match(await page.locator('#assistant-thread').innerText(),/Reply for the first conversation/);
  }finally{await page.close();}
}

async function verifyLiveFeed(browser,origin) {
  const page=await browser.newPage();
  let amount=12,unavailable=false;
  try{
    await page.route(origin+'/report-fixture',route=>route.fulfill({
      status:unavailable?503:200,json:amount===null?[]:[{Category:'Sales',Amount:amount}]
    }));
    await page.goto(origin);
    const press=(name,root=page)=>root.getByRole('button',{name,exact:true}).click();
    const cell=value=>page.getByRole('cell',{name:String(value),exact:true});
    await press('Charts',page.locator('#nav'));
    await press('New chart');
    await press('Choose data');
    const source=page.getByRole('dialog',{name:'Data source'});
    await source.getByLabel('Live feed URL').fill(origin+'/report-fixture');
    await source.getByLabel('Feed format').selectOption('json');
    await press('Connect live feed',source);
    await press('Data');
    await cell(12).waitFor();
    await page.clock.install();
    await press('Automatic refresh');
    const settings=page.getByRole('dialog',{name:'Automatic refresh'});
    await settings.getByLabel('Refresh interval').selectOption('30');
    await press('Apply refresh interval',settings);
    const status=page.locator('.report-refresh-status');
    await status.getByText(/Last refreshed/).waitFor();
    amount=33;
    await page.clock.fastForward(31000);
    await cell(33).waitFor();
    unavailable=true;
    await page.clock.fastForward(31000);
    await status.getByText(/Refresh failed.*503/).waitFor();
    await cell(33).waitFor();
    unavailable=false;amount=null;
    await page.clock.fastForward(31000);
    await page.getByText('0 rows',{exact:true}).waitFor();
    amount=44;
    await page.clock.fastForward(31000);
    await cell(44).waitFor();
    await press('Automatic refresh');
    await press('Disconnect and keep snapshot',settings);
    await cell(44).waitFor();
    assert.equal(await page.getByRole('button',{name:'Refresh live feed',exact:true}).count(),0);
  }finally{await page.close();}
}

async function verifyChartGallery(page,url,width) {
  await page.goto(url);
  await page.evaluate(()=>{
    const report=Object.assign(newChartReport(),chartDataset([
      ['Region','Month','Sales','Cost'],
      ['North','Jan','10','4'],['North','Feb','20','8'],['East','Jan','15','6'],
      ['South','Jan','30','12'],['South','Feb','50','20'],['West','Feb','45','18']
    ]));
    report.pages[0].visuals.push(newReportVisual(report));
    save([...files,create('Chart','Visualization gallery',report)]);
    navigate('Charts');
  });
  await page.getByRole('button',{name:'Visualization gallery',exact:true}).click();
  const type=page.getByLabel('Visual type',{exact:true}), plot=page.locator('.report-card.is-selected .report-plot');
  const cases={stackBar:'bar',percentStack:'bar',step:'line',stackArea:'line',waterfall:'custom',pareto:'bar',solidPie:'pie',rose:'pie',
    funnel:'funnel',treemap:'treemap',sunburst:'sunburst',sankey:'sankey',dot:'scatter',heatmap:'heatmap',histogram:'bar',boxplot:'boxplot',
    radar:'radar',gauge:'gauge'};
  assert.equal(await type.locator('optgroup').count(),4);
  for(const [kind,renderedType] of Object.entries(cases)){
    await type.selectOption(kind);
    await plot.locator('svg').waitFor({timeout:6000});
    const series=await plot.evaluate(el=>window.echarts.getInstanceByDom(el).getOption().series[0]);
    assert.equal(series.type,renderedType,kind);
    assert.ok(series.data.length,kind+' has data');
    if(kind==='histogram')assert.equal(series.data.reduce((sum,point)=>sum+point.value,0),6);
    if(kind==='boxplot')assert.deepEqual(series.data[0].value,[10,12.5,15,17.5,20]);
  }
  await type.selectOption('column');
  if(width>720){
    const cost=page.locator('.report-field-tag').filter({hasText:'Cost'});
    await cost.dragTo(page.locator('[data-binding=y]'));
    assert.equal(await page.getByLabel('Value',{exact:true}).inputValue(),'Cost');
    await page.getByRole('button',{name:'Add visual',exact:true}).click();
    const cards=page.locator('.report-card');
    const ids=await cards.evaluateAll(items=>items.map(item=>item.dataset.visual));
    await cards.first().locator('header').dragTo(cards.last().locator('header'));
    assert.deepEqual(await cards.evaluateAll(items=>items.map(item=>item.dataset.visual)),[ids[1],ids[0]]);
    const inserted=await page.evaluate(async()=>{
      const report=activeEditor.readFile().content;
      const kinds=['stackBar','percentStack','stackArea','solidPie','histogram','boxplot'];
      const figures=kinds.map(kind=>{
        const visual=newReportVisual(report,kind);
        return reportOfficeVisual(visual,chartGroups(report,visual,report.rows));
      });
      const doc=create('Doc','Chart gallery export','');
      const bytes=await insertOfficeVisuals(doc,figures,nativeExport.Doc[3](doc));
      const archive=await readOfficeArchive(bytes);
      const part=async name=>(await archive.read(name,2*1024*1024)).text();
      const charts=await Promise.all(archive.names.filter(name=>/^word\/charts\/chart.*\.xml$/.test(name)).map(part));
      return {charts,doc:await part('word/document.xml')};
    });
    assert.equal(inserted.charts.length,5);
    assert.ok(inserted.charts.some(xml=>xml.includes('<c:barDir val="bar"/><c:grouping val="stacked"/>')));
    assert.ok(inserted.charts.some(xml=>xml.includes('<c:grouping val="percentStacked"/>')));
    assert.ok(inserted.charts.some(xml=>xml.includes('<c:areaChart><c:grouping val="stacked"/>')));
    assert.ok(inserted.charts.some(xml=>xml.includes('<c:pieChart>')));
    assert.ok(inserted.charts.some(xml=>xml.includes('<c:gapWidth val="0"/>')));
    assert.match(inserted.doc,/Lower quartile/);
  }
  await type.selectOption('boxplot');
  await page.getByRole('button',{name:'Save',exact:true}).click();
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
  await page.getByRole('button',{name:'Visualization gallery',exact:true}).click();
  assert.ok(await page.evaluate(()=>validChartReport(activeEditor.readFile().content)));
  assert.ok(await page.locator('.report-card small').getByText('Box plot',{exact:true}).count());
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
    await author.getByRole('tab',{name:'Account'}).click();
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
    await reopened.locator('#assistant').click();await reopened.locator('#assistant-history-toggle').click();
    assert.equal(await reopened.locator('#assistant-history-list section[aria-label="Recents"] [data-thread]').count(),2);
    assert.equal(await reopened.locator('#assistant-history-list section[aria-label="Starred"] [data-thread]').count(),1);
    await reopened.close();
    const separate=await sign('other-chart-owner@example.test');
    assert.equal(await separate.evaluate(()=>autosaveEnabled()),true);
    await separate.locator('#assistant').click();await separate.locator('#assistant-history-toggle').click();
    assert.equal(await separate.locator('#assistant-history-list [data-thread]').count(),0);
    await separate.locator('#assistant-close').click();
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
      await verifyChartGallery(page,'http://127.0.0.1:'+server.address().port,width);
      await page.close();console.log('Charts and assistant conversations passed at '+width+'px.');
    }
    await verifyPendingReply(browser,'http://127.0.0.1:'+server.address().port);
    await verifyLiveFeed(browser,'http://127.0.0.1:'+server.address().port);
    await verifyAccount(browser);
    console.log('Delayed assistant replies, fresh signed-in sessions and account isolation passed.');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
}
if(require.main===module)main().catch(e=>{console.error(e);process.exitCode=1;});
module.exports={verify};
