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
  assert.deepEqual(await page.locator('#nav [data-view]').evaluateAll(ns=>ns.map(n=>n.title).slice(ns.findIndex(n=>n.title==='Docs')).slice(0,5)),['Docs','Slides','Sheets','Charts','Notes']);
  await nav('Charts');
  for (const view of ['Grid view','List view']) {
    await btn(view).click();
    assert.equal(await page.getByRole('heading',{name:'Start from a worksheet'}).count(),0);
    assert.equal(await btn('Weekly metrics').count(),0);
  }
  await btn('New chart').click();await btn('Choose data').click();
  await label('Workspace sheet').selectOption({label:'Weekly metrics'});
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
  await btn('New chart').click();await btn('Choose data').click();
  await label('Workspace sheet').selectOption({label:'Saved workbook'});
  await label('Worksheet').selectOption('Orders');await btn('Use worksheet').click();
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
  await nav('Chats');await btn('New chat').click();await btn('New Scout chat').click();
  const prompt=page.locator('#assistant-prompt');
  await prompt.fill('Summarize my first thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  await btn('New Scout conversation').click();
  await prompt.fill('Summarize my second thread');await prompt.press('Enter');
  await page.locator('.assistant-assistant').waitFor();
  await btn('Close Scout').click();
  if(page.url().startsWith('http') && await page.evaluate(()=>Boolean(window.betaAccount)))await page.evaluate(()=>betaFlush());
  await page.reload();await nav('Chats');await btn('Summarize my first thread',page.locator('#files')).click();
  assert.match(await page.locator('#assistant-thread').textContent(),/Summarize my first thread/);
  assert.doesNotMatch(await page.locator('#assistant-thread').textContent(),/Summarize my second thread/);
  await btn('Close Scout').click();
  assert.equal(await page.locator('#nav [data-thread]').count(),0);
  await page.locator('#assistant').click();
  const sidebar=page.getByRole('complementary',{name:'Scout sidebar',exact:true});
  const historyToggle=btn('Conversation history',sidebar);
  const findChat=btn('Search chats',sidebar);
  const library=page.locator('#assistant-library');
  assert.equal(await findChat.isVisible(),false);
  await historyToggle.click();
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
  const allChats=library.getByRole('region',{name:'Chats',exact:true});
  assert.equal(await allChats.evaluate(section=>section.previousElementSibling.getAttribute('aria-label')),'Folders');
  assert.equal(await allChats.locator('[data-thread]').count(),2);
  await btn('Actions for Summarize my second thread',recent).click();
  await btn('Add to Starred',page.locator('#file-menu')).click();
  await btn('Resume Summarize my second thread',starred).waitFor();
  await findChat.click();
  await searchChats.fill('second');
  await btn('Resume Summarize my second thread',page.locator('#assistant-library')).click();
  assert.match(await page.locator('#assistant-thread').textContent(),/Summarize my second thread/);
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
    await page.locator('#assistant-model-options').getByRole('button',{name:'test-model',exact:true}).click();
    await page.locator('#assistant-prompt').fill('Delayed first reply');
    await page.locator('#assistant-send').click();await received;
    await page.locator('#assistant-new').click();
    await page.getByRole('button',{name:'Workspace settings',exact:true}).click();
    await page.locator('#settings-dialog').getByRole('tab',{name:'Scout'}).click();
    await page.locator('#settings-model').selectOption('local');
    await page.getByRole('button',{name:'Close settings'}).click();
    await page.locator('#assistant-prompt').fill('Summarize the second conversation');
    await page.locator('#assistant-send').click();
    release();
    await page.waitForFunction(()=>files.find(f=>f.name==='Delayed first reply').content.length===2);
    assert.doesNotMatch(await page.locator('#assistant-thread').innerText(),/Reply for the first/);
    await page.locator('#assistant-history-toggle').click();
    await page.locator('#assistant-library').getByRole('region',{name:'Chats',exact:true}).getByRole('button',{name:'Resume Delayed first reply'}).click();
    assert.match(await page.locator('#assistant-thread').innerText(),/Reply for the first conversation/);
  }finally{await page.close();}
}

async function verifyLiveFeed(browser,origin) {
  const page=await browser.newPage();
  let amount=12,unavailable=false;
  try{
    await page.route(origin+'/report-fixture',route=>route.fulfill({
      status:unavailable?503:200,json:amount===null?[]:[{Category:' Sales ',Amount:amount,Units:2}]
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
    await press('Prepare data');
    const prep=page.getByRole('dialog',{name:'Prepare data'});
    await prep.getByLabel('Operation',{exact:true}).selectOption('Uppercase');
    await prep.getByLabel('Field',{exact:true}).selectOption('Category');
    await press('Add step',prep);
    await prep.getByLabel('Operation',{exact:true}).selectOption('Trim whitespace');
    await press('Add step',prep);
    await press('Apply preparation',prep);
    await press('Measures');
    const measures=page.getByRole('dialog',{name:'Measures'});
    await measures.getByLabel('Measure name').fill('Amount per unit');
    await measures.getByLabel('First field').selectOption('Amount');
    await measures.getByLabel('Second field').selectOption('Units');
    await press('Add measure',measures);
    await press('Apply measures',measures);
    await page.getByLabel('Visual type').selectOption('kpi');
    await page.getByLabel('Calculated measure').selectOption({label:'Amount per unit'});
    await page.locator('.report-kpi strong').getByText('6',{exact:true}).waitFor();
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
    await cell('SALES').waitFor();
    await press('Report');
    await page.locator('.report-kpi strong').getByText('16.5',{exact:true}).waitFor();
    await press('Data');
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
    assert.ok(await page.evaluate(()=>validChartReport(activeEditor.readFile().content)));
    await press('Automatic refresh');
    await press('Disconnect and keep snapshot',settings);
    await cell(44).waitFor();
    assert.equal(await page.getByRole('button',{name:'Refresh live feed',exact:true}).count(),0);
  }finally{await page.close();}
}

async function verifyOHLC(browser,origin){
  const page=await browser.newPage();
  try{
    await page.goto(origin);
    const click=(name,root=page)=>root.getByRole('button',{name,exact:true}).click();
    await click('Charts',page.locator('#nav'));await click('New chart');await click('Choose data');
    await page.getByLabel('CSV file').setInputFiles({name:'prices.csv',mimeType:'text/csv',
      buffer:Buffer.from('Date,Open,High,Low,Close\nQ1,100,120,95,115\nQ1,115,130,110,125\nQ2,125,129,105,110')});
    await click('Chart gallery');
    const gallery=page.getByRole('dialog',{name:'Chart gallery'});
    await gallery.getByLabel('Search chart types').fill('OHLC');
    await gallery.locator('svg').last().waitFor();
    await click('Insert chart',gallery);
    assert.equal(await page.getByLabel('Open field',{exact:true}).inputValue(),'Open');
    const plot=page.locator('.report-card.is-selected .report-plot');
    await plot.locator('svg').waitFor();
    const data=await plot.evaluate(el=>echarts.getInstanceByDom(el).getOption().series[0]);
    assert.equal(data.type,'candlestick');
    assert.deepEqual(data.data.map(p=>p.value),[[100,125,95,130],[125,110,105,129]]);
    const download=page.waitForEvent('download');await click('Export visual values');
    const csv=await readFile(await (await download).path(),'utf8');
    assert.deepEqual(csv.split('\r\n')[1],'"Q1","100","130","95","125"');
    await page.getByLabel('Visual type',{exact:true}).selectOption('waterfall');
    for(const [type,root] of [['Slide','ppt'],['Doc','word']]){
      await click('Insert into Office');
      const insert=page.getByRole('dialog',{name:'Insert into Office'});
      assert.equal(await insert.getByLabel('Insert as').inputValue(),'native');
      await insert.getByLabel('Insert as').selectOption('image');
      await insert.getByLabel('Destination').selectOption(type);
      const name='Price waterfall '+type;
      await insert.getByLabel('File name').fill(name);await click('Insert',insert);
      await insert.getByRole('button',{name:'Open '+name}).waitFor();
      const embedded=await page.evaluate(async({name,root})=>{
        const pkg=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name===name)));
        const path=pkg.names.find(path=>path.startsWith(root+'/media/chart') && path.endsWith('.png'));
        const bitmap=await createImageBitmap(await pkg.read(path,4*1024*1024));
        const main=root==='ppt'?'ppt/slides/slide2.xml':'word/document.xml';
        const doc=new DOMParser().parseFromString(await (await pkg.read(main,2*1024*1024)).text(),'application/xml');
        const relpath=main.replace(/([^/]+)$/,'_rels/$1.rels');
        const rels=new DOMParser().parseFromString(await (await pkg.read(relpath,2*1024*1024)).text(),'application/xml');
        const link=doc.getElementsByTagNameNS('*','blip')[0].getAttributeNS(officeRelationships,'embed');
        const rel=[...rels.documentElement.children].find(node=>node.getAttribute('Id')===link);
        return [bitmap.width,bitmap.height,doc.getElementsByTagNameNS('*','parsererror').length,
          new URL(rel.getAttribute('Target'),'https://package.test/'+main).pathname==='/'+path];
      },{name,root});
      assert.deepEqual(embedded,[1800,980,0,true]);
      await click('Close dialog',insert);
    }
    await page.getByLabel('Visual type',{exact:true}).selectOption('candlestick');
    const checks=await page.evaluate(async()=>{
      const file=activeEditor.readFile(),report=file.content,v=report.pages[0].visuals.at(-1);
      const points=chartGroups(report,v,report.rows),figure=reportOfficeVisual(v,points);
      const exported={};
      for(const [type,dir] of [['Doc','word'],['Slide','ppt']]){
        const file=create(type,'Stock review');
        const pkg=await readOfficeArchive(await insertOfficeVisuals(file,[figure],nativeExport[type][3](file)));
        const part=pkg.names.find(path=>path.startsWith(dir+'/charts/chart') && path.endsWith('.xml'));
        const doc=new DOMParser().parseFromString(await (await pkg.read(part,2*1024*1024)).text(),'application/xml');
        exported[type]=[doc.getElementsByTagNameNS('*','stockChart').length,
          [...doc.getElementsByTagNameNS('*','tx')].flatMap(tx=>[...tx.getElementsByTagNameNS('*','v')].map(v=>v.textContent))];
      }
      return {exported,valid:validChartReport(report),issue:reportPlotIssue(v,chartGroups(report,v,[['Q3','1','0','2','4']]))};
    });
    for(const [count,series] of Object.values(checks.exported)){assert.equal(count,1);assert.deepEqual(series,['Open','High','Low','Close']);}
    assert.ok(checks.valid);assert.match(checks.issue,/between low and high/);
    await page.getByLabel('File name').fill('Quarterly prices');await click('Save');await click('Back to files');await click('Quarterly prices');
    assert.equal(await page.getByText('Candlestick (OHLC)',{exact:true}).filter({visible:true}).count()>0,true);
  }finally{await page.close();}
}

async function verifyReshape(browser,origin) {
  const page=await browser.newPage();
  try {
    await page.goto(origin);
    const press=(name,root=page)=>root.getByRole('button',{name,exact:true}).click();
    await press('Charts',page.locator('#nav'));
    await press('New chart');
    await press('Choose data');
    await page.getByLabel('CSV file').setInputFiles({name:'quarters.csv',mimeType:'text/csv',
      buffer:Buffer.from('Region,Q1,Q2\nEast,12,20\nWest,30,50')});
    await page.getByRole('dialog',{name:'Data source'}).waitFor({state:'hidden'});
    await page.getByLabel('File name').fill('Reshaped quarters');
    await press('Prepare data');
    const prep=page.getByRole('dialog',{name:'Prepare data'});
    await prep.getByLabel('Operation',{exact:true}).selectOption('Unpivot columns');
    await prep.getByLabel('Columns to unpivot').selectOption(['Q1','Q2']);
    await prep.getByLabel('Output label field').fill('Quarter');
    await prep.getByLabel('Output value field').fill('Revenue');
    await press('Add step',prep);
    await prep.getByText('4 rows after preparation').waitFor();
    await press('Apply preparation',prep);
    await page.getByLabel('Page filter',{exact:true}).selectOption('Region');
    await page.getByLabel('Filter value',{exact:true}).selectOption({label:'East'});
    await press('Bookmarks');
    const bookmarks=page.getByRole('dialog',{name:'Report bookmarks'});
    await bookmarks.getByLabel('Bookmark name').fill('East only');
    await press('Save current view',bookmarks);
    await bookmarks.getByText('Bookmark saved.').waitFor();
    await press('Close dialog',bookmarks);
    await page.getByLabel('Filter value',{exact:true}).selectOption({label:'West'});
    await press('Save');
    await page.waitForFunction(()=>files.some(file=>file.name==='Reshaped quarters' && file.content.preparation?.length===1));
    await press('Back to files');
    await press('Reshaped quarters');
    assert.deepEqual(await page.evaluate(()=>{
      const {prepBase,columns,rows}=activeEditor.readFile().content;
      return [prepBase.columns,columns,rows];
    }),[['Region','Q1','Q2'],['Region','Quarter','Revenue'],[
      ['East','Q1','12'],['East','Q2','20'],['West','Q1','30'],['West','Q2','50']
    ]]);
    await press('Bookmarks');
    await press('East only',bookmarks);
    assert.equal(await page.getByLabel('Filter value',{exact:true}).locator('option:checked').textContent(),'East');
    await press('Prepare data');
    await press('Remove step 1',prep);
    await prep.getByText('2 rows after preparation').waitFor();
    await press('Apply preparation',prep);
    assert.deepEqual(await page.evaluate(()=>activeEditor.readFile().content.columns),['Region','Q1','Q2']);
    const calculations=await page.evaluate(()=>{
      const columns=['Group','Value','Weight'];
      const rows=[['A','10','1'],['A','30','3'],['B','100','0']];
      const report={columns,measures:[{id:'weighted',name:'Weighted',operation:'Weighted average',left:'Value',right:'Weight'},
        {id:'p75',name:'P75',operation:'Percentile',left:'Value',right:'',percentile:75}]};
      return ['weighted','p75'].map(measure=>chartGroups(report,{kind:'column',x:'Group',measure},rows).map(point=>point.value));
    });
    assert.deepEqual(calculations,[[25,null],[25,100]]);
    const joined=await page.evaluate(()=>joinedReportData({columns:['ID','Value'],rows:[['A','1'],['B','2']]},
      {columns:['ID','Owner'],rows:[['A','Ann'],['C','Cody']]},
      {left:'ID',right:'ID',mode:'full',uniqueRight:true,fields:[{from:'Owner',to:'Owner'}]}));
    assert.deepEqual(joined.rows,[['A','1','Ann'],['B','2',''],['C','','Cody']]);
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
  const cases={column:'bar',bar:'bar',stack:'bar',line:'line',area:'line',pie:'pie',scatter:'scatter',
    percentBar:'bar',percentArea:'line',stackBar:'bar',percentStack:'bar',step:'line',stackArea:'line',combo:'bar',waterfall:'custom',pareto:'bar',solidPie:'pie',rose:'pie',
    funnel:'funnel',treemap:'treemap',sunburst:'sunburst',sankey:'sankey',dot:'scatter',heatmap:'heatmap',histogram:'bar',boxplot:'boxplot',
    radar:'radar',gauge:'gauge',bubble:'scatter'};
  assert.equal(await type.locator('optgroup').count(),4);
  for(const [kind,renderedType] of Object.entries(cases)){
    await type.selectOption(kind);
    if(kind==='boxplot')await page.getByLabel('Category',{exact:true}).selectOption('Region');
    await plot.locator('svg').waitFor({timeout:6000});
    const series=await plot.evaluate(el=>window.echarts.getInstanceByDom(el).getOption().series[0]);
    assert.equal(series.type,renderedType,kind);
    assert.ok(series.data.length,kind+' has data');
    if(['percentStack','percentArea','percentBar'].includes(kind)){
      await page.getByLabel('Series',{exact:true}).selectOption('Month');
      await plot.locator('svg').waitFor();
      const normalized=await plot.evaluate((el,horizontal)=>{
        const option=echarts.getInstanceByDom(el).getOption(),axis=horizontal?option.xAxis:option.yAxis;
        return {max:axis[0].max,sums:option.series[0].data.map((_,i)=>option.series.reduce((sum,s)=>sum+s.data[i].value,0))};
      },kind==='percentBar');
      assert.equal(normalized.max,1);assert.ok(normalized.sums.every(total=>Math.abs(total-1)<1e-8));
      await page.getByLabel('Series',{exact:true}).selectOption('');
    }
    if(kind==='combo')assert.equal(await plot.evaluate(el=>window.echarts.getInstanceByDom(el).getOption().series[1].type),'line');
    if(kind==='bubble')assert.ok(series.data.every(point=>point.value.length===3 && point.value[2]>0));
    if(kind==='histogram')assert.equal(series.data.reduce((sum,point)=>sum+point.value,0),6);
    if(kind==='boxplot')assert.deepEqual(series.data[0].value,[10,12.5,15,17.5,20]);
  }
  const pages=page.getByRole('navigation',{name:'Report pages'});
  const viewport=await page.evaluate(()=>innerHeight);
  for(const section of ['Data','Report']){
    await page.getByRole('button',{name:section,exact:true}).click();
    const bounds=await pages.boundingBox();
    assert.ok(bounds && Math.abs(viewport-bounds.y-bounds.height)<=2,section+' page strip at bottom');
  }
  await pages.getByRole('button',{name:'Duplicate report page'}).click();
  assert.equal(await pages.locator('[aria-current=page]').innerText(),'Page 1 copy');
  assert.ok(await pages.locator('.report-page-tabs').evaluate(strip=>strip.scrollWidth<=strip.clientWidth+1),'Two short page names fit side by side');
  const pageTabs=pages.locator('.report-page-tabs button');
  if(width>720)await pageTabs.last().dragTo(pageTabs.first());
  else await pageTabs.last().press('Alt+ArrowLeft');
  assert.deepEqual(await pageTabs.allTextContents(),['Page 1 copy','Page 1']);
  await pages.locator('[aria-current=page]').press('Alt+ArrowRight');
  assert.deepEqual(await pageTabs.allTextContents(),['Page 1','Page 1 copy']);
  await pages.locator('[aria-current=page]').press('Home');
  assert.equal(await pages.locator('[aria-current=page]').innerText(),'Page 1');
  await pages.locator('[aria-current=page]').press('End');
  await pages.getByRole('button',{name:'Remove report page'}).click();
  assert.equal(await pages.locator('[aria-current=page]').innerText(),'Page 1');
  await page.getByRole('button',{name:'Chart gallery',exact:true}).click();
  const gallery=page.getByRole('dialog',{name:'Chart gallery'});
  const search=gallery.getByRole('searchbox'),kinds=gallery.getByLabel('Chart types',{exact:true});
  const available=await kinds.locator('option').evaluateAll(options=>options.map(option=>option.value).sort());
  assert.deepEqual(available,[...Object.keys(cases),'candlestick','table','kpi'].sort());
  await search.fill('unmatched');
  assert.equal(await gallery.getByRole('button',{name:'Insert chart'}).isDisabled(),true);
  await search.fill('100% stacked area');
  await gallery.locator('.report-gallery-preview svg').waitFor();
  await gallery.getByRole('button',{name:'Insert chart'}).click();
  assert.equal(await type.inputValue(),'percentArea');
  await page.getByRole('button',{name:'Remove visual',exact:true}).click();
  await type.selectOption('column');
  await page.getByLabel('Category',{exact:true}).selectOption('Region');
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
  if(width>720){
    const click=(name,root=page)=>root.getByRole('button',{name,exact:true}).click();
    await type.selectOption('line');
    await page.getByLabel('Category',{exact:true}).selectOption('Region');
    await page.getByLabel('Value',{exact:true}).selectOption('Sales');
    await click('Format visual');
    const format=page.getByRole('dialog',{name:'Format visual'});
    await format.getByLabel('Legend position').selectOption('Top');
    await format.getByLabel('Data labels').selectOption('Values');
    await format.getByLabel('Horizontal axis title').fill('Sales region');
    await format.getByLabel('Vertical axis title').fill('Total sales');
    await format.getByLabel('Value axis minimum').fill('0');
    await format.getByLabel('Value axis maximum').fill('100');
    await format.getByLabel('Grid lines').selectOption('false');
    await format.getByLabel('Zoom slider').selectOption('true');
    await click('Apply formatting',format);
    await click('Analytics');
    const analytics=page.getByRole('dialog',{name:'Chart analytics'});
    await analytics.getByLabel('Reference type').selectOption('Median');
    await click('Add reference',analytics);
    await analytics.getByLabel('Reference type').selectOption('Band');
    await analytics.getByLabel('Reference label').fill('Target range');
    await analytics.getByLabel('Reference value').fill('20');
    await analytics.getByLabel('Band upper value').fill('60');
    await click('Add reference',analytics);
    await analytics.getByLabel('Trend overlay').selectOption('Moving average');
    await analytics.getByLabel('Moving average period').fill('2');
    await click('Apply analytics',analytics);
    await plot.locator('svg').waitFor();
    const rendered=await plot.evaluate(el=>{
      const opts=echarts.getInstanceByDom(el).getOption(),series=opts.series[0];
      return {titles:[opts.xAxis[0].name,opts.yAxis[0].name],bounds:[opts.yAxis[0].min,opts.yAxis[0].max],
        grid:opts.yAxis[0].splitLine.show,labels:series.label.show,zoom:opts.dataZoom.some(item=>item.type==='slider'),
        median:opts.series.find(s=>s.markLine).markLine.data[0].yAxis,band:opts.series.find(s=>s.markArea).markArea.data[0].map(item=>item.yAxis),
        overlay:opts.series.find(item=>item.name==='Moving average').data};
    });
    assert.deepEqual(rendered,{titles:['Sales region','Total sales'],bounds:[0,100],grid:false,labels:true,zoom:true,
      median:37.5,band:[20,60],overlay:[null,22.5,47.5,62.5]});
    const referenceLayout=await plot.evaluate(el=>{
      const chart=echarts.getInstanceByDom(el);
      const gridTop=el.getBoundingClientRect().top+chart.getModel().getComponent('grid').coordinateSystem.getRect().y;
      const labels=[...el.querySelectorAll('svg text')].filter(node=>['Median · 37.5','Target range'].includes(node.textContent));
      const series=chart.getOption().series;
      chart.dispatchAction({type:'legendToggleSelect',name:series[0].name});
      const color=series.find(item=>item.markLine).markLine.data[0].lineStyle.color;
      const referenceVisible=[...el.querySelectorAll('svg path[stroke-dasharray]')].some(path=>
        path.getAttribute('stroke')===color && path.getBBox().width>80);
      chart.dispatchAction({type:'legendToggleSelect',name:series[0].name});
      return {labels:labels.map(node=>node.textContent).sort(),above:labels.every(node=>node.getBoundingClientRect().bottom<gridTop),
        referenceVisible,exported:chart.renderToSVGString().includes('Target range')};
    });
    assert.deepEqual(referenceLayout,{labels:['Median · 37.5','Target range'],above:true,referenceVisible:true,exported:true});
    async function addRule(op,value){
      await click('Add visual filter');
      const filter=page.getByRole('dialog',{name:'Add visual filter'});
      await filter.getByLabel('Filter field').selectOption('Region');
      await filter.getByLabel('Condition').selectOption(op);
      await filter.getByLabel('Comparison value').fill(value);
      await click('Apply filter',filter);
    }
    await addRule('Equals','West');
    await addRule('Contains','sou');
    await page.getByLabel('Match visual filters').selectOption('any');
    await plot.locator('svg').waitFor();
    assert.deepEqual(await plot.evaluate(el=>{
      const opts=echarts.getInstanceByDom(el).getOption();
      return [opts.xAxis[0].data,opts.series.find(s=>s.markLine).markLine.data[0].yAxis];
    }),[['South','West'],62.5]);
    assert.ok(await page.evaluate(()=>{
      const report=activeEditor.readFile().content,page=report.pages[0],rows=chartFilteredRows(report,page);
      return rows.length===6 && page.visuals.slice(1).every(visual=>!visual.filters);
    }));
    await click('Save');
    await click('Back to files');
    await click('Visualization gallery');
    assert.ok(await page.evaluate(()=>{
      const report=activeEditor.readFile().content;
      return validChartReport(report) && report.pages[0].visuals.some(visual=>visual.appearance?.maximum===100 &&
        visual.filterMode==='any' && visual.filters?.length===2 &&
        visual.analytics?.references.some(reference=>reference.type==='Band'));
    }));
  }
}

async function verifyAdvancedAnalytics(page,url) {
  await page.goto(url);
  await page.evaluate(()=>{
    const rows=[['Month','Region','Sales','Lower','Upper']];
    for(let i=0;i<8;i++)for(const region of ['East','West']){
      const value=region==='West'?20+i*2:i===5?80:10;
      rows.push(['2026-0'+(i+1),region,value,value-2,value+3]);
    }
    const report=Object.assign(newChartReport(),chartDataset(rows));
    report.pages[0].visuals.push({...newReportVisual(report,'line'),x:'Month',y:'Sales',series:''});
    save([...files,create('Chart','Advanced analytics',report)]);navigate('Charts');
  });
  const click=(name,root=page)=>root.getByRole('button',{name,exact:true}).click();
  await click('Advanced analytics');
  await click('Analytics');
  const analytics=page.getByRole('dialog',{name:'Chart analytics'});
  await analytics.getByLabel('Show forecast').check();
  await analytics.getByLabel('Forecast periods').fill('2');
  await analytics.getByLabel('Detect anomalies').check();
  await analytics.getByLabel('Anomaly lookback').fill('5');
  await click('Apply analytics',analytics);
  await click('Error bars');
  const error=page.getByRole('dialog',{name:'Error bars'});
  await error.getByLabel('Interval source').selectOption('Fields');
  await error.getByLabel('Lower bound field').selectOption('Lower');
  await error.getByLabel('Upper bound field').selectOption('Upper');
  await error.getByLabel('Combine bounds').selectOption('Sum');
  await click('Apply error bars',error);
  await click('Small multiples');
  const facets=page.getByRole('dialog',{name:'Small multiples'});
  await facets.getByLabel('Split by').selectOption('Region');
  await click('Apply small multiples',facets);
  const panels=page.locator('.report-facet');
  await panels.nth(1).locator('svg').waitFor();
  assert.deepEqual(await panels.locator('h3').allTextContents(),['East','West']);
  const results=await panels.locator('.report-plot').evaluateAll(plots=>plots.map(el=>{
    const chart=echarts.getInstanceByDom(el),opts=chart.getOption();
    const visible=name=>chart.getModel().getSeries().some(series=>series.type==='series.custom' && series.name===name &&
      Boolean(series.getData().getItemGraphicEl(0)));
    return {bounds:[opts.yAxis[0].min,opts.yAxis[0].max],categories:opts.xAxis[0].data.slice(-2),
      forecast:opts.series.find(item=>item.name==='Forecast' && item.type==='line').data.slice(-2).map(item=>item.value[1]),
      interval:opts.series.find(item=>item.name==='Error bars').data[0].value.slice(1,3),
      anomaly:opts.series.find(item=>item.name==='Anomalies')?.data[0]?.category || null,
      rendered:[visible('Forecast'),visible('Error bars')]};
  }));
  assert.equal(results[0].anomaly,'2026-06');
  assert.equal(results[1].anomaly,null);
  assert.deepEqual(results[1].categories,['2026-09','2026-10']);
  assert.deepEqual(results[1].forecast,[36,38]);
  assert.deepEqual(results[1].interval,[18,23]);
  assert.deepEqual(results[0].bounds,results[1].bounds);
  assert.ok(results[0].bounds[1]>=83);
  assert.deepEqual(results.map(item=>item.rendered),[[true,true],[true,true]]);
  const exported=page.waitForEvent('download');await click('Export visual');
  const svg=await readFile(await (await exported).path(),'utf8');
  assert.deepEqual(await page.evaluate(svg=>{
    const xml=new DOMParser().parseFromString(svg,'image/svg+xml');
    return [xml.querySelectorAll('parsererror').length,xml.querySelectorAll('svg').length,
      ...[...xml.documentElement.children].filter(el=>el.localName==='text').map(el=>el.textContent)];
  },svg),[0,3,'East','West']);
  const raster=page.waitForEvent('download');await click('Export PNG');
  const png=await readFile(await (await raster).path());
  assert.equal(png.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
  assert.ok(png.readUInt32BE(16)>100 && png.readUInt32BE(20)>100);
  const values=page.waitForEvent('download');await click('Export visual values');
  assert.match(await readFile(await (await values).path(),'utf8'),/"West","2026-01","","20","18","23"/);
  await click('Save');await click('Back to files');await click('Advanced analytics');
  assert.deepEqual(await panels.locator('h3').allTextContents(),['East','West']);
  assert.ok(await page.evaluate(()=>{
    const report=activeEditor.readFile().content,[visual]=report.pages[0].visuals;
    return validChartReport(report) && visual.analytics.forecast===2 && visual.analytics.anomaly.window===5 &&
      visual.errorBars.lower==='Lower' && visual.facets.field==='Region' &&
      reportFutureCategories(['2026-01-01','2026-01-08','2026-01-15','2026-01-22'],1)[0]==='2026-01-29' &&
      reportFutureCategories(['2026-01-31','2026-02-28','2026-03-31','2026-04-30'],1)[0]==='2026-05-31' &&
      Math.abs(reportForecast([10,21,12,23,14,25],2,2)[1][1]-27)<1e-9 &&
      reportFutureCategories(['2026-01','2026-02','2026-04','2026-05'],1)===null;
  }));
  if(page.viewportSize().width>720){
    await click('Insert into Office');
    const office=page.getByRole('dialog',{name:'Insert into Office'});
    await office.getByLabel('Destination').selectOption('Slide');
    await office.getByLabel('File name').fill('Analytics comparison');
    await click('Insert',office);
    await office.getByRole('button',{name:'Open Analytics comparison',exact:true}).waitFor();
    assert.deepEqual(await page.evaluate(async()=>{
      const presentation=files.find(file=>file.name==='Analytics comparison');
      const workbook=await chartLibrary('workbook');
      const archive=workbook.CFB.read(new Uint8Array(await (await savedOfficeBlob(presentation)).arrayBuffer()),{type:'array'});
      const decoder=new TextDecoder();
      return archive.FullPaths.filter(path=>/\/ppt\/charts\/chart[a-f0-9]{32}\.xml$/.test(path)).map(path=>{
        const xml=new DOMParser().parseFromString(decoder.decode(workbook.CFB.find(archive,path).content),'text/xml');
        return xml.getElementsByTagNameNS('*','title')[0]?.textContent?.trim().split(' · ').at(-1);
      }).sort();
    }),['East','West']);
  }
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
    await separate.locator('#assistant').click();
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
      await verifyAdvancedAnalytics(page,'http://127.0.0.1:'+server.address().port);
      await page.close();console.log('Charts and assistant conversations passed at '+width+'px.');
    }
    await verifyPendingReply(browser,'http://127.0.0.1:'+server.address().port);
    await verifyLiveFeed(browser,'http://127.0.0.1:'+server.address().port);
    await verifyOHLC(browser,'http://127.0.0.1:'+server.address().port);
    await verifyReshape(browser,'http://127.0.0.1:'+server.address().port);
    await verifyAccount(browser);
    console.log('Delayed assistant replies, fresh signed-in sessions and account isolation passed.');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
}
if(require.main===module)main().catch(e=>{console.error(e);process.exitCode=1;});
module.exports={verify};
