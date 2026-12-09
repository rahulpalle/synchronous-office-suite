// Exercise Scout through the composer, then inspect the XLSX it downloaded.
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function run() {
  let server, browser;
  try {
    let url = process.env.SYNCHRONOUS_URL;
    if (!url) {
      const {createWorkspaceHandler} = await import('../server.mjs');
      server = createServer(createWorkspaceHandler({apiKey:'', models:[]}));
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      url = 'http://127.0.0.1:' + server.address().port;
    }
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page = await browser.newPage({viewport:{width:1550, height:940}});
    page.setDefaultTimeout(90000);
    await page.goto(url);
    await page.locator('#new').click();
    await page.getByRole('button', {name:'New Sheet',exact:true}).click();
    const editor = page.frameLocator('.office-frame');
    await editor.locator('#commands[aria-busy="false"]').waitFor();
    await page.getByLabel('File name', {exact:true}).fill('Scout pivot check');
    if (!await page.locator('#assistant-prompt').isVisible()) await page.locator('#assistant').click();
    await page.locator('#assistant-file').setInputFiles({name:'Prices.csv',mimeType:'text/csv',
      buffer:Buffer.from('Period,High,Low,Close\n1,125,80,105\n2,160,100,130\n4,110,70,90\n8,145,95,120')});
    await page.waitForFunction(() => assistantAttachments.size === 1);
    await page.locator('#assistant-prompt').fill('Build all chart types from a pivot table in this workbook. Group by Period and sum High, Low and Close. Change the first High from 125 to 175, refresh and export the XLSX.');
    const download = page.waitForEvent('download');
    await page.locator('#assistant-send').click();
    const file = await download;
    await page.waitForFunction(() => !assistantRequests.size);
    await editor.getByRole('button', {name:'Pivot charts',exact:true,pressed:true}).waitFor();
    const address = editor.getByLabel('Cell address');
    await address.fill('B7');
    await address.press('Enter');
    await page.waitForFunction(() => document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value === '590');
    assert.match(file.suggestedFilename(),/\.xlsx$/);
    await editor.getByRole('tab',{name:'Data',exact:true}).click();
    await editor.getByRole('button',{name:'Refresh Pivot Table',exact:true}).click();
    const refreshed=page.waitForEvent('download');
    await page.getByLabel('Export format',{exact:true}).selectOption('xlsx');
    await page.getByRole('button',{name:'Export',exact:true}).click();
    const bytes=await fs.readFile(await (await refreshed).path());
    const charts = await page.evaluate(async data => {
      const {CFB} = await chartLibrary('workbook');
      const zip = CFB.read(Uint8Array.from(data), {type:'array'});
      return zip.FullPaths.filter(k => /\/xl\/charts\/chart\d+\.xml$/.test(k)).map(k => {
        const doc = new DOMParser().parseFromString(new TextDecoder().decode(CFB.find(zip,k).content),'application/xml');
        const series = [...doc.querySelectorAll('plotArea ser')];
        const values = (s, role) => [...s.querySelectorAll(role+' pt > v')].map(n => Number(n.textContent));
        return {name:doc.querySelector('title t').textContent.split(' by ')[0],
          types:[...new Set(series.map(s=>s.parentNode.localName))], color:doc.documentElement.querySelector(':scope > spPr srgbClr')?.getAttribute('val'),
          pivot:doc.querySelector('pivotSource > name')?.textContent || doc.getElementsByTagNameNS('urn:synchronous:spreadsheet:pivot-chart:1','pivot')[0]?.getAttribute('name'),
          series:series.map(s=>({x:values(s,'xVal'),y:[...values(s,'yVal'),...values(s,'val')],size:values(s,'bubbleSize')}))};
      });
    }, [...bytes]);
    assert.deepEqual(charts.map(c=>c.name).sort(), ['Column','Bar','Line','Pie','Area','Radar','Combination','Scatter','Bubble','Stock'].sort());
    for (const chart of charts) {
      assert.equal(chart.color, '000000');
      assert.match(chart.pivot, /PivotchartsSummary$/);
      assert.deepEqual(chart.series[0].y, [175,160,110,145], chart.name);
      if (['Scatter','Bubble'].includes(chart.name)) assert.deepEqual(chart.series[0].x, [1,2,4,8]);
    }
    const bubble = charts.find(c=>c.name === 'Bubble');
    assert.equal(bubble.series.length, 1);
    assert.deepEqual(bubble.series[0].size, [80,100,70,95]);
    assert.deepEqual(charts.find(c=>c.name === 'Combination').types, ['barChart','lineChart']);
    assert.deepEqual(charts.find(c=>c.name === 'Stock').series.map(s=>s.y[0]), [175,80,105]);
    const deckDownload=page.waitForEvent('download');
    await page.locator('#assistant-prompt').fill('Build a PowerPoint from the charts in this workbook and export the deck.');
    await page.locator('#assistant-send').click();
    const deck=await deckDownload;
    assert.match(deck.suggestedFilename(),/\.pptx$/);
    const deckBytes=await fs.readFile(await deck.path());
    const slides=await page.evaluate(async data=>{
      const lib=await chartLibrary('workbook'),zip=lib.CFB.read(Uint8Array.from(data),{type:'array'});
      const parts=zip.FullPaths.map(path=>path.slice(path.indexOf('/')+1));
      const read=path=>new DOMParser().parseFromString(new TextDecoder().decode(lib.CFB.find(zip,'/'+path).content),'application/xml');
      const relPath=path=>path.replace(/([^/]+)$/,'_rels/$1.rels');
      const target=(path,rel)=>new URL(rel.getAttribute('Target'),'https://package.invalid/'+path).pathname.slice(1);
      return parts.filter(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a,b)=>Number(a.match(/(\d+)\.xml/)[1])-Number(b.match(/(\d+)\.xml/)[1])).map(path=>{
        const rel=[...read(relPath(path)).documentElement.children].find(el=>el.getAttribute('Type').endsWith('/chart'));
        if(!rel)return null;
        const chartPath=target(path,rel),chart=read(chartPath);
        const embedded=target(chartPath,read(relPath(chartPath)).documentElement.firstElementChild);
        const book=lib.read(lib.CFB.find(zip,'/'+embedded).content,{type:'array'});
        const series=chart.querySelector('plotArea ser');
        const ref=series.querySelector('val f, yVal f').textContent;
        const [sheet,range]=ref.split('!');
        const cell=book.Sheets[sheet.replace(/^'|'$/g,'')][range.split(':')[0].replaceAll('$','')];
        return {name:chart.querySelector('title t').textContent.split(' by ')[0],types:[...new Set([...chart.querySelectorAll('plotArea ser')].map(s=>s.parentNode.localName))],first:cell.v};
      });
    },[...deckBytes]);
    assert.equal(slides.length,11);
    assert.equal(slides[0],null);
    assert.deepEqual(slides.slice(1),charts.map(c=>({name:c.name,types:c.types,first:175})));
    console.log('Verified ten refreshed workbook charts and eleven PowerPoint slides with editable chart data.');
  } finally {
    await browser?.close();
    server?.close();
  }
}
run().catch(error=>{console.error(error);process.exitCode=1;});
