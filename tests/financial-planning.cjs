const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

(async()=>{
  let server,browser;
  try{
    let url=process.env.WORKSPACE_TEST_URL;
    if(!url){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      url='http://127.0.0.1:'+server.address().port;
    }
    const out=process.env.FINANCE_OUTPUT;
    if(out)await fs.mkdir(out,{recursive:true});
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage({viewport:{width:1540,height:1000},deviceScaleFactor:1});
    page.setDefaultTimeout(20000);
    const errors=[];page.on('pageerror',e=>errors.push(e.message));
    const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true});
    const frame=page.frameLocator('.office-frame');
    const ready=()=>frame.locator('#commands[aria-busy="false"]').waitFor({timeout:120000});
    const shot=async(name)=>{if(out)await page.screenshot({path:path.join(out,name+'.png')});};
    const back=()=>button('Back to files').click();
    const open=name=>button(name,page.locator('#files')).click();
    const exportFile=async(name,label,filename)=>{
      await button('Actions for '+name).click();
      const pending=page.waitForEvent('download');
      await button('Export '+label,page.locator('#file-menu')).click();
      const file=await pending;
      assert.equal(await file.failure(),null);
      if(out)await file.saveAs(path.join(out,filename));
    };
    await page.goto(url+'/#financial-planning');
    await page.locator('.finance-project').waitFor();
    assert.equal(await page.locator('#files tr').count(),3);
    await exportFile('Operating model','Excel (.xlsx)','Northline operating model.xlsx');
    await exportFile('Board presentation','PowerPoint (.pptx)','Northline board presentation.pptx');
    await exportFile('Performance dashboard','JSON','Northline performance dashboard.json');
    const initial=await page.evaluate(async()=>{
      const model=files.find(f=>f.planningRole==='workbook'),sheets=model.content.worksheets;
      const calc=name=>evaluateSheet(sheets.find(s=>s.name===name).rows,sheets,name);
      const errorCells=sheets.flatMap(s=>calc(s.name).flat().filter(spreadsheetError));
      const report=files.find(f=>f.planningRole==='dashboard').content;
      const presentation=files.find(f=>f.planningRole==='presentation');
      const archive=await readOfficeArchive(powerpointPackage(presentation));
      const workbook=await readOfficeArchive(excelPackage(model));
      const xmlPart=async(zip,name)=>new DOMParser().parseFromString(
        await (await zip.read(name,3000000)).text(),'application/xml');
      const gridViews=await Promise.all(sheets.map(async(_,i)=>{
        const doc=await xmlPart(workbook,'xl/worksheets/sheet'+(i+1)+'.xml');
        const trailing=Array.from(doc.getElementsByTagNameNS('*','col')).find(col=>col.getAttribute('max')==='16384');
        if(!(Number(trailing?.getAttribute('width'))>0))throw Error('Styled blank columns need an explicit visible width in Excel.');
        return doc.getElementsByTagNameNS('*','sheetView')[0].getAttribute('showGridLines');
      }));
      const cellStyles=await xmlPart(workbook,'xl/styles.xml');
      const grayBorder=Array.from(cellStyles.getElementsByTagNameNS('*','border')).some(border=>
        ['left','right','top','bottom'].every(side=>border.getElementsByTagNameNS('*',side)[0]
          ?.getElementsByTagNameNS('*','color')[0]?.getAttribute('rgb')==='FF363636'));
      const chartSurfaces=[];
      for(const zip of [workbook,archive])for(const name of zip.names.filter(n=>n.includes('/charts/') && n.endsWith('.xml'))){
        const doc=await xmlPart(zip,name);
        for(const node of [doc.documentElement,doc.getElementsByTagNameNS('*','plotArea')[0]]){
          const shape=Array.from(node.children).find(child=>child.localName==='spPr');
          chartSurfaces.push(shape?.getElementsByTagNameNS('*','srgbClr')[0]?.getAttribute('val'));
        }
      }
      const tableSlides=[7,8,9,10];
      const tableData=await Promise.all(tableSlides.map(async n=>{
        const member=await archive.read('ppt/slides/slide'+n+'.xml',100000);
        const doc=new DOMParser().parseFromString(await member.text(),'application/xml');
        const table=doc.getElementsByTagNameNS('*','tbl')[0];
        return [table?.parentNode.getAttribute('uri'),table?.getElementsByTagNameNS('*','tr').length];
      }));
      const visual=report.pages[0].visuals[0];
      const combo=reportPlotOption(visual,chartGroups(report,visual,chartFilteredRows(report,report.pages[0])));
      return {valid:validChartReport(report),formulaCount:sheets.reduce((n,s)=>n+s.rows.flat().filter(v=>typeof v==='string' && v.startsWith('=')).length,0),
        sheets:sheets.length,cases:calc('Cases'),validChecks:calc('Checks').slice(1).every(r=>r.slice(1).every(v=>Math.abs(Number(v))<1e-7)),
        errorCells,gridViews,grayBorder,chartSurfaces,visualCounts:report.pages.map(p=>p.visuals.length),tableData,
        chartBooks:archive.names.filter(n=>n.startsWith('ppt/embeddings/') && n.endsWith('.xlsx')).length,
        notes:archive.names.filter(n=>/^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(n)).length,
        sharedScale:combo.yAxis.length===1 && combo.series[1].yAxisIndex===0};
    });
    assert.deepEqual(initial.errorCells,[]);assert(initial.valid && initial.validChecks);
    assert.deepEqual(initial.gridViews,Array(10).fill('1'));assert(initial.grayBorder);
    assert(initial.chartSurfaces.length>=6 && initial.chartSurfaces.every(color=>color==='111111'));
    assert.equal(initial.sheets,10);assert(initial.formulaCount>1400);
    assert(Math.abs(initial.cases[3][1]-12477.56)<.001);
    assert(Math.abs(Number(initial.cases[4][10])+331.8292)<.001);
    assert.deepEqual(initial.visualCounts,[4,4,4,4]);
    assert.deepEqual(initial.tableData,[6,4,8,5].map(n=>['http://schemas.openxmlformats.org/drawingml/2006/table',n]));
    assert.equal(initial.chartBooks,3);assert.equal(initial.notes,11);assert(initial.sharedScale);
    console.log('PASS',JSON.stringify({sheets:initial.sheets,formulas:initial.formulaCount,visuals:initial.visualCounts,checks:initial.validChecks}));
    await open('Board presentation');await ready();
    const nav=frame.getByRole('navigation',{name:'Pages'});
    await button('Slide 11',nav).waitFor();
    await nav.locator('[aria-label="Slide 1"] img[src]').evaluate(el=>el.decode());
    await shot('01-board-presentation');
    const canvas=frame.locator('#qtcanvas');
    const coverPixels=await canvas.screenshot();
    await button('Slide 6',nav).click();
    await nav.locator('[aria-label="Slide 6"][aria-current="page"] img[src]').evaluate(el=>el.decode());
    let changed=false;
    for(let retries=0;retries<30 && !changed;retries++){
      changed=!(await canvas.screenshot()).equals(coverPixels);
      if(!changed)await new Promise(resolve=>setTimeout(resolve,200));
    }
    assert(changed,'The selected slide must paint on the main editing canvas.');
    await shot('02-liquidity-slide');
    if(out){
      await page.getByLabel('Export format',{exact:true}).selectOption('pdf');
      const pending=page.waitForEvent('download',{timeout:65000});
      await button('Export').click();
      await (await pending).saveAs(path.join(out,'Northline board presentation.pdf'));
    }
    await back();
    await open('Performance dashboard');
    await button('Data source',page.locator('.report-ribbon')).click();
    const connection=page.getByRole('dialog',{name:'Data source'});
    const sourceTab=connection.getByLabel('Worksheet',{exact:true});
    await sourceTab.selectOption('Drivers');
    await button('Reconnect worksheet',connection).click();
    await connection.getByRole('status').getByText(/source fields changed/i).waitFor();
    await sourceTab.selectOption('ReportData');
    await button('Reconnect worksheet',connection).click();
    await connection.waitFor({state:'hidden'});
    for(const [i,name] of ['Executive dashboard','Operating drivers','Liquidity','Scenario comparison'].entries()){
      await button(name,page.locator('.report-page-tabs')).click();
      await page.locator('.report-card svg').first().waitFor();
      assert.equal(await page.locator('.report-card').count(),4);
      if(i===0 || i===2){
        await page.locator('#editor').evaluate(el=>{for(const node of [el,...el.querySelectorAll('*')])if(node.scrollTop>0)node.scrollTop=0;});
        await shot(i===0?'03-executive-dashboard':'04-liquidity-report');
      }
    }
    await back();await open('Operating model');await ready();
    const tabs=frame.getByRole('navigation',{name:'Worksheets'});
    await button('Dashboard',tabs).waitFor();
    await shot('05-workbook-dashboard');
    await button('Drivers',tabs).click();
    const address=frame.getByLabel('Cell address',{exact:true});
    await address.fill('B2');await address.press('Enter');
    await frame.locator('#cell-address[data-selection="B2"]').waitFor();
    const expression=frame.getByLabel('Cell value or formula',{exact:true});
    await expression.fill('0.25');await expression.press('Enter');
    await button('Save').click();await page.locator('.office-status').getByText('Saved',{exact:true}).waitFor();
    await back();await open('Performance dashboard');
    await button('Refresh worksheet',page.locator('.report-ribbon')).click();
    await page.locator('.report-refresh-status').getByText(/Last refreshed/i).waitFor();
    const changedRevenue=await page.locator('.report-card').filter({hasText:'Full-year revenue'}).locator('.report-kpi strong').innerText();
    assert.equal(Number(changedRevenue.replaceAll(',','')),13025);
    await back();await button('Build board snapshot').click();await ready();
    await button('Slide 11',frame.getByRole('navigation',{name:'Pages'})).waitFor();
    await back();
    await page.goto(url+'/#financial-planning');
    assert.equal(await page.locator('#files tr').count(),4);
    const state=await page.evaluate(()=>files.filter(f=>f.planningRole==='presentation'||f.name.startsWith('Board snapshot')).map(f=>f.content[0][4].composition.map(e=>e.text).filter(Boolean)));
    assert(state[0].includes('$12.48m'));
    assert(state[1].includes('$13.02m'));
    assert.deepEqual(errors,[]);
    console.log('PASS 11 native slides and 4 report pages opened; edited Drivers!B2 in Sheets; workbook recalculated, Chart refreshed and a separate board snapshot picked up the change');
  } finally { await browser?.close();server?.closeAllConnections();server?.close(); }
})().catch(e=>{console.error(e);process.exitCode=1;});
