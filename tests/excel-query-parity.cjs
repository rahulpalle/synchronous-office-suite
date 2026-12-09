// Run with CarSalesDataForQueries.xlsx and CarSalesDataForReports.xlsx from the
// Apress workbook examples for Data Mashup with Microsoft Excel Using Power Query and M.
const assert=require('node:assert/strict');
const {readFileSync}=require('node:fs');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
const XLSX=require('../vendor/charts/xlsx-0.20.3.min.js');
(async()=>{
  const [queryPath,sourcePath]=process.argv.slice(2);
  assert.ok(queryPath && sourcePath,'Supply the query workbook and its companion source workbook.');
  // Compare the native Excel cell values, including numeric date serials independent of display formats.
  const expected=XLSX.read(readFileSync(queryPath),{cellDates:false});
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));await new Promise(r=>server.listen(0,'127.0.0.1',r));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH}),page=await browser.newPage();
  const base=process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
  const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true}),dialog=page.locator('#file-action-dialog');
  let count=0;
  try{
    await page.goto(base+'/#sheets');
    const picker=page.waitForEvent('filechooser');await button('Import XLSX').click();
    await (await picker).setFiles({name:'CarSalesDataForReports.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:readFileSync(sourcePath)});
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:100000});
    if(await button('Save').isEnabled()){await button('Save').click();await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');}
    await button('Back to files').click();
    for(const sheet of expected.SheetNames){
      await button('More file actions').click();await button('Power Query M editor').click();
      await dialog.getByLabel('Workbook name').fill('Result '+sheet);
      await dialog.getByLabel('Source',{exact:true}).selectOption('workbook');
      const books=dialog.getByLabel('Source workbook',{exact:true});
      const label=(await books.locator('option').allTextContents()).find(n=>n.includes('CarSalesDataForReports'));
      assert.ok(label,'Imported source workbook is available');await books.selectOption({label});
      await dialog.getByLabel('Source worksheet').selectOption('Clients');
      await dialog.getByLabel('M script file').setInputFiles(queryPath);
      await dialog.getByLabel('Section member').fill(sheet);
      await button('Create connected workbook',dialog).click();
      try{await dialog.waitFor({state:'hidden',timeout:20000});}catch{throw Error(sheet+' — '+await dialog.locator('[role=status]').textContent());}
      const actual=await page.evaluate(async name=>{
        const blob=await savedOfficeBlob(files.find(f=>f.name===name)),reader=await chartLibrary('workbook');
        const book=reader.read(await blob.arrayBuffer(),{type:'array',cellDates:false});
        return reader.utils.sheet_to_json(book.Sheets.Data,{header:1,raw:true,blankrows:false,defval:null});
      },'Result '+sheet);
      const reference=XLSX.utils.sheet_to_json(expected.Sheets[sheet],{header:1,raw:true,blankrows:false,defval:null,UTC:true});
      assert.equal(actual.length,reference.length,sheet+' row count');assert.deepEqual(actual[0],reference[0],sheet+' columns');
      for(let r=1;r<reference.length;r++)for(let c=0;c<reference[0].length;c++){
        const want=reference[r][c],got=actual[r][c],where=sheet+' '+XLSX.utils.encode_cell({r,c});
        if(typeof want==='number' && typeof got==='number')assert.ok(Math.abs(want-got)<=1e-10*Math.max(1,Math.abs(want)),where);
        else assert.equal(got ?? '',want ?? '',where);
        count++;
      }
      console.log('PASS '+sheet+' matched '+(actual.length-1)+' Excel result rows');
    }
    console.log('PASS '+count+' data cells matched the published Excel workbook');
    const refreshed=await page.evaluate(async()=>{
      const file=files.find(f=>f.name==='Result Clients'),query=file.sheetQuery;
      const {matrix,feed}=await worksheetQuerySource(query);
      const rows=await runQueryWorker(query.m,matrix,AbortSignal.timeout(12000),feed,query.member);
      await saveSheetQuery(file,query,matrix,rows,{background:true});
      const latest=files.find(f=>f.id===file.id),reader=await chartLibrary('workbook');
      const blob=await savedOfficeBlob(latest);
      const cell=reader.read(await blob.arrayBuffer(),{type:'array',cellDates:true}).Sheets.Data.M2;
      return [cell.t,cell.v instanceof Date?cell.v.toISOString():cell.v,latest.sheetQuery.m===query.m];
    });
    assert.deepEqual(refreshed,['d','1998-01-04T00:00:00.000Z',true]);
    console.log('PASS native date type and query survived workbook refresh');
  }finally{await browser.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e.message);process.exitCode=1;});
