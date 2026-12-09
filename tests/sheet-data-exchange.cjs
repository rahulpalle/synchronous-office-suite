const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

(async () => {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({apiKey:'', models:[]}));
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page = await browser.newPage();
    const origin = process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:' + server.address().port;
    await page.goto(origin);
    const button = name => page.getByRole('button', {name, exact:true});
    const sheets = () => page.locator('#nav').getByRole('button', {name:'Sheets', exact:true}).click();
    await sheets();
    await button('More file actions').click();
    const [picker] = await Promise.all([page.waitForEvent('filechooser'), button('Import JSON').click()]);
    await picker.setFiles({name:'Orders.ndjson', mimeType:'application/x-ndjson',
      buffer:Buffer.from('{"Customer":"=literal","Units":7,"Paid":true}\n{"Customer":"Lee","Region":"West"}')});
    await page.frameLocator('.office-frame').getByRole('tab', {name:'Insert',exact:true}).waitFor({timeout:90000});
    await page.goto(origin);
    await sheets();
    const values = await page.evaluate(async () => {
      const file = files.find(item => item.name === 'Orders');
      const lib = await chartLibrary('workbook');
      const book = lib.read(await (await savedOfficeBlob(file)).arrayBuffer(), {type:'array'});
      const {A2,B2,C2,D3} = book.Sheets.Data;
      return [A2.t,A2.v,A2.f ?? null,B2.t,B2.v,C2.t,C2.v,D3.v];
    });
    assert.deepEqual(values, ['s','=literal',null,'n',7,'b',true,'West']);
    await button('More file actions').click();await button('Combine CSV files').click();
    const combine=page.getByRole('dialog',{name:'Combine CSV files'}),csv=(name,text)=>({name,mimeType:'text/csv',buffer:Buffer.from(text)});
    const jan=csv('January.csv','Customer,Units\n00042,12\n');
    await combine.getByLabel('CSV files').setInputFiles([jan,csv('Bad.csv','Units,units\n1,2')]);
    await combine.getByRole('button',{name:'Create workbook'}).click();
    await combine.getByRole('status').getByText(/unique, nonempty heading/).waitFor();
    assert.equal(await page.evaluate(()=>files.some(item=>item.name==='Combined data')),false);
    await combine.getByLabel('CSV files').setInputFiles([jan,csv('February.csv','units,Region,Customer\n3,East,=literal\n')]);
    await combine.getByRole('button',{name:'Create workbook'}).click();
    await page.frameLocator('.office-frame').getByRole('tab',{name:'Insert',exact:true}).waitFor({timeout:90000});
    await page.goto(origin);await sheets();
    const combined=await page.evaluate(async()=>{
      const file=files.find(item=>item.name==='Combined data'),lib=await chartLibrary('workbook');
      const sheet=lib.read(await (await savedOfficeBlob(file)).arrayBuffer(),{type:'array'}).Sheets.Data;
      return lib.utils.sheet_to_json(sheet,{header:1,defval:null});
    });
    assert.deepEqual(combined,[['Customer','Units','Region'],['00042',12,null],['=literal',3,'East']]);
    await page.evaluate(async () => {
      const lib = await chartLibrary('workbook'), book = lib.utils.book_new();
      const rows = [['Quantity','Note'], [], [-4,'a,"b"'], [3,'=literal']];
      for(const [name,matrix] of [['Summary',[['summary']]],['Orders',rows],['Hidden',[['private']]]]) {
        lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet(matrix),name);
      }
      lib.utils.book_set_sheet_visibility(book,'Hidden',lib.utils.consts.SHEET_HIDDEN);
      await commitOfficeBlob({...create('Sheet','Quarter close'),officeExtension:'xlsx'},undefined,
        new Blob([lib.write(book,{type:'array',bookType:'xlsx'})]));
    });
    await button('More file actions').click();
    await button('Export worksheet as CSV').click();
    const dialog = page.locator('#file-action-dialog');
    await dialog.getByRole('button',{name:'Quarter close',exact:true}).click();
    const select = dialog.getByLabel('Worksheet');
    await select.waitFor();
    assert.deepEqual(await select.locator('option').allTextContents(), ['Summary','Orders']);
    await select.selectOption('Orders');
    const [download] = await Promise.all([page.waitForEvent('download'),dialog.getByRole('button',{name:'Export CSV'}).click()]);
    assert.equal(download.suggestedFilename(),'Quarter close - Orders.csv');
    const chunks = [];
    for await(const chunk of await download.createReadStream()) chunks.push(chunk);
    assert.equal(Buffer.concat(chunks).toString(), '"Quantity","Note"\r\n"",""\r\n"-4","a,""b"""\r\n"3","\'=literal"');
    console.log('Imported JSON Lines, rejected ambiguous CSV headings, combined two CSVs, reopened the saved XLSX and verified worksheet CSV export.');
  } finally {
    await browser?.close();
    server.closeAllConnections();
    server.close();
  }
})().catch(error => {console.error(error); process.exitCode = 1;});
