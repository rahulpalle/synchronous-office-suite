const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
const fs=require('node:fs/promises');
(async()=>{
  let server,browser;
  try{
    let url=process.env.WORKSPACE_TEST_URL;
    if(!url){
      const {createWorkspaceHandler}=await import('../server.mjs');server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));url='http://127.0.0.1:'+server.address().port;
    }
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage({viewport:{width:1500,height:980}});page.setDefaultTimeout(20000);
    page.on('pageerror',e=>console.error('Browser:',e.message));
    const button=name=>page.getByRole('button',{name,exact:true});
    await page.goto(url+'/#financial-planning');await button('Update with Scout').click();
    const review=page.getByRole('dialog',{name:'Review board pack'});
    async function run(data){
      await page.locator('#assistant-file').setInputFiles({name:'November actuals.csv',mimeType:'text/csv',buffer:Buffer.from(data)});
      await page.waitForFunction(()=>assistantAttachments.size>0);
      await page.locator('#assistant-prompt').fill('Update the board pack with November actuals.');
      await page.locator('#assistant-send').click();
      await page.waitForFunction(()=>!!document.querySelector('dialog[aria-label="Review board pack"][open]') || !assistantRequests.size,null,{timeout:150000});
    }
    const snapshots=()=>page.evaluate(()=>files.filter(f=>f.name.startsWith('Board snapshot')).length);
    const verifyReview=async()=>assert.equal(await review.isVisible(),true,await page.locator('#assistant-status').innerText());
    const raw='Month,Subscriptions,Payroll\nNov,828,400';
    await run(raw);await verifyReview();assert.match(await review.innerText(),/728 → 828/);assert.equal(await snapshots(),0);
    await review.getByText('Cancel',{exact:true}).click();await page.waitForFunction(()=>!assistantRequests.size);assert.equal(await snapshots(),0);
    await run(raw);await verifyReview();await review.getByText('Apply board pack',{exact:true}).click();await page.waitForFunction(()=>!assistantRequests.size);
    assert.equal(await snapshots(),1);
    const result=await page.evaluate(async()=>{
      const model=files.find(f=>f.planningRole==='workbook'),dash=files.find(f=>f.planningRole==='dashboard');
      const source=await chartWorkbook(model),deck=files.find(f=>f.name.startsWith('Board snapshot'));
      const pack=await readOfficeArchive(powerpointPackage(deck)),sheet=await readOfficeArchive(excelPackage(model));
      return {actual:Number(source.read('Actuals')[11][1]),checks:boardReconciliations(source.read),rowsMatch:JSON.stringify(dash.content.rows)===JSON.stringify(chartDataset(source.read('ReportData')).rows),
        slides:pack.names.filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).length,charts:pack.names.filter(n=>/^ppt\/charts\/[^/]+\.xml$/.test(n)).length,sheets:sheet.names.filter(n=>/^xl\/worksheets\/sheet\d+\.xml$/.test(n)).length};
    });
    assert.deepEqual(result,{actual:828,checks:16,rowsMatch:true,slides:11,charts:3,sheets:10});
    console.log('PASS review, cancellation, monthly input, report, checks and editable board slides',result);
    if(process.env.FINANCE_OUTPUT){
      await fs.mkdir(process.env.FINANCE_OUTPUT,{recursive:true});
      for(const [name,maker] of [['scout-model.xlsx','excelPackage(files.find(f=>f.planningRole==="workbook"))'],['scout-board.pptx','powerpointPackage(files.find(f=>f.name.startsWith("Board snapshot")))']]){
        const bytes=await page.evaluate(maker+'.arrayBuffer().then(b=>Array.from(new Uint8Array(b)))');
        await fs.writeFile(require('node:path').join(process.env.FINANCE_OUTPUT,name),Buffer.from(bytes));
      }
    }
    await run('Month,Subscriptions\nNov,not-a-number');
    assert.match(await page.locator('#assistant-status').innerText(),/numeric amount/);assert.equal(await snapshots(),1);
    // Use the same stored binary format the full Sheets editor produces on Save.
    await page.evaluate(async()=>{
      const model=files.find(f=>f.planningRole==='workbook');
      await commitOfficeBlob({...model,officeExtension:'xlsx'},model,excelPackage(model));
    });
    await run('Month,Subscriptions\nNov,850');await verifyReview();await review.getByText('Apply board pack',{exact:true}).click();await page.waitForFunction(()=>!assistantRequests.size);
    assert.equal(await snapshots(),2);
    assert.equal(await page.evaluate(async()=>(await chartWorkbook(files.find(f=>f.planningRole==='workbook'))).read('Actuals')[11][1]),850);
    console.log('PASS invalid data rejected and saved native XLSX recalculated');
    await page.evaluate(()=>{
      const model=files.find(f=>f.planningRole==='workbook'),content=planningWorkbook();
      content.worksheets.find(s=>s.name==='Checks').rows[1][1]=99;
      save(files.map(f=>f===model?{...f,officeBlob:undefined,content,updated:Date.now()}:f));
    });
    await run(raw);assert.match(await page.locator('#assistant-status').innerText(),/Reconciliation failed/);assert.equal(await snapshots(),2);
    console.log('PASS failed financial control blocked publication');
  }finally{await browser?.close();if(server)await new Promise(resolve=>server.close(resolve));}
})().catch(e=>{console.error(e);process.exitCode=1;});
