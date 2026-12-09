// This fixture was authored in the Synchronous editor from a blank sheet.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {readFile,mkdir}=require('node:fs/promises');
const path=require('node:path');
const {chromium}=require('playwright');

async function run(){
  let server,browser;
  try{
    let url=process.env.SYNCHRONOUS_URL;
    if(!url){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      url='http://127.0.0.1:'+server.address().port;
    }
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page=await browser.newPage({viewport:{width:1500,height:950}});
    page.setDefaultTimeout(90000);
    await page.goto(url);
    await page.locator('#new').click();
    const choose=page.waitForEvent('filechooser');
    await page.getByRole('button',{name:'Import Office file',exact:true}).click();
    const fixture=await readFile(path.join(__dirname,'fixtures','quarterly-pivot.xlsx'));
    await (await choose).setFiles({name:process.env.PIVOT_PROOF_NAME || 'Quarterly revenue.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:fixture});
    const frame=page.frameLocator('.office-frame');
    await frame.locator('#commands[aria-busy="false"]').waitFor();
    const sheets=frame.getByRole('navigation',{name:'Worksheets'});
    const formula=frame.getByLabel('Cell value or formula');
    async function select(sheet,cell,expected){
      await sheets.getByRole('button',{name:sheet,exact:true}).click();
      await sheets.getByRole('button',{name:sheet,exact:true,pressed:true}).waitFor();
      const address=frame.getByLabel('Cell address');
      await address.fill(cell);
      await address.press('Enter');
      await value(cell,expected);
    }
    async function value(cell,expected){
      await page.waitForFunction(([address,text])=>{
        const doc=document.querySelector('.office-frame')?.contentDocument;
        return doc?.querySelector('#cell-address')?.dataset.selection===address &&
          doc.querySelector('#cell-expression')?.value===text;
      },[cell,expected],{timeout:30000});
    }
    const proof=process.env.PIVOT_PROOF_DIR;
    async function capture(name){
      if(!proof)return;
      await mkdir(proof,{recursive:true});
      // The native canvas presents on a different thread from the formula bar.
      await page.waitForTimeout(1800);
      await page.screenshot({path:path.join(proof,name+'.png'),clip:{x:0,y:0,width:1300,height:570}});
    }
    await frame.getByRole('tab',{name:'Data',exact:true}).click();
    await select('Sheet1','B2','220');
    await formula.fill('120');
    await formula.press('Enter');
    await select('Quarterly Pivot','B3','400');
    await frame.getByRole('button',{name:'Refresh Pivot Table',exact:true}).click();
    await value('B3','300');
    await capture('Before refresh');
    await select('Sheet1','B2','120');
    await formula.fill('220');
    await formula.press('Enter');
    await select('Sheet1','B2','220');
    await capture('Edited source');
    await select('Quarterly Pivot','B3','300');
    await frame.getByRole('tab',{name:'Data',exact:true}).click();
    await frame.getByRole('button',{name:'Refresh Pivot Table',exact:true}).click();
    await value('B3','400');
    await capture('After refresh');
    await page.getByLabel('Export format',{exact:true}).selectOption('xlsx');
    const download=page.waitForEvent('download');
    await page.getByRole('button',{name:'Export',exact:true}).click();
    const file=await download;
    const bytes=await readFile(await file.path());
    const chart=await page.evaluate(async data=>{
      const {CFB}=await chartLibrary('workbook');
      const zip=CFB.read(Uint8Array.from(data),{type:'array'});
      const xml=new DOMParser().parseFromString(new TextDecoder().decode(CFB.find(zip,'/xl/charts/chart1.xml').content),'text/xml');
      const nodes=(node,name)=>Array.from(node.getElementsByTagNameNS('*',name));
      const root=xml.documentElement,source=nodes(root,'pivotSource')[0];
      const pivotXml=new DOMParser().parseFromString(new TextDecoder().decode(CFB.find(zip,'/xl/pivotTables/pivotTable1.xml').content),'text/xml');
      return {
        link:source && nodes(source,'name')[0].textContent,
        measures:nodes(nodes(pivotXml,'colItems')[0],'i').map(item=>[Number(item.getAttribute('i')),Number(nodes(item,'x')[0].getAttribute('v'))]),
        fill:nodes(root,'spPr').find(n=>n.parentNode===root)?.getElementsByTagNameNS('*','srgbClr')[0]?.getAttribute('val'),
        series:nodes(root,'ser').map(s=>({label:nodes(nodes(s,'tx')[0],'v')[0]?.textContent,range:nodes(nodes(s,'val')[0],'f')[0]?.textContent,
          values:nodes(nodes(s,'val')[0],'v').map(v=>Number(v.textContent))}))
      };
    },Array.from(bytes));
    assert.equal(chart.link,'[0]Quarterly Pivot!DataPilot1');
    assert.equal(chart.fill,'000000');
    assert.deepEqual(chart.measures,[[0,0],[1,1]]);
    assert.deepEqual(chart.series,[
      {label:'Sum - Base revenue',range:"'Quarterly Pivot'!$B$3:$B$6",values:[400,400,250,325]},
      {label:'Sum - Budget revenue',range:"'Quarterly Pivot'!$C$3:$C$6",values:[290,360,220,310]}
    ]);
    if(proof)await file.saveAs(path.join(proof,file.suggestedFilename()));
    console.log('Passed: imported PivotChart, refreshed source, XLSX link, black fill and both series.');
  }finally{await browser?.close();server?.close();}
}
run().catch(e=>{console.error(e);process.exitCode=1;});
