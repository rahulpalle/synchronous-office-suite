const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

const prompt='Build a complete financial planning project from scratch named “Coast FY29”. Use FY28 quarterly revenue of $1.1m, $1.2m, $1.3m and $1.4m, opening FY29 cash of $800k, a $400k minimum cash reserve and a proposed $700k expansion. Build a financial model, dashboards, decks, documents and drawings for a three-region business.';
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage({viewport:{width:1500,height:950}});
    await page.goto('http://127.0.0.1:'+server.address().port);
    await page.getByRole('button',{name:'Scout',exact:true}).click();
    async function send(){
      await page.getByRole('textbox',{name:'Message',exact:true}).fill(prompt);
      await page.getByRole('button',{name:'Send message'}).click();
      await page.waitForFunction(()=>!assistantRequests.size);
      const log=await page.getByRole('log').innerText();
      assert(log.includes('8 editable files'),log+' '+await page.locator('#assistant-status').innerText());
    }
    await send();
    const result=await page.evaluate(async()=>{
      const project=files.find(f=>f.name==='Coast FY29'),children=files.filter(f=>f.parent===project.id);
      const file=n=>children.find(f=>f.name===n);
      const model=file('Financial model'),book=await chartWorkbook(model);
      const pivots=await workbookPivotCharts(await savedOfficeBlob(model));
      const packages={};
      for(const f of children.filter(f=>f.officeBlob)){
        const z=await readOfficeArchive(await savedOfficeBlob(f));
        const text=async n=>(await z.read(n,3000000)).text();
        const count=(s,re)=>[...s.matchAll(re)].length;
        if(f.type==='Slide')packages[f.name]=[z.names.filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).length,z.names.filter(n=>/^ppt\/charts\/[^/]+\.xml$/.test(n)).length];
        if(f.type==='Doc'){const xml=await text('word/document.xml');packages[f.name]=[1+count(xml,/<w:pageBreakBefore\b/g),count(xml,/<w:tbl>/g)];}
        if(f.type==='Drawing'){const xml=await text('content.xml');packages[f.name]=[count(xml,/<draw:page\b/g),count(xml,/<draw:connector\b/g)];}
      }
      return {tasks:project.tasks.filter(t=>children.some(f=>f.id===t.fileId)&&t.assignee&&t.due).length,files:children.length,packages,pivots,
        checks:book.read('Controls').slice(1).map(r=>r[3]),sales:book.read('Actuals').slice(1).map(r=>r[1]),cash:book.read('Drivers')[5][1],sheets:book.names,
        charts:children.filter(f=>f.type==='Chart').map(f=>[validChartReport(f.content),f.content.source.sheetId===model.id,f.content.pages.map(p=>p.visuals.length)])};
    });
    assert.equal(result.files,8);assert.equal(result.tasks,8);assert.equal(result.sheets.length,9);assert.equal(result.cash,800);
    assert.deepEqual(result.sales,[1100,1200,1300,1400]);assert.deepEqual(result.checks,Array(8).fill(0));assert.equal(result.pivots.length,2);
    assert.deepEqual(result.charts,[[true,true,[4,4]],[true,true,[4,4]]]);
    assert.deepEqual(result.packages['Investment memorandum'],[4,4]);assert.deepEqual(result.packages['Close and controls playbook'],[3,3]);assert.deepEqual(result.packages['Close, capital and downside process maps'],[3,9]);
    assert.equal(result.packages['Board decision deck'][0],12);assert.equal(result.packages['Treasury funding deck'][0],8);assert(result.packages['Treasury funding deck'][1]>=3);
    await send();assert.equal(await page.evaluate(()=>files.filter(f=>f.name==='Coast FY29').length),1);
    console.log('PASS',JSON.stringify(result));
  }finally{await browser?.close();await new Promise(resolve=>server.close(resolve));}
})().catch(e=>{console.error(e);process.exitCode=1;});
