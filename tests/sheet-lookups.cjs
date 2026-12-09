// Exercise lookup entry, dependency recalculation and interchange through the actual workbook.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');
async function check(page,url) {
  await page.goto(url);
  const formula='=XLOOKUP("Revenue",$A$2:$A$4,C2:C4,"Missing")';
  const missing='=XLOOKUP("Not present",A2:A4,C2:C4)';
  const cases=[
    ['M7','=XLOOKUP("O*",A2:A4,B2:B4,"No match",2)','320'],
    ['M8','=XLOOKUP("D",N2:N4,O2:O4,,0,-1)','22'],
    ['M9','=XLOOKUP(500,C2:C4,A2:A4,"miss",-1)','Orders'],
    ['M10','=XLOOKUP(500,C2:C4,A2:A4,"miss",1)','Revenue'],
    ['M11','=XLOOKUP(500,C2:C4,A2:A4,"miss",-1,-2)','Orders'],
    ['M12','=XLOOKUP("P",A2:A4,C2:C4,"miss",1)','8'],
    ['M13','=1+XLOOKUP("Revenue",A2:A4,C2:C4)','45101'],
    ['M14','=XLOOKUP("Last week",A1:C1,A2:C2)','42800'],
    ['M15','=XLOOKUP("R*",A2:A4,C2:C4,"miss",2,-1)','8'],
    ['M16','=XLOOKUP("D*",N2:N4,O2:O4)','#N/A']
  ];
  const light=await page.evaluate(()=>{
    const data=[['A1', 'a'],['North, East','b'],['North, East','c'],['Star*','d'],['=NA()','e']];
    const book=[{name:'Source data',rows:data}];
    const ref="'Source data'!A1:A4,'Source data'!B1:B4";
    const formulas=[
      '=XLOOKUP("North, East",'+ref+')','=XLOOKUP("North, East",'+ref+',,0,-1)',
      '=XLOOKUP("Star~*",'+ref+',,2)','=XLOOKUP("unknown",'+ref+')',
      '=XLOOKUP("unknown",'+ref+',"Check A1")','=XLOOKUP("A1",'+ref+',NA())',
      '=XLOOKUP("absent",'+ref+',NA())',
      '=XLOOKUP("A1",\'Source data\'!A1:A5,\'Source data\'!B1:B5)'
    ];
    const result=evaluateSheet([formulas],book,'Results')[0];
    const sorted=[['10','20','30'],['100','200','300'],['=XLOOKUP(25,A1:C1,A2:C2,,-1,2)*2','=XLOOKUP(25,A1:C1,A2:C2,,1,2)']];
    return {result,approx:evaluateSheet(sorted)[2],moved:moveFormula('=XLOOKUP("A1",A1:A4,B1:B4,"B2")',1)};
  });
  assert.deepEqual(light.result,['b','c','d','#N/A','Check A1','a','#N/A','a']);
  assert.deepEqual(light.approx,['400','300']);
  const spills=await page.evaluate(()=>{
    const rows=[['=F2+1','Name','Old','New'],['','Revenue','42','45','=XLOOKUP(B2,B2:B3,C2:D3)'],['','Cost','30','35']];
    const success=evaluateSheet(rows);
    rows[1][5]='keep';
    const blocked=evaluateSheet(rows);
    return [success[0][0],success[1].slice(4),blocked[1].slice(4)];
  });
  assert.deepEqual(spills,['46',['42','45'],['#SPILL!','keep']]);
  assert.equal(light.moved,'=XLOOKUP("A1",A2:A5,B2:B5,"B2")');

  await page.locator('#nav [data-view="Sheets"]').click();
  const file='Weekly metrics';
  const open=()=>page.getByRole('button',{name:file,exact:true}).click();
  await open();
  const frame=page.frameLocator('.office-frame'),address=frame.getByLabel('Cell address'),input=frame.getByLabel('Cell value or formula');
  const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:95000});
  async function select(a){
    await address.fill(a);await address.press('Enter');
    await page.waitForFunction(value=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-address').dataset.selection===value,a);
  }
  async function enter(a,value){await select(a);await input.fill(value);await input.press('Enter');}
  async function savedCells(){
    const save=page.getByRole('button',{name:'Save',exact:true});
    await save.click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
    return page.evaluate(async title=>{
      const zip=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name===title)));
      const doc=new DOMParser().parseFromString(await (await zip.read('xl/worksheets/sheet1.xml',4000000)).text(),'application/xml');
      return Object.fromEntries([...Array.from({length:15},(_,i)=>'M'+(3+i)),'Q2','R2','Q3','Q4'].map(ref=>{
        const c=doc.querySelector('c[r="'+ref+'"]');
        return [ref,[c?.querySelector('f')?.textContent,c?.querySelector('v')?.textContent]];
      }));
    },file);
  }
  await ready();await enter('M4',formula);await enter('M5',missing);
  for(const [a,v] of [['N2','D'],['N3','d'],['N4','literal'],['O2','11'],['O3','22'],['O4','33']])await enter(a,v);
  for(const [a,expr] of cases)await enter(a,expr);
  await select('M6');await frame.locator('#qtcanvas').focus();
  await page.keyboard.type('=XLOOKUP("Orders",A2:A4,C2:C4)',{delay:12});await page.keyboard.press('Enter');
  await select('M3');await frame.getByRole('tab',{name:'Formulas',exact:true}).click();
  const library=frame.getByRole('button',{name:'Function library',exact:true});
  const picker=frame.getByRole('dialog',{name:'Function library'});
  const search=picker.getByRole('searchbox'),list=picker.getByRole('listbox'),insert=picker.getByRole('button',{name:'Insert function'});
  await library.click();await picker.waitFor();
  assert.ok(await list.getByRole('option').count()>=508);
  await search.fill('no_such_function');assert.equal(await insert.isEnabled(),false);
  await search.fill('round');assert.equal(await list.inputValue(),'ROUND');
  await picker.locator('.function-description').filter({hasText:/round/i}).waitFor();
  await search.press('Enter');
  await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.activeElement.value==='=ROUND()');
  await page.keyboard.type('1.236,2');await input.press('Enter');
  await select('M17');
  const lookup=async()=>{
    await frame.getByRole('button',{name:'Browse functions'}).click();
    await search.fill('xlookup');await insert.click();
  };
  const dialog=page.getByRole('dialog',{name:'Insert XLOOKUP'});
  await lookup();await dialog.getByRole('button',{name:'Cancel'}).click();
  await lookup();
  await dialog.getByLabel('Lookup value or cell').fill('R*');
  await dialog.getByLabel('Lookup range').fill('A2:A4');await dialog.getByLabel('Return range').fill('C2:C3');
  await dialog.getByRole('button',{name:'Insert',exact:true}).click();
  assert.match(await dialog.getByRole('status').innerText(),/same number of cells/);
  await dialog.getByLabel('Return range').fill('C2:C4');
  await dialog.getByLabel('Match',{exact:true}).selectOption('2');await dialog.getByLabel('Search order').selectOption('-1');
  await dialog.getByRole('button',{name:'Insert',exact:true}).click();await dialog.waitFor({state:'hidden'});
  const across='=XLOOKUP("Revenue",A2:A4,B2:C4)';
  await enter('Q2',across);
  const down='=XLOOKUP("Last week",A1:C1,A2:C3)';
  await enter('Q3',down);
  let cells=await savedCells();
  assert.deepEqual([cells.Q2[1],cells.R2[1],cells.Q3[1],cells.Q4[1]],['42800','45100','42800','320']);
  assert.deepEqual(cells.M3,['ROUND(1.236,2)','1.24']);
  assert.deepEqual(cells.M4,['_xlfn.'+formula.slice(1),'45100']);
  assert.deepEqual(cells.M5,['_xlfn.'+missing.slice(1),'#N/A']);
  assert.deepEqual(cells.M6,['_xlfn.XLOOKUP("Orders",A2:A4,C2:C4)','349']);
  assert.deepEqual(cells.M17,['_xlfn.XLOOKUP("R*",A2:A4,C2:C4,,2,-1)','8']);
  for(const [a,expr,expected] of cases){
    assert.deepEqual(cells[a],[expr.slice(1).replace('XLOOKUP','_xlfn.XLOOKUP'),expected],a);
  }
  await page.getByRole('button',{name:'Back to files'}).click();await open();await ready();
  await enter('C2','55555');cells=await savedCells();
  assert.deepEqual(cells.M4,['_xlfn.'+formula.slice(1),'55555']);
  assert.equal(cells.R2[1],'55555');
  await select('M4');
  await input.evaluate((el,expected)=>new Promise((done,fail)=>{
    const end=Date.now()+3000;
    function check(){if(el.value===expected)done();else if(Date.now()>end)fail(Error(el.value));else setTimeout(check,50);}
    check();
  }),formula);
  console.log('Standalone Sheets calculated XLOOKUP from the formula bar and grid, saved the Excel formula, reopened it and recalculated after a source edit. Lightweight Sheets checked horizontal, cross-sheet, approximate, reverse and wildcard lookups.');
}
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));let browser;
  try{
    browser=process.argv.includes('--webkit')?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    await check(await browser.newPage(),'http://127.0.0.1:'+server.address().port);
  }
  finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
