// Exercise every name in the shipped picker on the same engine path as a formula-bar commit.
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

async function loadCases() {
  const text = await fs.readFile(path.join(__dirname,'fixtures/sheet-functions.txt'),'utf8');
  const cases = [];
  for (const line of text.split('\n').map(value=>value.trim())) {
    if (!line || line.startsWith('#')) continue;
    const [names,expression,expected] = line.split(' | ');
    assert.ok(names && expression?.includes('@') && expected,line);
    for (const name of names.split(' ')) cases.push({name,expression:expression.replace('@',name),expected});
  }
  return cases;
}

async function verifyLightweight(page) {
  const button=name=>page.getByRole('button',{name,exact:true});
  const open=async()=>{
    await button('Actions for Weekly metrics').click();
    await button('Open lightweight editor').click();
  };
  await open();
  await button('Browse functions').click();
  const library=page.getByRole('dialog',{name:'Function library'});
  const names=await library.getByRole('option').allTextContents();
  await library.getByRole('button',{name:'Cancel'}).click();
  const cases={
    AVERAGE:['AVERAGE(L1:L3)','4','6'],COUNT:['COUNT(L1:L3)','3','3'],
    MAX:['MAX(L1:L3)','6','10'],MIN:['MIN(L1:L3)','2','2'],NA:['NA()','#N/A','#N/A'],
    SUM:['SUM(L1:L3)','12','18'],XLOOKUP:['XLOOKUP(2,L1:L3,L2:L4)','4','10']
  };
  assert.deepEqual(names,Object.keys(cases).sort());
  const cell=address=>page.getByRole('table',{name:'Worksheet cells'}).getByLabel(address,{exact:true});
  async function enter(address,value){const input=cell(address);await input.fill(value);await input.press('Enter');}
  for(const [i,value] of ['2','4','6','8'].entries())await enter('L'+(i+1),value);
  for(const [i,[formula,expected]] of Object.values(cases).entries()){
    await enter('M'+(i+1),'='+formula);
    assert.equal(await cell('M'+(i+1)).inputValue(),expected,formula);
  }
  await button('Save').click();await button('Back to files').click();await open();
  await enter('L2','10');
  for(const [i,[formula,,expected]] of Object.values(cases).entries()){
    assert.equal(await cell('M'+(i+1)).inputValue(),expected,formula);
  }
  await button('Save').click();await button('Back to files').click();
  console.log('All seven lightweight functions passed before and after reopening and changing a referenced cell.');
}

function matches(expected,cell,now) {
  if (!cell?.formula) return false;
  const {type,value} = cell;
  if (expected==='external-http') return type==='str' && value==='local formula response';
  if (expected==='external-dde') return false; // No native application or DDE session in a browser.
  if (expected.startsWith('#')) return type==='e' && value===expected;
  if (expected.startsWith('"')) return type==='str' && value===JSON.parse(expected);
  // Legacy parity add-ins return integer 1. XLSX reimport promotes them to Boolean TRUE.
  if (expected==='logical-one') return (type==='n' || type==='b') && value==='1';
  if (expected==='true' || expected==='false') return type==='b' && value===(expected==='true'?'1':'0');
  if (expected==='nonempty-text') return type==='str' && Boolean(value);
  if (type!=='n' || !value || !Number.isFinite(Number(value))) return false;
  const n = Number(value);
  if (expected==='random-unit') return n>=0 && n<1;
  if (expected==='current-minute') return Math.abs(n-now)<2/1440;
  if (expected==='current-date') return n===Math.floor(now);
  const target = Number(expected);
  return Math.abs(n-target)<=1e-7*Math.max(1,Math.abs(target));
}

const unavailableNames = new Set(['DDE','WEBSERVICE','ODDFPRICE','ODDFYIELD']);

async function verifyWorkbook(page,origin,catalog,cases) {
  const button=name=>page.getByRole('button',{name,exact:true});
  if(process.env.FORMULA_TEST_TRACE){
    page.on('pageerror',error=>console.log('Browser error:',error.message));
    page.on('console',message=>{if(['error','warning'].includes(message.type()))console.log('Browser:',message.text().slice(0,250));});
  }
  const frame=page.frameLocator('.office-frame');
  const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:120000});
  async function importBook(name,buffer) {
    const pick=page.waitForEvent('filechooser');
    await button('Import XLSX').click();
    await (await pick).setFiles({name,mimeType:'application/octet-stream',buffer});
    await ready();
  }
  async function enter(entries) {
    // Wait for the ordered worker queue to finish applying all cell entries.
    await frame.locator('body').evaluate((_,entries)=>new Promise((resolve,reject)=>{
      const pickId=crypto.randomUUID();
      const timer=setTimeout(()=>reject(Error('Worksheet did not finish calculating through '+entries.at(-1)[0])),60000);
      function received({data}) {
        if (data.kind!=='navigation-state' || data.pickId!==pickId) return;
        officeThread.removeEventListener('message',received);
        clearTimeout(timer);
        resolve();
      }
      officeThread.addEventListener('message',received);
      for (const [address,value] of entries) officeThread.postMessage({kind:'cell-entry',sheet:'Inputs',address,value});
      officeThread.postMessage({kind:'navigation-state',pickId});
    }),entries);
  }
  async function exportBook() {
    let file;
    try{
      [file]=await Promise.all([page.waitForEvent('download',{timeout:90000}),button('Export').click()]);
    }catch(error){
      console.error('Export status:',await page.locator('.office-status').textContent({timeout:1500}).catch(()=>'unavailable'));
      throw error;
    }
    const chunks=[];
    for await (const chunk of await file.createReadStream()) chunks.push(chunk);
    return Buffer.concat(chunks);
  }
  async function readResults(buffer) {
    return page.evaluate(async bytes=>{
      const archive=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
      const xml=new DOMParser().parseFromString(await (await archive.read('xl/worksheets/sheet1.xml',8000000)).text(),'application/xml');
      return Object.fromEntries([...xml.querySelectorAll('c')].map(cell=>[cell.getAttribute('r'),{
        formula:cell.querySelector('f')?.textContent,type:cell.getAttribute('t') || 'n',value:cell.querySelector('v')?.textContent
      }]));
    },Array.from(buffer));
  }
  await page.locator('#nav [data-view=Sheets]').click();
  await importBook('Function audit.xlsx',await fs.readFile(path.join(__dirname,'fixtures/sheet-function-inputs.xlsx')));
  await frame.getByRole('button',{name:'Browse functions'}).click();
  const library=frame.getByRole('dialog',{name:'Function library'});
  await library.waitFor();
  const names=await library.getByRole('option').evaluateAll(options=>options.map(option=>option.value));
  assert.deepEqual(catalog.map(c=>c.name).sort(),names.sort(),'The examples must cover every picker entry exactly once');
  const disabledNames=await library.getByRole('option').evaluateAll(options=>options.filter(option=>option.textContent.endsWith(' · Unavailable')).map(option=>option.value));
  assert.deepEqual(disabledNames.sort(),[...unavailableNames].sort());
  await library.getByRole('searchbox').fill('ODDFPRICE');
  assert.equal(await library.getByRole('button',{name:'Insert function'}).isDisabled(),true);
  await library.getByRole('searchbox').press('Enter');
  assert.ok(await library.isVisible());
  await library.getByRole('button',{name:'Cancel'}).click();
  const entries=cases.map(({expression},i)=>['H'+(i+1),'=IF($F$1=1,'+expression.replace('{{LOCAL_ORIGIN}}',origin)+',0)']);
  await enter([['F1','0']]);
  for(let start=0;start<entries.length;start+=50){
    await enter(entries.slice(start,start+50));
    if(process.env.FORMULA_TEST_TRACE)console.log('Inserted through',cases[Math.min(start+49,cases.length-1)].name);
  }
  await enter([['F1','1']]);
  console.log('Entered '+entries.length+' formulas in the native workbook.');
  const first=await exportBook();
  const baselineTime=Date.now()/86400000+25569;
  const baseline=await readResults(first);
  if(process.env.FORMULA_TEST_TRACE)console.log('First export complete. Cached errors:',cases.filter((c,i)=>baseline['H'+(i+1)]?.type==='e').map(c=>c.name));
  await button('Save').click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  await button('Back to files').click();
  await importBook('Function audit reopened.xlsx',first);
  console.log('Reopened the exported XLSX.');
  await enter([['F1','0']]);
  const inactive=await readResults(await exportBook());
  await enter([['F1','1']]);
  const reopened=await readResults(await exportBook());
  const now=Date.now()/86400000+25569; // The browser context uses UTC.
  const failures=[],unavailable=[];
  for (const [i,{name,expected,expression}] of cases.entries()) {
    const ref='H'+(i+1),a=baseline[ref],b=reopened[ref],off=inactive[ref];
    const phases=[matches(expected,a,baselineTime),matches('0',off,now),matches(expected,b,now)];
    const detail={name,expression,expected,first:a?.value,off:off?.value,reopened:b?.value,types:[a?.type,off?.type,b?.type].join('/')};
    if (unavailableNames.has(name)) {
      const offline = expected.startsWith('external-');
      const expectedLimitation = offline ? !phases[2] && b?.type==='e' :
        matches('#VALUE!',a,baselineTime) && matches('#VALUE!',b,now);
      if (a?.formula && b?.formula && phases[1] && expectedLimitation) unavailable.push(detail);
      else failures.push(detail); // Includes a newly working function still labeled unavailable.
    } else if (!phases.every(Boolean)) failures.push(detail);
  }
  return {failures,unavailable};
}

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const workspace=createWorkspaceHandler({apiKey:'',models:[]});
  const server=createServer((req,res)=>{
    if(req.url==='/formula-test/value'){res.writeHead(200,{'Content-Type':'text/plain'});res.end('local formula response');return;}
    workspace(req,res);
  });
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=process.argv.includes('--webkit')?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const origin='http://127.0.0.1:'+server.address().port;
    const catalog=await loadCases();
    const filter=process.env.FORMULA_TEST_ONLY && new RegExp(process.env.FORMULA_TEST_ONLY);
    const cases=filter ? catalog.filter(test=>filter.test(test.name)) : catalog;
    assert.ok(cases.length,'Choose at least one function to check');
    const page=await browser.newPage({timezoneId:'UTC'});
    await page.goto(origin);
    await page.locator('#nav [data-view=Sheets]').click();
    await verifyLightweight(page);
    await page.close();
    const failures=[],unavailable=[];
    // Keep external-link recalculation separate from self-contained workbooks.
    for (const external of [false,true]) {
      const group=cases.filter(test=>test.expected.startsWith('external-')===external);
      if (!group.length) continue;
      const workbook=await browser.newPage({timezoneId:'UTC'});
      try {
        await workbook.goto(origin);
        const result=await verifyWorkbook(workbook,origin,catalog,group);
        failures.push(...result.failures);
        unavailable.push(...result.unavailable);
      } finally {await workbook.close();}
    }
    console.log(JSON.stringify({tested:cases.length,passed:cases.length-failures.length-unavailable.length,failures,unavailable},null,2));
    assert.equal(failures.length,0,'Workbook function regressions');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
