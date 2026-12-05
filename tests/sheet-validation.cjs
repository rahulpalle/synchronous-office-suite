// Confirm the rule editor changes the workbook and round-trips through the XLSX importer.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
async function check(page){
  const btn=(root,label)=>root.getByRole('button',{name:label,exact:true});
  await btn(page.locator('#nav'),'Sheets').click();await btn(page,'Weekly metrics').click();
  const frame=page.frameLocator('.office-frame'),address=frame.getByLabel('Cell address');
  const openRule=async()=>{
    await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
    await address.fill('D2:D4');await address.press('Enter');
    await frame.getByRole('tab',{name:'Data',exact:true}).click();
    await frame.locator('#commands [data-command=".uno:Validation"]').click();
    await dialog.waitFor();
  };
  const dialog=frame.getByRole('dialog',{name:'Data validation',exact:true});
  const select=(name,value)=>dialog.getByLabel(name,{exact:true}).selectOption(value);
  const fill=(name,value)=>dialog.getByLabel(name,{exact:true}).fill(value);
  async function savedRule(){
    await btn(page,'Save').click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved on this browser');
    return page.evaluate(async()=>{
      const pkg=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name==='Weekly metrics')));
      const text=await(await pkg.read('xl/worksheets/sheet1.xml',4000000)).text();
      const doc=new DOMParser().parseFromString(text,'application/xml'),rule=doc.getElementsByTagNameNS('*','dataValidation')[0];
      return rule && {range:rule.getAttribute('sqref'),type:rule.getAttribute('type'),lower:rule.getElementsByTagNameNS('*','formula1')[0]?.textContent,upper:rule.getElementsByTagNameNS('*','formula2')[0]?.textContent,message:rule.getAttribute('error')};
    });
  }
  await openRule();await select('Allow','WHOLE');await select('Condition','BETWEEN');
  await fill('First value','5');await fill('Second value','20');
  await dialog.locator('summary').click();await dialog.getByLabel('Show an error message').check();
  await fill('Error message','Enter a quantity between 5 and 20.');
  await btn(dialog,'Apply rule').click();await dialog.waitFor({state:'hidden'});
  assert.deepEqual(await savedRule(),{range:'D2:D4',type:'whole',lower:'5',upper:'20',message:'Enter a quantity between 5 and 20.'});
  await address.fill('D3');await address.press('Enter');
  const formula=frame.getByLabel('Cell value or formula');
  async function savedCell(){
    await savedRule();
    return page.evaluate(async()=>{
      const pkg=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name==='Weekly metrics')));
      const xml=await(await pkg.read('xl/worksheets/sheet1.xml',4000000)).text();
      return new DOMParser().parseFromString(xml,'application/xml').querySelector('[r="D3"]')?.textContent;
    });
  }
  await formula.fill('9');await formula.press('Enter');
  assert.equal(await savedCell(),'9','A valid formula-bar entry must reach the selected cell.');
  await formula.fill('33');await formula.press('Enter');
  assert.equal(await savedCell(),'9','The rule must reject an invalid formula-bar entry.');
  await btn(page,'Back to files').click();await btn(page,'Weekly metrics').click();
  await openRule();assert.equal(await dialog.getByLabel('First value').inputValue(),'5');
  await fill('First value','9');await btn(dialog,'Cancel').click();
  await openRule();assert.equal(await dialog.getByLabel('First value').inputValue(),'5');
  await select('Allow','ANY');await btn(dialog,'Apply rule').click();await dialog.waitFor({state:'hidden'});
  assert.equal(await savedRule(),undefined);
  for(const [type,kind,expression] of [
    ['DECIMAL','decimal','1.25'],['DATE','date','45292'],['TIME','time','0.5'],
    ['TEXT_LEN','textLength','5'],['CUSTOM','custom','D2>0'],['LIST','list','"Open";"Closed"']
  ]){
    await openRule();await select('Allow',type);
    if(type==='CUSTOM')await fill('Formula',expression);
    else if(type==='LIST')await fill('List or cell range',expression);
    else {await select('Condition','GREATER');await fill('Value',expression);}
    await btn(dialog,'Apply rule').click();await dialog.waitFor({state:'hidden'});
    const saved=await savedRule();assert.equal(saved.type,kind);assert.equal(saved.range,'D2:D4');
    assert.ok(saved.lower,type+' needs a saved comparison value or expression');
  }
  console.log('Sheets saved, reopened and removed rules across D2:D4, enforced the rule on formula-bar input and exported every validation type.');
}
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const page=await browser.newPage({viewport:{width:1440,height:900}});
    await page.goto('http://127.0.0.1:'+server.address().port);await check(page);
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
