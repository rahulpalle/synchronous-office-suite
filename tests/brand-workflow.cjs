const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page=await browser.newPage({viewport:{width:1440,height:900}});
    page.on('pageerror',error=>console.error('Workspace:',error.message));
    const url=process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
    await page.goto(url);
    const nav=name=>page.locator('#nav').getByRole('button',{name,exact:true}).click();
    const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true});
    const dialog=page.locator('dialog.slide-library-dialog[open]');
    const label=name=>dialog.getByLabel(name,{exact:true});
    const summaries=await page.evaluate(async()=>{
      const lib=await chartLibrary('workbook'),totals=[];
      for(const template of sheetTemplates){
        const brand=brandPresets[0],content=templateWorkbook(template,brand);
        const blob=excelPackage({content,workbookBrand:brand});
        const book=lib.read(await blob.arrayBuffer(),{type:'array'});
        totals.push(book.Sheets.Summary.B2.v);
      }
      return totals;
    });
    assert.deepEqual(summaries.slice(0,3),[4700,104,1450]);assert.deepEqual(summaries.slice(4),[80,603]);
    assert.ok(Math.abs(summaries[3]-234/2370)<1e-12);
    await page.evaluate(()=>{
      const oldStyle={font:'Arial',colors:['222222','FFFFFF','88BBDD']};
      const legacy=Array.from({length:8},(_,i)=>({...oldStyle,id:'legacy-'+i,name:'Legacy '+i}));
      workspaceStorage.setItem(slideBrandKey,JSON.stringify(legacy));
    });
    await nav('Slides');await button('Brand kits').click();
    await label('Saved kit').selectOption('legacy-1');
    assert.equal(await label('Heading font').inputValue(),'Arial');
    assert.equal(await label('Saved kit').locator('optgroup[label="Starter kits"] option').count(),12);
    await label('Saved kit').selectOption({label:'Lagoon'});
    await label('Brand name').fill('Fieldwork');
    await label('Heading font').selectOption('Rubik');
    await label('Body font').selectOption('Carlito');
    await label('Accent').fill('#a43d70');
    await label('Accent 2').fill('#117c79');
    const image=await page.evaluate(()=>{
      const c=document.createElement('canvas');c.width=64;c.height=32;
      c.getContext('2d').fillRect(0,0,32,32);return c.toDataURL().split(',')[1];
    });
    await label('Upload logo').setInputFiles({name:'mark.png',mimeType:'image/png',buffer:Buffer.from(image,'base64')});
    await dialog.getByAltText('Brand logo').waitFor();
    await label('Use by default for new templates').check();
    await button('Save brand kit',dialog).click();await dialog.getByText('Brand kit saved.').waitFor();
    const [download]=await Promise.all([page.waitForEvent('download'),button('Export kit',dialog).click()]);
    const chunks=[];for await(const part of await download.createReadStream())chunks.push(part);
    const data=JSON.parse(Buffer.concat(chunks));assert.equal(data.brand.accents[1],'117C79');
    await button('Duplicate kit',dialog).click();await button('Save brand kit',dialog).click();
    const imported={...data,brand:{...data.brand,name:'Imported fieldwork'}};
    const [picker]=await Promise.all([page.waitForEvent('filechooser'),button('Import kit',dialog).click()]);
    await picker.setFiles({name:'import.brand.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(imported))});
    await dialog.getByText('Kit imported. Save to add it to your workspace.').waitFor();
    await button('Save brand kit',dialog).click();await button('Close',dialog).click();
    await page.reload();await nav('Slides');await button('Brand kits').click();
    assert.equal(await label('Saved kit').locator('optgroup[label="My kits"] option').count(),11);
    await page.setViewportSize({width:390,height:844});
    assert.equal(await dialog.evaluate(d=>d.scrollWidth<=d.clientWidth && d.getBoundingClientRect().right<=innerWidth),true);
    const [bad]=await Promise.all([page.waitForEvent('filechooser'),button('Import kit',dialog).click()]);
    await bad.setFiles({name:'bad.json',mimeType:'application/json',buffer:Buffer.from('{"version":1,"brand":{}}')});
    await dialog.getByText('Choose a Synchronous brand kit JSON file.').waitFor();
    assert.equal(await label('Saved kit').locator('optgroup[label="My kits"] option').count(),11);
    await button('Close',dialog).click();await page.setViewportSize({width:1440,height:900});
    async function build(section,category,template){
      const ready=async()=>{
        try{await page.locator('.office-frame:not([data-opening])').waitFor({timeout:120000});}
        catch(error){console.error(section,template,await page.locator('.office-notice, .office-status').allTextContents());throw error;}
      };
      await nav(section);await button('Templates').click();
      assert.equal(await label('Brand kit').locator('option:checked').textContent(),'Fieldwork');
      await label('Category').selectOption(category);await label('Search templates').fill(template);
      await button(template+' template',dialog).click();
      await ready();
      await button('Save').click();
      await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
      const bytes=await page.evaluate(async name=>{
        const file=files.find(f=>f.name===name),archive=await readOfficeArchive(await savedOfficeBlob(file));
        const get=async path=>(await archive.read(path,8000000))?.text();
        const slides=file.type==='Slide';
        return {body:await get(slides?'ppt/slides/slide1.xml':'word/document.xml'),
          style:await get(slides?'ppt/theme/theme1.xml':'word/styles.xml'),
          slides:archive.names.filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).length,
          logo:archive.names.some(n=>/^(ppt|word)\/media\/.*\.png$/i.test(n))};
      },template);
      await button('Back to files').click();await button(template).click();
      await ready();
      await button('Back to files').click();return bytes;
    }
    const deck=await build('Slides','Finance','Quarterly results');
    assert.equal(deck.slides,4);assert.equal(deck.logo,true);
    assert.match(deck.body,/Quarterly results/);assert.match(deck.body,/Rubik/);
    assert.match(deck.style,/117C79/i);assert.match(deck.style,/Carlito/);
    const doc=await build('Docs','Executive','Decision memo');
    assert.equal(doc.logo,true);assert.match(doc.body,/Decision requested/);
    assert.match(doc.style,/Rubik/);assert.match(doc.style,/Carlito/);assert.match(doc.style,/A43D70/i);
    console.log('Verified kit editing, default, duplicate and portable import/export. Branded PPTX and DOCX files saved and reopened with both fonts, accent colors and embedded logos.');
    await nav('Sheets');await button('Templates').click();await label('Category').selectOption('Finance');
    await button('Department budget template',dialog).click();
    const office=page.locator('.office-frame:not([data-opening])');await office.waitFor({timeout:120000});
    const frame=page.frameLocator('.office-frame');
    const address=frame.getByLabel('Cell address',{exact:true});
    await address.fill('B2');await address.press('Enter');
    await frame.locator('#cell-address[data-selection="B2"]').waitFor();
    const value=frame.getByLabel('Cell value or formula');await value.fill('19000');await value.press('Enter');
    await button('Save').click();await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
    await button('Back to files').click();await button('Department budget').click();await office.waitFor({timeout:120000});
    const budget=await page.evaluate(async()=>{
      const file=files.find(f=>f.name==='Department budget'),blob=await savedOfficeBlob(file),lib=await chartLibrary('workbook');
      const book=lib.read(await blob.arrayBuffer(),{type:'array',cellStyles:true});
      const zip=await readOfficeArchive(blob),styles=await (await zip.read('xl/styles.xml',1000000)).text();
      return {names:book.SheetNames,remaining:book.Sheets.Data.D2.v,summary:book.Sheets.Summary.B2.v,
        formula:book.Sheets.Summary.B2.f,styles,width:book.Sheets.Data['!cols'][0].width,
        theme:await (await zip.read('xl/theme/theme1.xml',1000000))?.text()};
    });
    assert.deepEqual(budget.names,['Data','Summary']);assert.equal(budget.remaining,3600);assert.equal(budget.summary,5700);
    assert.match(budget.formula,/SUM\(/i);assert.ok(budget.styles.includes('Rubik'));assert.ok(budget.width>=15);
    assert.ok(budget.theme?.includes('Carlito'),'Workbook theme should keep the chosen body font');
    assert.ok(budget.theme?.includes('Rubik'),'Workbook theme should keep the chosen heading font');
    assert.ok(budget.theme?.toUpperCase().includes('117C79'),'Workbook theme should keep the chosen secondary accent');
    console.log('Verified branded native workbook, edited budget, recalculated cross-tab summary and saved column widths.');
    await button('Back to files').click();await button('Actions for Department budget').click();await button('Use as template').click();
    await button('Templates').click();await label('Category').selectOption('Workspace templates');await button('Use Department budget',dialog).click();
    await office.waitFor({timeout:120000});
    const independent=await page.evaluate(async()=>{
      const [original,copy]=['Department budget','Department budget copy'].map(name=>files.find(f=>f.name===name));
      return original.officeBlob!==copy.officeBlob && !isWorkspaceTemplate(copy) && isWorkspaceTemplate(original) &&
        archiveHex(await archiveHash(await savedOfficeBlob(original)))===archiveHex(await archiveHash(await savedOfficeBlob(copy)));
    });assert.equal(independent,true);
    await button('Back to files').click();await nav('Charts');await button('Department budget').click();await button('Use worksheet').click();
    await page.locator('.report-plot svg').waitFor();
    const palette=page.getByLabel('Palette',{exact:true});
    await palette.selectOption({label:'Fieldwork'});await button('Apply palette to report').click();
    await page.getByLabel('File name',{exact:true}).fill('Fieldwork report');
    await button('Save').click();await button('Back to files').click();
    await page.reload();await nav('Charts');await button('Fieldwork report').click();
    const result=await page.evaluate(async()=>{
      const report=files.find(f=>f.name==='Fieldwork report').content,visual=report.pages[0].visuals[0];
      const points=chartGroups(report,visual,report.rows),newVisual=newReportVisual(report);
      return {valid:validChartReport(report),colors:reportPlotOption(visual,points,[]).color,applied:newVisual.appearance.brandPalette.name};
    });
    assert.equal(result.valid,true);assert.deepEqual(result.colors.slice(0,2),['#A43D70','#117C79']);
    assert.equal(result.applied,'Fieldwork');
    await button('Insert into Office').click();const insert=page.getByRole('dialog',{name:'Insert into Office'});
    await insert.getByLabel('Destination').selectOption({label:'Quarterly results · Presentation'});
    await button('Insert',insert).click();await button('Open Quarterly results',insert).click();
    await office.waitFor({timeout:120000});
    const chart=await page.evaluate(async()=>{
      const zip=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name==='Quarterly results')));
      const path=zip.names.find(p=>/^ppt\/charts\/chart[^/]*\.xml$/.test(p));
      return {xml:await (await zip.read(path,4000000)).text(),hasData:zip.names.some(p=>p.startsWith('ppt/embeddings/') && p.endsWith('.xlsx'))};
    });assert.match(chart.xml,/A43D70/i);assert.equal(chart.hasData,true);
    console.log('Verified a saved report palette in the reopened chart, new visuals and editable Office chart XML.');
    await button('Back to files').click();await nav('Forms');await button('New form').click();
    await page.getByLabel('File name',{exact:true}).fill('Fieldwork survey');
    await page.getByLabel('Question',{exact:true}).fill('What should we improve?');
    await page.getByLabel('Brand kit',{exact:true}).selectOption({label:'Fieldwork'});
    await button('Preview questions').click();assert.equal(await page.locator('.form-brand-heading').textContent(),'Fieldwork survey');
    await button('Save').click();await button('Back to files').click();await button('Fieldwork survey').click();
    await button('Preview questions').click();const heading=page.locator('.form-brand-heading');
    assert.equal(await heading.textContent(),'Fieldwork survey');assert.equal(await heading.locator('img').count(),1);
    assert.equal(await heading.evaluate(h=>getComputedStyle(h).borderInlineStartColor),'rgb(164, 61, 112)');
    console.log('Verified branded form preview and a reusable, independent workbook template copy.');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
