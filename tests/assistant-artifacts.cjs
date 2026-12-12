const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
const {writeFile}=require('node:fs/promises');
const {join}=require('node:path');

async function main(){
  const {createWorkspaceHandler}=await import('../server.mjs');
  let modelCalls=0;
  const server=createServer(createWorkspaceHandler({apiKey:'test',models:['test-author'],queryModel:async(_url,options)=>{
    const request=JSON.parse(options.body);
    assert.equal(request.tool_choice,'auto');
    assert.ok(request.tools.some(tool=>tool.name==='compose_workspace_file'));
    assert.match(request.input.at(-1).content,/"page":null/);
    modelCalls++;
    if(request.input.at(-1).content.includes('I need a project handoff')){
      const actions=[
        {action:'create_folder',name:'Handoff',destination:''},
        {action:'write_file',fileType:'Doc',name:'Handoff brief',destination:'Handoff',text:JSON.stringify('Confirm the launch date.')},
        {action:'write_file',fileType:'Slide',name:'Handoff deck',destination:'Handoff',text:JSON.stringify([['Next steps','Confirm launch']])},
        {action:'write_file',fileType:'Sheet',name:'Handoff tracker',destination:'Handoff',text:JSON.stringify([['Milestone','Count'],['Launch',1]])},
        {action:'write_file',fileType:'Chart',name:'Handoff dashboard',destination:'Handoff',text:JSON.stringify([['Milestone','Count'],['Launch',1]])},
        {action:'write_file',fileType:'Form',name:'Handoff feedback',destination:'Handoff',text:JSON.stringify(['What still needs an owner?'])},
        {action:'open_file',file:'Handoff'}
      ];
      return Response.json({output:[{type:'function_call',name:'run_workspace_actions',arguments:JSON.stringify({actions})}]});
    }
    return Response.json({output:[{type:'function_call',name:'compose_workspace_file',arguments:JSON.stringify({title:'Independent draft',sections:[{heading:'Plan',body:'Review the candidate milestones.'}]})}]});
  }}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
  const page=await browser.newPage({viewport:{width:1280,height:850}});page.setDefaultTimeout(12000);
  const errors=[];page.on('pageerror',e=>errors.push(e.message));
  const button=(name,root=page)=>root.getByRole('button',{name,exact:true});
  const chooseModel=async model=>{
    if(model==='local'){
      await button('Workspace settings').click();
      await page.locator('#settings-dialog').getByRole('tab',{name:'Scout'}).click();
      await page.locator('#settings-model').selectOption(model);
      await button('Close settings').click();
    }else{
      await page.locator('#assistant-model-trigger').click();
      await button(model,page.locator('#assistant-model-options')).click();
    }
  };
  try{
    await page.goto('http://127.0.0.1:'+server.address().port);
    await page.evaluate(()=>{
      const left=create('Sheet','Daily sales',[['Region','Total'],['East','10'],['West','30'],['East','5']]);
      const right=create('Sheet','Territories',[['Region','Lead'],['East','Mina'],['West','Lee']]);
      save([...files,left,right]);
    });
    await button('Charts',page.locator('#nav')).click();await button('New chart').click();
    await button('Choose data').click();await page.getByLabel('Workspace sheet',{exact:true}).selectOption({label:'Daily sales'});
    await button('Use worksheet').click();
    await button('Join worksheet').click();await page.getByLabel('Join source',{exact:true}).selectOption({label:'Territories'});
    await button('Apply join').click();
    await page.getByLabel('Category',{exact:true}).selectOption('Lead');
    await page.getByLabel('Page filter').selectOption('Region');await page.getByLabel('Filter value').selectOption({label:'East'});
    await button('Refresh worksheet').click();await page.getByText('3 fields',{exact:false}).first().waitFor();
    for(const [type,name] of [['Doc','Market brief'],['Slide','Market review']]) {
      await button('Insert into Office').click();
      const box=page.getByRole('dialog',{name:'Insert into Office'});await box.getByLabel('Destination').selectOption(type);
      await box.getByLabel('File name').fill(name);await button('Insert',box).click();
      await button('Open '+name,box).waitFor();await button('Close dialog',box).click();
    }
    await page.getByLabel('Visual type').selectOption('table');
    await button('Insert into Office').click();
    const box=page.getByRole('dialog',{name:'Insert into Office'});
    await box.getByLabel('Destination').selectOption({label:'Market brief · Document'});await button('Insert',box).click();
    await button('Open Market brief',box).waitFor();await button('Close dialog',box).click();
    await page.getByLabel('Visual type').selectOption('column');
    await button('Save',page.locator('#editor')).click();
    await page.locator('#assistant').click();
    const prompt=page.locator('#assistant-prompt');
    await prompt.fill('Unsent Scout draft');
    for(const viewport of [{width:320,height:480},{width:1280,height:850}]){
      await page.setViewportSize(viewport);
      for(const trigger of ['assistant-add-icon','assistant-projects','assistant-document-context','assistant-model-trigger']){
        await page.locator('#'+trigger).click();
        const popup=page.locator('#assistant-form details[open] .scout-popup');
        const menu=await popup.boundingBox(),composer=await page.locator('#assistant-form').boundingBox();
        assert.ok(menu && menu.y>=0 && menu.y+menu.height<=composer.y,trigger+' must open above the composer');
        assert.ok(Math.abs(menu.x-composer.x)<2 && Math.abs(menu.width-composer.width)<2,trigger+' must align with the composer');
      }
      await page.keyboard.press('Escape');
      assert.equal(await prompt.inputValue(),'Unsent Scout draft');
    }
    await chooseModel('local');
    assert.equal(await page.getByRole('button',{name:'Create slides with charts',includeHidden:true}).count(),0);
    const restoreGrouping=await page.evaluateHandle(()=>{
      const original=chartGroups;
      chartGroups=()=>{throw new ReferenceError('reportErrorKinds is not defined');};
      return ()=>{chartGroups=original;};
    });
    await page.locator('#assistant-prompt').fill('Turn this report into a presentation with graphs');
    await page.locator('#assistant-prompt').press('Enter');
    await page.getByText('Something went wrong. Try again.',{exact:true}).waitFor();
    assert.equal(await prompt.inputValue(),'Turn this report into a presentation with graphs');
    await restoreGrouping.evaluate(restore=>restore());
    await restoreGrouping.dispose();
    await prompt.press('Enter');
    const artifact=page.locator('#assistant-thread .assistant-file-link');await artifact.waitFor();
    assert.equal(await page.evaluate(async()=>{
      const link=assistantConversation().content.at(-1).links[0];
      const slide=files.find(file=>file.id===link.id);
      const archive=await readOfficeArchive(await savedOfficeBlob(slide));
      return archive.names.some(name=>/^ppt\/charts\/chart[^/]+\.xml$/.test(name));
    }),true);
    assert.equal(await page.locator('#nav [data-thread]').count(),0);
    assert.equal(await page.locator('#assistant-prompt').evaluate(el=>getComputedStyle(el).outlineStyle),'none');
    await prompt.fill('build me a entire mock financial dashboard');
    await prompt.press('Enter');
    const dashboardLink=button('Open Mock Financial Dashboard',page.locator('#assistant-thread'));
    await dashboardLink.waitFor();
    assert.equal(await page.evaluate(()=>{
      const report=files.find(file=>file.name==='Mock Financial Dashboard')?.content;
      return validChartReport(report) && report.source.name==='Synthetic monthly financial data' &&
        report.rows.length===12 && report.pages[0].visuals.filter(visual=>visual.kind==='kpi').length===3;
    }),true);
    await dashboardLink.click();
    await page.getByText('Monthly revenue',{exact:true}).first().waitFor();
    await page.locator('#assistant-new').click();await page.locator('#assistant-document-context').click();await page.getByRole('radio',{name:'No workspace context'}).check();
    await chooseModel('test-author');await page.locator('#assistant-prompt').fill('Draft a memo about milestones');await page.locator('#assistant-send').click();
    await button('Open Independent draft').waitFor();assert.equal(modelCalls,1);
    await prompt.fill('I need a project handoff. Put a brief, presentation, tracker, dashboard, and feedback form in a new Handoff folder and open it.');
    await prompt.press('Enter');
    await button('Open Handoff feedback',page.locator('#assistant-thread')).waitFor();
    await page.waitForFunction(()=>files.some(file=>file.id===folder && file.name==='Handoff'));
    assert.deepEqual(await page.evaluate(()=>files.filter(file=>file.parent===folder).map(file=>file.type).sort()),
      ['Chart','Doc','Form','Sheet','Slide']);
    await page.locator('#assistant-new').click();await chooseModel('local');
    await page.locator('#assistant-file').setInputFiles([
      {name:'Revenue.csv',mimeType:'text/csv',buffer:Buffer.from('Region,Amount\nEast,0')},
      {name:'Memos.csv',mimeType:'text/csv',buffer:Buffer.from('Owner,Memo\nMina,=2+3')}
    ]);
    await page.waitForFunction(()=>document.querySelector('#assistant-attachments').children.length===2);
    await page.locator('#assistant-prompt').fill('Combine the attached tables into a workbook');
    await page.locator('#assistant-send').click();await button('Open Revenue.csv workbook').waitFor();
    const workbook=await page.evaluate(async()=>{
      const record=files.find(f=>f.name==='Revenue.csv workbook'),lib=await chartLibrary('workbook');
      const book=lib.read(await (await savedOfficeBlob(record)).arrayBuffer(),{type:'array'});
      return [book.SheetNames,book.Sheets['Revenue.csv'].B2.v,book.Sheets['Memos.csv'].B2.v,Boolean(book.Sheets['Memos.csv'].B2.f)];
    });
    assert.deepEqual(workbook,[['Revenue.csv','Memos.csv'],0,'=2+3',false]);
    await page.reload();
    const results=await page.evaluate(async()=>{
      const lib=await chartLibrary('workbook');
      const results=[];
      for(const name of ['Market brief','Market review']){
        const item=files.find(file=>file.name===name),blob=await savedOfficeBlob(item);
        const packageData=lib.CFB.read(new Uint8Array(await blob.arrayBuffer()),{type:'array'});
        if(new Set(packageData.FullPaths).size!==packageData.FullPaths.length)throw Error('Duplicate Office package entry in '+name);
        const archive=await readOfficeArchive(blob);
        const chart=archive.names.find(n=>/\/charts\/chart[^/]+\.xml$/.test(n));
        const book=archive.names.find(n=>n.endsWith('.xlsx'));
        const sheet=lib.read(await (await archive.read(book,2**20)).arrayBuffer(),{type:'array'});
        const main=await (await archive.read(item.type==='Doc'?'word/document.xml':'ppt/presentation.xml',2**20)).text();
        results.push({name,chart:await (await archive.read(chart,2**20)).text(),rows:lib.utils.sheet_to_json(sheet.Sheets.Data,{header:1}),main,bytes:Array.from(new Uint8Array(await blob.arrayBuffer()))});
      }
      return results;
    });
    for(const result of results){
      assert.deepEqual(result.rows,[['Lead','Total'],['Mina',15]]);
      assert.match(result.chart,/<c:barChart>/);assert.match(result.chart,/<c:externalData/);
      if(result.name==='Market brief'){assert.match(result.main,/<w:tbl/);assert.match(result.main,/<w:drawing/);assert.match(result.main,/Mina/);}
      else assert.match(result.main,/id="257"/);
      if(process.env.OFFICE_QA_ARTIFACTS)await writeFile(join(process.env.OFFICE_QA_ARTIFACTS,result.name+(result.name==='Market brief'?'.docx':'.pptx')),Buffer.from(result.bytes));
    }
    const home=page.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true});
    for(const [library,name] of [['Docs','Market brief'],['Slides','Market review']]){
      await button(library,page.locator('#nav')).click();await button(name).click();await home.waitFor({timeout:90000});
      if(library==='Docs'){
        await button('Insert workspace chart').click();
        const picker=page.locator('#file-action-dialog');
        await picker.getByLabel('Visual',{exact:true}).waitFor();
        await button('Insert',picker).click();await picker.waitFor({state:'hidden',timeout:90000});
        await home.waitFor({timeout:90000});
      }
      await page.getByLabel('Export format',{exact:true}).selectOption('pdf');
      const downloaded=page.waitForEvent('download',{timeout:60000});await button('Export').click();
      const file=await downloaded;assert.equal(await file.failure(),null);
      const stream=await file.createReadStream(),chunks=[];for await(const chunk of stream)chunks.push(chunk);
      const pdf=Buffer.concat(chunks);assert.equal(pdf.subarray(0,4).toString(),'%PDF');
      if(process.env.OFFICE_QA_ARTIFACTS)await writeFile(join(process.env.OFFICE_QA_ARTIFACTS,name+'.pdf'),pdf);
    }
    assert.deepEqual(errors,[]);
    console.log('Passed worksheet join, refresh, filtered chart insertion, editable workbook values, append to existing document, assistant-created presentation and mock financial dashboard, context exclusion, model tool call and persistence.');
  } catch(error) {
    console.error(errors,await page.locator('dialog[open], #assistant-status, .office-status, .office-notice:not([hidden])').allTextContents());
    throw error;
  } finally {await browser.close();server.closeAllConnections();server.close();}
}
main().catch(e=>{console.error(e);process.exitCode=1;});
