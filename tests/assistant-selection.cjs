const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

async function main(){
  const {createWorkspaceHandler}=await import('../server.mjs');
  const reviewing=Promise.withResolvers(),continueReview=Promise.withResolvers();
  const server=createServer(createWorkspaceHandler({apiKey:'fixture',models:['fixture'],queryModel:async(_url,options)=>{
    const request=JSON.parse(options.body);
    assert.deepEqual(request.tools.map(tool=>tool.name),['edit_office_selection']);
    const message=request.input.at(-1).content;
    if(message.includes('Rewrite the stale selection')){
      assert.match(message,/"selection":\{"text":"new text"\}/);
      reviewing.resolve();
      await continueReview.promise;
    }else assert.match(message,/"selection":\{"text":"old text"\}/);
    assert.doesNotMatch(message,/Keep this paragraph/);
    return Response.json({output:[{type:'function_call',name:'edit_office_selection',arguments:'{"replacement":"new text"}'}]});
  }}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
  const page=await browser.newPage({viewport:{width:1450,height:900}});
  page.setDefaultTimeout(12000);
  const errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  const button=name=>page.getByRole('button',{name,exact:true});
  async function send(prompt){
    const input=page.locator('#assistant-prompt');
    await input.fill(prompt);await input.press('Enter');
  }
  async function apply(prompt,name){
    await send(prompt);
    try{
      await page.locator('#assistant-thread .assistant-assistant').filter({hasText:'Updated and saved the selection in “'+name+'”'}).last().waitFor();
    }catch(error){throw Error(name+' · '+await page.locator('#assistant-status').innerText(),{cause:error});}
  }
  try{
    await page.goto('http://127.0.0.1:'+server.address().port);
    const {before,ids:fileIds}=await page.evaluate(()=>{
      const before=files.filter(file=>['Doc','Sheet','Slide'].includes(file.type)).map(file=>file.id);
      const fixtures=[
        create('Doc','Working doc','Keep this paragraph\nold text'),
        create('Sheet','Working sheet',[['Keep','old value'],['Keep too','12']]),
        create('Slide','Working deck',[['Keep title','long old body'],['Keep next slide','Other']]),
        create('Sheet','Native sheet',[['Keep','old formula'],['Keep too','12']]),
        create('Doc','Native doc','Keep this line\nold native text'),
        create('Slide','Native deck',[['Title to edit','Body to keep'],['Other slide','Keep this too']])
      ];
      save([...files,...fixtures]);
      return {before,ids:fixtures.map(file=>file.id)};
    });
    const open=async(id,lightweight=true)=>{
      await page.evaluate(({id,lightweight})=>openWorkspaceFile(files.find(file=>file.id===id),false,{lightweight}),{id,lightweight});
      await page.waitForFunction(id=>activeEditor?.readFile().id===id,id);
      if(!lightweight)await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    };
    await open(fileIds[0]);
    await button('Scout').click();
    await page.locator('#assistant-document-context').click();
    await page.getByRole('radio',{name:'Use current Office selection'}).check();
    const selectLastParagraph=()=>page.locator('.document-page').evaluate(doc=>{
      const range=document.createRange();range.selectNodeContents(doc.lastElementChild);
      const selection=window.getSelection();
      doc.focus();selection.removeAllRanges();selection.addRange(range);
      doc.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
    });
    await selectLastParagraph();
    await send('Set selected cells to 42');
    await page.locator('#assistant-status').filter({hasText:'Select cells in a spreadsheet'}).waitFor();
    assert.match(await page.locator('.document-page').textContent(),/old text/);
    await apply('Rewrite this more plainly','Working doc');
    assert.deepEqual(await page.evaluate(id=>documentContent(files.find(file=>file.id===id)).textContent,fileIds[0]),'Keep this paragraphnew text');
    await selectLastParagraph();
    await send('Rewrite the stale selection');
    await Promise.race([reviewing.promise,new Promise((_,reject)=>setTimeout(()=>reject(Error('Model did not receive the selected text.')),12000).unref())]);
    await page.locator('.document-page').evaluate(doc=>{
      doc.lastElementChild.textContent='Newer user edit';
      doc.dispatchEvent(new InputEvent('input',{bubbles:true}));
    });
    continueReview.resolve();
    await page.locator('#assistant-status').filter({hasText:'The file changed'}).waitFor();
    assert.match(await page.locator('.document-page').textContent(),/Newer user edit/);
    await button('Save').click();
    await open(fileIds[1]);
    await page.locator('#assistant-model-trigger').click();
    await page.locator('#assistant-model').selectOption('local');
    await page.locator('#assistant-model-trigger').click();
    await page.locator('.sheet-grid input').nth(1).click();
    await apply('Set selected cells to 42','Working sheet');
    assert.deepEqual(await page.evaluate(id=>workbookSheets(files.find(file=>file.id===id).content)[0].rows,fileIds[1]),[['Keep','42'],['Keep too','12']]);
    await open(fileIds[2]);
    await page.getByRole('textbox',{name:'Slide body'}).evaluate(field=>{field.focus();field.setSelectionRange(5,8);});
    await apply('Replace selection with fresh','Working deck');
    assert.deepEqual(await page.evaluate(id=>files.find(file=>file.id===id).content.map(slide=>slide.slice(0,2)),fileIds[2]),
      [['Keep title','long fresh body'],['Keep next slide','Other']]);
    await open(fileIds[3],false);
    const frame=page.frameLocator('.office-frame');
    const address=frame.getByRole('textbox',{name:'Cell address'});
    await address.fill('B1',{timeout:90000});await address.press('Enter',{timeout:90000});
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-address').dataset.selection==='B1');
    await apply('Set selected cells to =SUM(20;22)','Native sheet');
    const saved=await page.evaluate(async id=>{
      const file=files.find(item=>item.id===id);
      const lib=await chartLibrary('workbook');
      const book=lib.read(await (await savedOfficeBlob(file)).arrayBuffer());
      return [book.Sheets[book.SheetNames[0]].A1.v,book.Sheets[book.SheetNames[0]].B1.f];
    },fileIds[3]);
    assert.deepEqual(saved,['Keep','SUM(20,22)']);
    await open(fileIds[4],false);
    await frame.getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    await frame.locator('#qtcanvas').evaluate(canvas=>{
      canvas.focus();
      officeThread.postMessage({kind:'move-text-cursor',boundary:'end',extend:false});
      officeThread.postMessage({kind:'move-text-cursor',boundary:'line-start',extend:true});
    });
    await apply('Replace selection with new native text','Native doc');
    assert.match(await page.evaluate(id=>files.find(file=>file.id===id).officeExcerpt,fileIds[4]),/Keep this line\s+new native text/);
    await open(fileIds[5],false);
    await frame.getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    await frame.locator('#qtcanvas').focus();
    await page.keyboard.press('Tab');
    await apply('Replace selection with Edited box','Native deck');
    const slideText=await page.evaluate(id=>files.find(file=>file.id===id).officeExcerpt,fileIds[5]);
    assert.match(slideText,/Edited box/);
    assert.match(slideText,/Other slide/);
    assert.ok(slideText.includes('Title to edit') || slideText.includes('Body to keep'));
    assert.deepEqual(await page.evaluate(()=>files.filter(file=>['Doc','Sheet','Slide'].includes(file.type)).map(file=>file.id)),[...before,...fileIds]);
    assert.deepEqual(errors,[]);
    console.log('Passed in-place selection edits in lightweight and embedded document, spreadsheet, and presentation editors.');
  }finally{await browser.close();server.closeAllConnections();server.close();}
}
main().catch(error=>{console.error(error);process.exitCode=1;});
