const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');

async function main(){
  let base=process.env.WORKSPACE_TEST_URL,server,browser;
  const live=Boolean(base);
  const csv={name:'counts.csv',mimeType:'text/csv',buffer:Buffer.from('Item,Quantity\nBirch clips,37')};
  const question='What quantity does the attached CSV give for Birch clips? Answer with just the number.';
  try{
    if(!live){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({models:['claude-opus-5-5'],anthropicKey:'test',queryModel:async(url,request)=>{
        const body=JSON.parse(request.body);
        assert.match(body.messages.at(-1).content[0].text,/Birch clips,37/);
        return Response.json({content:[{type:'text',text:'37'}]});
      }}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      base='http://127.0.0.1:'+server.address().port;
    }
    browser=process.env.WORKSPACE_BROWSER==='webkit'?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage({viewport:{width:1480,height:900}});
    page.setDefaultTimeout(10000);
    const prompt=page.getByPlaceholder('Work with Scout');
    const remove=name=>page.getByRole('button',{name:'Remove attachment '+name,exact:true});
    const errors=[],requests=[];
    page.on('pageerror',error=>errors.push(error.message));
    page.on('request',r=>{
      if(r.method()==='POST' && /(?:action=scout|\/api\/assistant)$/.test(r.url()))requests.push(r.postDataJSON());
    });
    await page.goto(base);
    await page.locator('#assistant').click();
    await page.evaluate(()=>loadAssistantModels());
    if(live)assert.ok(await page.evaluate(()=>assistantGuestMode && resolvedAssistantModel().startsWith('claude-')));
    await page.getByRole('button',{name:'New Scout conversation'}).click();
    await prompt.fill(question);
    await prompt.drop({files:csv});
    await remove(csv.name).waitFor();
    assert.equal(await prompt.inputValue(),question);
    assert.equal(await page.locator('.scout-drop-active').count(),0);
    assert.equal(requests.length,0);
    await page.getByRole('button',{name:'Send message',exact:true}).click();
    await page.locator('#assistant-thread .assistant-assistant p').first().waitFor({timeout:90000});
    assert.match(await page.locator('#assistant-thread .assistant-assistant p').first().innerText(),/\b37\b/);
    assert.equal(requests.length,1);
    assert.deepEqual(JSON.parse(requests[0].context).attachments.map(row=>[row.name,row.text]),[[csv.name,csv.buffer.toString()]]);
    assert.equal(await remove(csv.name).count(),0);
    console.log('PASS dropped CSV kept the draft and reached Scout only on Send. Scout answered 37.');
    if(live)return;

    await page.locator('#assistant-new').click();
    await page.locator('#assistant-thread').drop({files:[
      {name:'image.png',mimeType:'image/png',buffer:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+mExkAAAAASUVORK5CYII=','base64')},
      csv,{name:'unsupported.bin',mimeType:'application/octet-stream',buffer:Buffer.from([1])}
    ]});
    await remove(csv.name).waitFor();
    await page.locator('#assistant-status').filter({hasText:'unsupported.bin'}).waitFor();
    assert.ok(await page.evaluate(()=>assistantAttachments.get('upload:image.png').image.startsWith('data:image/jpeg;base64,')));
    await remove('image.png').click();
    const workbook=require('../vendor/charts/xlsx-0.20.3.min.js');
    const book=workbook.utils.book_new();
    workbook.utils.book_append_sheet(book,workbook.utils.aoa_to_sheet([['Item','Quantity'],['Pencils',12]]),'Stock');
    await prompt.drop({files:{name:'stock.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer:Buffer.from(workbook.write(book,{type:'array',bookType:'xlsx'}))}});
    await remove('stock.xlsx').waitFor();
    assert.deepEqual(await page.evaluate(()=>assistantAttachments.get('upload:stock.xlsx').matrix),[['Item','Quantity'],['Pencils',12]]);
    await remove('stock.xlsx').click();
    await page.locator('#assistant-file').setInputFiles(csv);
    await page.waitForFunction(()=>!assistantUploadQueues.has(assistantAttachments));
    assert.equal(await remove(csv.name).count(),1);

    const textFile=name=>({name,mimeType:'text/plain',buffer:Buffer.from('sample')});
    await prompt.drop({files:['a.txt','b.txt','c.txt','extra.txt'].map(textFile)});
    await page.locator('#assistant-status').filter({hasText:'four files'}).waitFor();
    assert.equal(await page.locator('[aria-label^="Remove attachment "]').count(),4);
    assert.equal(await remove('extra.txt').count(),0);
    await remove('c.txt').click();

    await page.evaluate(()=>{
      save([...files,create('Note','Drop test note','Workspace source for Scout.')]);
      navigate('Recent');
    });
    const file=page.getByRole('button',{name:'Drop test note',exact:true});
    for(const layout of ['Grid view','List view']){
      await page.getByRole('button',{name:layout,exact:true}).click();
      await file.dragTo(prompt);
      await remove('Drop test note').waitFor();
      assert.equal(await page.evaluate(()=>[...assistantAttachments.values()].find(s=>s.name==='Drop test note').text),'Workspace source for Scout.');
      await remove('Drop test note').click();
    }
    // Hold one file read open while changing chats, then finish it in its original draft.
    const oldThread=await page.evaluate(()=>{
      const read=File.prototype.text;
      File.prototype.text=async function(){
        if(this.name==='slow.txt')await new Promise(resolve=>{window.releaseScoutRead=resolve;});
        return read.call(this);
      };
      return assistantThreadId;
    });
    await prompt.drop({files:textFile('slow.txt')});
    await page.waitForFunction(()=>typeof window.releaseScoutRead==='function');
    assert.ok(await page.locator('#assistant-send').isDisabled());
    await page.locator('#assistant-new').click();
    await page.evaluate(()=>window.releaseScoutRead());
    assert.equal(await remove('slow.txt').count(),0);
    await page.locator('#assistant-tab-'+oldThread).click();
    await remove('slow.txt').waitFor();
    assert.deepEqual(errors,[]);
    console.log('PASS mixed drops, invalid files, attachment limits, removal, picker parity, grid and list dragging, and draft isolation.');
  }finally{
    await browser?.close();
    server?.closeAllConnections();
    if(server)await new Promise(resolve=>server.close(resolve));
  }
}
main().catch(error=>{console.error(error);process.exitCode=1;});
