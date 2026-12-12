const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

async function main(){
  const live=process.env.SCOUT_EDIT_TEST_URL;
  let server,browser,ids,calls=0;
  try{
    let url=live;
    if(!live){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({apiKey:'fixture',models:['fixture'],queryModel:async(_url,options)=>{
        const body=JSON.parse(options.body),message=body.input.at(-1).content;
        assert.ok(body.tools.some(t=>t.name==='edit_workspace_file'));
        const doc=message.includes('Replace the words');
        const fileId=doc?ids.doc:ids.sheet;
        assert.ok(message.includes(fileId));
        const edit=doc?{operation:'replace_text',find:'Friday',text:'Monday'}:
          {operation:'append_rows',worksheet:'Cash Flow',rows:[[13,130],[14,140]]};
        calls++;
        return Response.json({output:[{type:'function_call',name:'edit_workspace_file',arguments:JSON.stringify({fileId,edit})}]});
      }}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      url='http://127.0.0.1:'+server.address().port;
    }
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage();
    page.setDefaultTimeout(15000);
    await page.goto(url);
    ids=await page.evaluate(async()=>{
      const rows=[['Month','Amount'],...Array.from({length:12},(_,i)=>[String(i+1),String((i+1)*10)])];
      const sheet=create('Sheet','Scout QA forecast',{worksheets:[{name:'Notes',rows:[['Keep','=1+2']]},{name:'Cash Flow',rows}]});
      const doc=create('Doc','Scout QA brief',{html:'<p>Keep this paragraph.</p><p>Due <strong>Fri</strong>day.</p>'});
      save([...files,sheet,doc]);
      await commitOfficeBlob({...sheet,officeExtension:'xlsx'},sheet,excelPackage(sheet));
      openAssistantThread(null);
      const thread={...create('Chat','Forecast check'),id:assistantThreadId,assistantChat:true};
      writeAssistantMessage(thread,'assistant','Created Scout QA forecast.',{links:[{id:sheet.id,name:sheet.name}]});
      await loadAssistantModels();return {sheet:sheet.id,doc:doc.id};
    });
    if(live)assert.match(await page.evaluate(()=>resolvedAssistantModel()),/^claude-/);
    const ask=async(text,id)=>{
      const before=await page.evaluate(id=>files.find(f=>f.id===id).officeBlob || '',id);
      await page.getByPlaceholder('Work with Scout').fill(text);
      await page.locator('#assistant-send').click();
      await page.waitForFunction(()=>!assistantRequests.size,null,{timeout:90000});
      const result=await page.evaluate(id=>({blob:files.find(f=>f.id===id).officeBlob,reply:assistantConversation()?.content.at(-1),
        status:document.getElementById('assistant-status').textContent}),id);
      assert.ok(result.blob && result.blob!==before,JSON.stringify(result));
      assert.equal(result.reply?.links?.[0]?.id,id,JSON.stringify(result));
      assert.equal(await page.locator('.assistant-progress:visible').count(),0);
    };
    await page.evaluate(()=>navigate('Charts'));
    await ask('Extend the existing Scout QA forecast. Append these two rows to its Cash Flow worksheet: month 13 amount 130, month 14 amount 140.',ids.sheet);
    await page.getByRole('button',{name:'Open Scout QA forecast',exact:true}).last().click();
    await page.waitForFunction(id=>activeEditor?.readFile().id===id,ids.sheet);
    await page.reload();
    const result=await page.evaluate(async ids=>{
      const file=files.find(f=>f.id===ids.sheet),lib=await chartLibrary('workbook');
      const book=lib.read(await (await savedOfficeBlob(file)).arrayBuffer());
      return {names:book.SheetNames,rows:lib.utils.sheet_to_json(book.Sheets['Cash Flow'],{header:1}),
        formula:book.Sheets.Notes.B1.f,count:files.filter(f=>f.name==='Scout QA forecast').length};
    },ids);
    assert.deepEqual(result.names,['Notes','Cash Flow']);assert.equal(result.count,1);
    assert.equal(result.formula,'1+2');assert.deepEqual(result.rows,[['Month','Amount'],...Array.from({length:14},(_,i)=>[i+1,(i+1)*10])]);
    console.log('PASS follow-up edited the original multitab workbook, preserved existing values and another tab’s formula, opened the file link and survived reload');
    await page.evaluate(id=>openWorkspaceFile(files.find(f=>f.id===id)),ids.doc);
    await page.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    await page.evaluate(()=>openAssistantThread(null));
    await ask('Replace the words "Friday" with "Monday" in the open document.',ids.doc);
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    await page.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    assert.equal(await page.evaluate(async()=>{
      await activeEditor.requestContext();
      return activeEditor.readFile().officeExcerpt;
    }).then(s=>s.replace(/\s+/g,' ').trim()),'Keep this paragraph. Due Monday.');
    console.log('PASS open document shows the saved replacement and preserves surrounding text');
    await page.reload();
    assert.match(await page.evaluate(id=>files.find(f=>f.id===id).officeExcerpt,ids.doc),/Due Monday/);
    await page.evaluate(()=>openPluginDetail(pluginApps.find(a=>a.name==='Krayin')));
    for(const link of await page.locator('.plugin-data-note a').all()){
      const style=await link.evaluate(a=>[getComputedStyle(a).color,getComputedStyle(a).textDecorationLine]);
      assert.deepEqual(style,['rgb(255, 255, 255)','underline']);
    }
    assert.equal(await page.locator('.plugin-data-note a').count(),2);
    console.log('PASS plugin terms and privacy links are white and underlined');
    if(!live){
      assert.equal(calls,2);
      const checked=await page.evaluate(async ids=>{
        const edit=(file,change)=>scoutEditOfficeFile(file,change,new AbortController());
        const doc=files.find(f=>f.id===ids.doc);
        const revised=await edit(doc,{operation:'append_text',text:'Review Thursday.\nSend Friday.'});
        const sheet=files.find(f=>f.id===ids.sheet);
        const saved=await edit(sheet,{operation:'set_cells',worksheet:'Cash Flow',startCell:'B2',rows:[[42]]});
        const book=await chartWorkbook(saved);
        const errors=[];
        for(const [file,change] of [
          [sheet,{operation:'append_rows',worksheet:'Cash Flow',rows:[[15,150]]}],
          [saved,{operation:'set_cells',worksheet:'Missing',startCell:'A1',rows:[[0]]}],
          [revised,{operation:'replace_text',find:'Missing paragraph',text:'Replacement'}]
        ]){try{await edit(file,change);}catch(e){errors.push(e.message);}}
        return {text:revised.officeExcerpt,cells:book.read('Cash Flow').slice(0,3),errors,
          revisions:[ids.doc,ids.sheet].map((id,i)=>files.find(f=>f.id===id).officeBlob===[revised,saved][i].officeBlob)};
      },ids);
      assert.match(checked.text,/Due Monday\.\nReview Thursday\.\nSend Friday\./);
      assert.deepEqual(checked.cells,[['Month','Amount'],[1,42],[2,20]]);
      assert.match(checked.errors.join('\n'),/file changed/i);assert.equal(checked.errors.length,3);
      assert.deepEqual(checked.revisions,[true,true]);
      console.log('PASS document append, targeted cell updates, stale revisions, missing sheets and unmatched passages');
    }
  }finally{await browser?.close();server?.closeAllConnections();server?.close();}
}
main().catch(error=>{console.error(error);process.exitCode=1;});
