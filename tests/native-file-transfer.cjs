// Exercise the library export and import entry points in two independent workspaces.
const assert=require('node:assert/strict');
const {chromium}=require('playwright');
const {createServer}=require('node:http');
const {mkdir}=require('node:fs/promises');
const {join}=require('node:path');
(async()=>{
  let server,browser;
  try{
    let base=process.env.WORKSPACE_TEST_URL;
    if(!base){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler());await new Promise(r=>server.listen(0,'127.0.0.1',r));base='http://127.0.0.1:'+server.address().port;
    }
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const source=await browser.newPage(),destination=await browser.newPage();
    const btn=(p,name)=>p.getByRole('button',{name,exact:true});
    await Promise.all([source.goto(base),destination.goto(base)]);
    const entries=await source.evaluate(async()=>{
      const report=Object.assign(newChartReport(),chartDataset([['Quarter','Actual','Plan'],['Q1',24,22],['Q2',30,28],['Q3',32,34],['Q4',40,38]]));
      report.source.name='Quarterly performance';report.pages[0].name='Performance';
      for(const [kind,title] of [['bar','Quarterly actuals'],['combo','Actuals and plan']]){
        report.pages[0].visuals.push({...newReportVisual(report,kind),title,x:'Quarter',y:'Actual',secondary:'Plan',aggregate:'Sum'});
      }
      report.pages.push(newChartPage('Trend'));
      report.pages[1].visuals.push({...newReportVisual(report,'line'),x:'Quarter',y:'Actual',title:'Quarterly trend',aggregate:'Sum'});
      const result=[];
      for(const type of ['Chart','Sheet','Doc','Slide','Drawing','Note','Form','Chat']){
        let file=create(type,'Quarterly review '+type);
        if(type==='Chart')file.content=report;
        if(type==='Note')Object.assign(file,{content:'Review Q4 performance',note:{labels:['Finance'],items:[{id:'task-1',text:'Review budget',done:true}]}});
        if(type==='Sheet')file.content=[['Quarter','Actual','Plan'],['Q1','24','22'],['Q2','30','28'],['Total','=SUM(B2:B3)','=SUM(C2:C3)']];
        if(type==='Slide')file.content=[['Quarterly performance','Actuals and plan'],['Q1 results','24 actual versus 22 planned']];
        if(type==='Doc')file.content={html:'<h1>Quarterly performance</h1><p>Actuals and plan</p>'};
        if(type==='Chat')file.content=['Review the quarterly results'];
        if(type==='Form')file.content={description:'Budget review',questions:['Approve this plan?']};
        let digest=null;
        if(officeDefaults[type]){
          const blob=nativeExport[type][3](file);digest=archiveHex(await archiveHash(blob));
          file=await commitOfficeBlob({...file,officeExtension:nativeExport[type][1]},undefined,blob);
        }else save([...files,file]);
        result.push({id:file.id,type,name:file.name,digest,page:types[type][1]});
      }
      return result;
    });
    for(const {id,type,name,page,digest} of entries){
      await source.evaluate(page=>navigate(page),page);
      await btn(source,'Actions for '+name).click();
      const downloading=source.waitForEvent('download');await btn(source.locator('#file-menu'),'Export Synchronous file').click();
      const download=await downloading,buffers=[];for await(const chunk of await download.createReadStream())buffers.push(chunk);
      const bytes=Buffer.concat(buffers);assert.equal(download.suggestedFilename(),name+'.sync');
      if(process.env.SYNCHRONOUS_QA_OUTPUT){await mkdir(process.env.SYNCHRONOUS_QA_OUTPUT,{recursive:true});await download.saveAs(join(process.env.SYNCHRONOUS_QA_OUTPUT,download.suggestedFilename()));}
      await destination.goto(base);await destination.locator('#new').click();
      const chosen=destination.waitForEvent('filechooser');await btn(destination,'Open Synchronous file').click();
      const chooser=await chosen;
      assert.equal(await chooser.element().getAttribute('accept'),'.sync,.syncfile');
      const filename=type==='Note' ? name+'.syncfile' : download.suggestedFilename();
      await chooser.setFiles({name:filename,mimeType:'application/octet-stream',buffer:bytes});
      await destination.waitForFunction(name=>activeEditor?.readFile?.()?.name===name,name,{timeout:30000});
      const got=await destination.evaluate(async name=>{
        const file=files.find(f=>f.name===name);
        return {id:file.id,type:file.type,linked:existingSharedId(file),digest:file.officeBlob?archiveHex(await archiveHash(await savedOfficeBlob(file))):null,content:file.content,note:file.note};
      },name);
      assert.notEqual(got.id,id);assert.equal(got.type,type);assert.equal(got.linked,null);assert.equal(got.digest,digest);
      if(type==='Chart')assert.deepEqual(got.content.pages.map(p=>p.visuals.length),[2,1]);
      if(type==='Note')assert.equal(got.note.items[0].done,true);
      if(type==='Form')assert.deepEqual(got.content.questions,['Approve this plan?']);
      if(type==='Chat')assert.deepEqual(got.content,['Review the quarterly results']);
      console.log('PASS native',type,'export opened as an independent editable copy');
    }
  }finally{await browser?.close();if(server)await new Promise(r=>server.close(r));}
})().catch(e=>{console.error(e);process.exitCode=1;});
