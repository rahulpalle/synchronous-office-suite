const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
(async()=>{
  let base=process.env.WORKSPACE_TEST_URL,server;
  if(!base){
    const {createWorkspaceHandler}=await import('../server.mjs');
    server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
    await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
    base='http://127.0.0.1:'+server.address().port;
  }
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH}).catch(error=>{server?.close();throw error;});
  const page=await browser.newPage(),dialog=page.locator('#file-action-dialog'),frame=page.frameLocator('.office-frame');
  const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true});
  const rows=dialog.locator('.slide-timeline > li'),control=(i,k)=>rows.nth(i).getByLabel(k,{exact:true});
  try{
    await page.goto(base+'/#slides');
    await page.evaluate(()=>{save([...files,create('Slide','Motion sample',[['Trigger','Travel and turn','','',{}],['Next slide','End','','',{}]])]);navigate('Slides');});
    await button('More file actions').click();await button('Animation timeline').click();await button('Motion sample',dialog).click();
    for(const [i,effect] of ['motion','spin','scale'].entries()){
      await button('Add effect',dialog).click();await control(i,'Effect').selectOption(effect);
      await control(i,'Duration (seconds)').fill('1');
      if(i===0)await control(i,'Path preset').selectOption({label:'Curve'});
      if(i===1)await control(i,'Rotation (degrees)').fill('40');
      if(i===2)await control(i,'Scale (%)').fill('150');
    }
    await button('Save timeline',dialog).click();await dialog.waitFor({state:'hidden'});
    async function inspect(){return await page.evaluate(async()=>{const f=files.find(f=>f.name==='Motion sample'),pkg=await editableOfficePackage(await savedOfficeBlob(f)),d=pkg.doc(presentationSlides(pkg)[0]);
      return readSlideTimeline(d).steps.map(s=>({effect:s.effect,path:s.path,angle:s.angle,percent:s.percent}));});}
    assert.deepEqual((await inspect()).map(x=>x.effect),['motion','spin','scale']);
    await button('Motion sample').click();await frame.getByRole('tab',{name:'Slide Show',exact:true}).click({timeout:120000});
    await button('Start from First Slide',frame).click();
    const stage=frame.frameLocator('#animated-view'),text=stage.getByText('Travel and turn',{exact:true}).first();
    await text.waitFor();const trigger=stage.getByText('Trigger',{exact:true}).first();let before=await text.boundingBox();
    for(const kind of ['motion','spin','scale']){
      await trigger.click();let after=before,changed=false;
      for(let i=0;i<30;i++){
        await page.waitForTimeout(75);after=await text.boundingBox();
        if(!after)continue;changed=kind==='motion'?Math.abs(after.x-before.x)>4:Math.abs(after.height-before.height)>2;
        if(changed)break;
      }
      assert.ok(changed,'Presenter did not play '+kind+' '+JSON.stringify({before,after}));
      await page.waitForTimeout(1100);before=await text.boundingBox();console.log('PASS visible native playback of '+kind);
    }
    await button('End show',frame).click();await frame.getByRole('tab',{name:'Insert',exact:true}).click();
    await button('Duplicate Slide',frame).click();await button('Save').click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved' && !document.querySelector('.native-file-actions [aria-label="Save"]').disabled);
    const saved=await inspect();console.log('Native save',saved);assert.deepEqual(saved.map(x=>x.effect),['motion','spin','scale']);
    assert.equal(saved[1].angle,40);assert.equal(saved[2].percent,150);
  }finally{await browser.close();server?.closeAllConnections();server?.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
