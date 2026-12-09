const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));await new Promise(r=>server.listen(0,'127.0.0.1',r));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH,args:['--autoplay-policy=no-user-gesture-required']});
  const p=await browser.newPage();p.setDefaultTimeout(20000);p.on('pageerror',e=>console.error('Browser error',e.message));
  const base=process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
  const btn=(name,scope=p)=>scope.getByRole('button',{name,exact:true}),dialog=p.locator('#file-action-dialog');
  async function menu(name){await btn('More file actions').click();await btn(name).click();}
  async function pick(name,file){await menu(name);await btn(file,dialog).click();}
  try{
    await p.goto(base);
    const ordered=await p.evaluate(()=>queryRows([['n'],['-10'],['-2'],['0.8'],['0.15']],{columns:[],sort:'n',desc:false,filter:'n',op:'Greater than',value:'-11'}));
    assert.deepEqual(ordered,[['n'],[-10],[-2],[0.15],[0.8]]);
    await btn('Sheets',p.locator('#nav')).click();
    let data='Name,Region,Total\nA,North,10\nB,South,20\nC,North,30',requests=0;
    await p.route('https://fixture.invalid/sales.csv',route=>{requests++;assert.equal(route.request().headers().authorization,'Bearer test-only');
      return route.fulfill({contentType:'text/csv',headers:{'Access-Control-Allow-Origin':'*'},body:data});});
    await menu('Connect a data feed');const label=name=>dialog.getByLabel(name,{exact:true});
    await label('Workbook name').fill('Sales query');await label('Feed URL').fill('https://fixture.invalid/sales.csv');
    await label('Bearer token (optional, used once)').fill('test-only');await label('Columns in output order (one per line)').fill('Total\nName');
    await label('Filter column').fill('Region');await label('Filter value').fill('North');await label('Sort column').fill('Total');await label('Order').selectOption('Descending');
    await btn('Create connected workbook',dialog).click();await dialog.waitFor({state:'hidden'});
    const read=()=>p.evaluate(async()=>{const f=files.find(f=>f.name==='Sales query'),l=await chartLibrary('workbook');
      const book=l.read(await (await savedOfficeBlob(f)).arrayBuffer(),{type:'array'});return {rows:l.utils.sheet_to_json(book.Sheets.Data,{header:1}),manual:book.Sheets.Manual?.A1.v,secret:JSON.stringify(f).includes('test-only')};});
    assert.deepEqual((await read()).rows,[['Total','Name'],[30,'C'],[10,'A']]);
    await p.evaluate(async()=>{const f=files.find(f=>f.name==='Sales query'),l=await chartLibrary('workbook');
      const b=l.read(await(await savedOfficeBlob(f)).arrayBuffer(),{type:'array'});l.utils.book_append_sheet(b,l.utils.aoa_to_sheet([['Keep me']]),'Manual');
      await commitOfficeBlob(f,f,new Blob([l.write(b,{type:'array',bookType:'xlsx'})]));});
    await p.reload();await btn('Sheets',p.locator('#nav')).click();data+='\nD,North,42';
    await pick('Refresh data query','Sales query');assert.equal(await label('Bearer token (optional, used once)').inputValue(),'');
    await label('Bearer token (optional, used once)').fill('test-only');await btn('Refresh workbook',dialog).click();await dialog.waitFor({state:'hidden'});
    assert.deepEqual(await read(),{rows:[['Total','Name'],[42,'D'],[30,'C'],[10,'A']],manual:'Keep me',secret:false});assert.equal(requests,2);
    console.log('PASS connected XLSX transforms, refresh after reload, separate tab preserved, bearer token not saved');
    await p.evaluate(()=>{save([...files,create('Slide','Narration check',[['Click here','Reveal me','','',{}],['Second','Last','','',{}]])]);navigate('Slides');});
    const sound=Buffer.alloc(44+16000);sound.write('RIFF');sound.writeUInt32LE(sound.length-8,4);sound.write('WAVEfmt ',8);sound.writeUInt32LE(16,16);sound.writeUInt16LE(1,20);sound.writeUInt16LE(1,22);sound.writeUInt32LE(8000,24);sound.writeUInt32LE(16000,28);sound.writeUInt16LE(2,32);sound.writeUInt16LE(16,34);sound.write('data',36);sound.writeUInt32LE(16000,40);
    for(let i=0;i<8000;i++)sound.writeInt16LE(Math.round(2000*Math.sin(2*Math.PI*220*i/8000)),44+2*i);
    await pick('Slide narration','Narration check');await label('Audio file').setInputFiles({name:'tone.wav',mimeType:'audio/wav',buffer:sound});
    await btn('Save narration',dialog).click();await dialog.waitFor({state:'hidden'});
    await pick('Slide narration','Narration check');await p.waitForFunction(()=>document.querySelector('#file-action-body audio')?.duration>0.8);
    await dialog.locator('audio').evaluate(el=>el.play());assert.ok(await dialog.locator('audio').evaluate(el=>!el.paused));await p.keyboard.press('Escape');
    console.log('PASS uploaded WAV reopened and played from the saved PPTX');
    await pick('Object click animation','Narration check');await btn('Add animation',dialog).click();await dialog.waitFor({state:'hidden'});
    const detail=await p.evaluate(async()=>{const f=files.find(f=>f.name==='Narration check'),pkg=await editableOfficePackage(await savedOfficeBlob(f));
      const paths=presentationSlides(pkg),doc=pkg.doc(paths[0]);return {triggers:pkg.nodes(doc,'cTn').filter(n=>n.getAttribute('nodeType')==='interactiveSeq').length,targets:pkg.nodes(doc,'spTgt').map(s=>s.getAttribute('spid')),audio:(await presentationAudioTracks(await savedOfficeBlob(f))).map(x=>x?.size || 0)};});
    assert.equal(detail.triggers,1);assert.deepEqual(detail.targets,['2','3']);assert.ok(detail.audio[0]>1000);assert.equal(detail.audio[1],0);
    await btn('Narration check').click();const frame=p.frameLocator('.office-frame');await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:100000});
    await frame.getByRole('tab',{name:'Slide Show',exact:true}).click();await btn('Present with notes',frame).click();
    await frame.locator('#slide-narration').waitFor();await frame.locator('#slide-narration').evaluate(el=>el.play());assert.ok(await frame.locator('#slide-narration').evaluate(el=>el.duration>.8));
    await btn('Next slide',frame).click();await frame.getByText('2 / 2',{exact:true}).waitFor();assert.ok(await frame.locator('#slide-narration').isHidden());
    await btn('End show',frame).click();await btn('Start from First Slide',frame).click();
    const stage=frame.frameLocator('#animated-view');
    await stage.locator('svg').first().waitFor({state:'attached'});
    const target=stage.locator('#id5'),trigger=stage.locator('#id4');
    await stage.locator('#id5[visibility="hidden"]').waitFor({state:'attached'});
    await trigger.locator('tspan').getByText('Click here',{exact:true}).first().click({timeout:2500}).catch(()=>trigger.click());
    await target.waitFor({state:'visible'});assert.equal(await stage.locator('#id2').isVisible(),false);
    console.log('PASS native slideshow played the audio on slide one and stopped it on slide two; clicking the title revealed the hidden body and kept the same slide');
  }catch(e){console.error('Visible feedback:',await p.locator('#file-action-dialog[open]').allTextContents());throw e;}
  finally{await browser.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
