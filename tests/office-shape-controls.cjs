// Verify shape settings against the graphics saved in an OpenDocument file.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {readFileSync} = require('node:fs');
const {chromium} = require('playwright');

async function drawingFixture(page,geometry=false,section='Drawings'){
  const bytes=await page.evaluate(async ({geometry,section})=>{
    const zip=await readOfficeArchive(drawingPackage({content:[]}));
    const parts={};
    const shape=geometry ? [[1,2,1],[4,4,2],[12,12,3]].map(([x,y,size],index)=>
      '<draw:rect draw:name="Box '+index+'" svg:x="'+x+'cm" svg:y="'+y+'cm" svg:width="'+size+'cm" svg:height="'+size+'cm"/>'
    ).join('') : '<draw:custom-shape draw:name="Word art" svg:x="5cm" svg:y="4cm" svg:width="8cm" svg:height="3cm">'+
      '<text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">Office text</text:p>'+
      '<draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="fontwork-plain-text" draw:text-path="true" '+
      'draw:enhanced-path="M 0 0 L 21600 0 N M 0 21600 L 21600 21600 N"/></draw:custom-shape>';
    if(section!=='Drawings'){
      const writer=section==='Docs',type=writer?'text':'spreadsheet';
      const ns='urn:oasis:names:tc:opendocument:xmlns:';
      const mime='application/vnd.oasis.opendocument.'+type;
      const namespaces=Object.entries({office:'office',draw:'drawing',svg:'svg-compatible',text:'text',table:'table'})
        .map(([alias,name])=>'xmlns:'+alias+'="'+ns+name+':1.0"').join(' ');
      const body=writer?'<text:p>'+shape.replace('<draw:custom-shape ','<draw:custom-shape text:anchor-type="paragraph" ')+'</text:p>':
        '<table:table table:name="Sheet 1"><table:shapes>'+shape+'</table:shapes><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>';
      return Array.from(new Uint8Array(await zipOffice({
        mimetype:new TextEncoder().encode(mime),
        'META-INF/manifest.xml':'<manifest:manifest xmlns:manifest="'+ns+'manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="'+mime+'"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        'content.xml':'<office:document-content '+namespaces+' office:version="1.3"><office:body><office:'+type+'>'+body+'</office:'+type+'></office:body></office:document-content>'
      }).arrayBuffer()));
    }
    for(const name of zip.names){
      const member=await zip.read(name,1000000);
      if(name==='content.xml'){
        const secondPage=geometry?'<draw:page draw:name="Blank" draw:master-page-name="Default"/>':'';
        parts[name]=new TextEncoder().encode((await member.text()).replace('</draw:page>',shape+'</draw:page>'+secondPage));
      }else parts[name]=new Uint8Array(await member.arrayBuffer());
    }
    return Array.from(new Uint8Array(await zipOffice(parts).arrayBuffer()));
  },{geometry,section});
  return Buffer.from(bytes);
}
async function check(page,section){
  const drawing=section==='Drawings',writer=section==='Docs';
  const ext=drawing?'odg':writer?'odt':'ods';
  await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
  const file=await drawingFixture(page,false,section);
  const chooser=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Import '+(drawing?'ODG':writer?'DOCX':'XLSX')}).click();
  await (await chooser).setFiles({name:'Word art.'+ext,mimeType:'application/octet-stream',buffer:file});
  const frame=page.frameLocator('.office-frame');
  const canvas=frame.locator('#qtcanvas');
  const ready=()=>frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
  const tool=id=>frame.locator('#commands [data-command=".uno:'+id+'"]');
  await ready();
  page.setDefaultTimeout(10000);
  if(drawing){await canvas.focus();await page.keyboard.press('Tab');}
  else{
    // Create the selection as fixture setup. Every subsequent command uses its actual ribbon control.
    const engine=page.frames().find(f=>f.url().includes('/office/frame.html'));
    await engine.evaluate(()=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>reject(Error('Could not select the imported Word Art object')),7000);
      function selected(e){
        if(e.data.kind!=='shape-fixture-selected')return;
        clearTimeout(timer);officeThread.removeEventListener('message',selected);
        if(e.data.ok)resolve();else reject(Error('No editable shape in the imported fixture'));
      }
      officeThread.addEventListener('message',selected);officeThread.postMessage({kind:'select-shape-fixture'});
    }));
    await page.getByLabel('Export format',{exact:true}).selectOption(ext);
  }
  const tab=frame.getByRole('tab',{name:'Draw',exact:true});
  if(await tab.count())await tab.click();else await frame.getByLabel('More tool groups').selectOption('Draw');
  await ready();
  console.log(section+' opened the Draw controls for the Word Art selection.');
  await tool('FontworkAlignment').selectOption('2');
  await tool('FontworkCharacterSpacing').selectOption('120');
  await tool('ExtrusionToggle').click();
  await tool('ExtrusionDepth').selectOption('5000');
  await tool('ExtrusionDirection').selectOption('180');
  async function saveDrawing(){
    if(!drawing){
      const download=page.waitForEvent('download');
      await page.getByRole('button',{name:'Export',exact:true}).click();
      const stream=await(await download).createReadStream(),parts=[];
      for await(const part of stream)parts.push(part);
      return page.evaluate(async bytes=>{
        const pkg=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
        return (await pkg.read('content.xml',4000000)).text();
      },Array.from(Buffer.concat(parts)));
    }
    await page.getByRole('button',{name:'Save',exact:true}).click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
    return page.evaluate(async()=>{
      const f=files.find(row=>row.name==='Word art'),zip=await readOfficeArchive(await savedOfficeBlob(f));
      return (await zip.read('content.xml',4000000)).text();
    });
  }
  await tool('FontworkShapeType').click();
  const options=frame.locator('dialog[open] [data-command^=".uno:FontworkShapeType."]');
  const commands=await options.evaluateAll(buttons=>buttons.map(b=>b.dataset.command));
  assert.ok(commands.length>20);
  let xml;
  for(const [i,command] of commands.entries()){
    if(i) await tool('FontworkShapeType').click();
    await frame.locator('dialog[open] [data-command="'+command+'"]').click();
    await frame.locator('dialog[open]').waitFor({state:'hidden'});
    xml=await saveDrawing();
    assert.ok(xml.includes('draw:type="'+command.split('.').at(-1)+'"'),command+' did not persist.');
  }
  assert.match(xml,/draw:extrusion="true"/);
  const depth=xml.match(/draw:extrusion-depth="([\d.]+)(cm|mm|in)/);
  assert.ok(depth && Math.abs(Number(depth[1])*({cm:10,mm:1,in:25.4}[depth[2]])-50)<.02,'Expected 50 mm extrusion depth');
  assert.match(xml,/draw:extrusion-skew="50 180"/);
  assert.match(xml,/draw:textarea-horizontal-align="right"/);
  assert.match(xml,/style:text-scale="120%"/);
  console.log(section+' verified '+commands.length+' Fontwork shapes, text alignment, spacing, extrusion angle and depth in the saved '+ext.toUpperCase()+'.');
  if(!drawing)return;
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
  const boxes=await drawingFixture(page,true),upload=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Import ODG'}).click();
  await (await upload).setFiles({name:'Three boxes.odg',mimeType:'application/vnd.oasis.opendocument.graphics',buffer:boxes});
  await ready();
  await page.getByLabel('Export format',{exact:true}).selectOption('png-zip');
  const [archive]=await Promise.all([page.waitForEvent('download'),page.getByRole('button',{name:'Export',exact:true}).click()]);
  const chunks=[];
  for await(const chunk of await archive.createReadStream())chunks.push(chunk);
  const images=await page.evaluate(async bytes=>{
    const zip=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
    return Promise.all(zip.names.map(async name=>{
      const png=await zip.read(name,16*1024*1024),image=await createImageBitmap(png);
      const info={name,width:image.width,height:image.height,hash:[...new Uint8Array(await crypto.subtle.digest('SHA-256',await png.arrayBuffer()))]};
      image.close();return info;
    }));
  },Array.from(Buffer.concat(chunks)));
  assert.deepEqual(images.map(image=>image.name),['Page 1.png','Page 2.png']);
  assert.ok(images.every(image=>image.width===1920 && image.height>0));
  assert.notDeepEqual(images[0].hash,images[1].hash);
  console.log('Decoded two distinct drawing pages from the PNG archive.');
  await canvas.focus();await page.keyboard.press('Tab');await page.keyboard.press('Control+a');
  await frame.getByRole('tab',{name:'Arrange',exact:true}).click();
  for(const command of ['DistributeHorzLeft','DistributeVertCenter']){
    await tool('DistributeSelection').click();
    await frame.locator('dialog[open] [data-command=".uno:'+command+'"]').click();
  }
  await page.getByRole('button',{name:'Save',exact:true}).click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  const coords=await page.evaluate(async()=>{
    const file=files.find(f=>f.name==='Three boxes'),zip=await readOfficeArchive(await savedOfficeBlob(file));
    const text=await (await zip.read('content.xml',4000000)).text();
    const xml=new DOMParser().parseFromString(text,'application/xml');
    const middle=[...xml.getElementsByTagName('draw:rect')].find(el=>el.getAttribute('draw:name')==='Box 1');
    return ['svg:x','svg:y'].map(attr=>{
      const [,n,unit]=middle.getAttribute(attr).match(/^([\d.]+)(cm|mm|in|pt)$/);
      return Number(n)*({cm:1,mm:.1,in:2.54,pt:2.54/72}[unit]);
    });
  });
  assert.ok(Math.abs(coords[0]-6.5)<.01 && Math.abs(coords[1]-7)<.01,'Unexpected middle shape position: '+coords);
  console.log('Verified horizontal left-edge and vertical center distribution by measuring three shapes in the saved ODG.');
}
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const handler=createWorkspaceHandler({apiKey:'',models:[]});
  const hook="if (data.kind === 'open') {";
  const source=readFileSync('office/thread.js','utf8');assert.ok(source.includes(hook));
  const server=createServer((req,res)=>{
    if(req.url!=='/office/thread.js')return handler(req,res);
    res.setHeader('Content-Type','text/javascript');
    res.end(source.replace(hook,`if(data.kind==='select-shape-fixture'){
      const controller=model.getCurrentController();
      const sheet=controller.getActiveSheet?.(),draw=sheet?sheet.getDrawPage():model.getDrawPage();
      const ok=draw.getCount()>0 && controller.select(draw.getByIndex(0));
      port.postMessage({kind:'shape-fixture-selected',ok});return;
    }`+hook));
  });
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    for(const section of process.argv[2]?[process.argv[2]]:['Drawings','Docs','Sheets']){
      const page=await browser.newPage({viewport:{width:1440,height:900}});
      try{
        const url=section==='Drawings' && process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
        await page.goto(url);await check(page,section);
      }
      finally{await page.close();}
    }
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
