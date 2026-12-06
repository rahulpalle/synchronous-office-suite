// Exercise the ribbon against a real browser clipboard and inspect the resulting editable objects.
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

const inspectShapes = `
  if (data.kind === 'clipboard-test-shapes') {
    const controller = model.getCurrentController(), page = controller.getCurrentPage();
    const shapes = [];
    for (let i = 0; i < page.getCount(); i++) {
      const shape = page.getByIndex(i);
      shapes.push({type:shape.getShapeType(),text:shape.getString?.() || ''});
      if (data.select === i) controller.select(shape);
    }
    port.postMessage({kind:data.kind,shapes});
    return;
  }`;

async function check(browser, origin, section, filename) {
  const permissions=browser.browserType()===webkit ? ['clipboard-read'] : ['clipboard-read','clipboard-write'];
  const page = await browser.newPage({permissions,viewport:{width:1366,height:820}});
  try {
    page.on('console', msg => { if(msg.text().includes('Office paste')) console.log(section,msg.text()); });
    await page.goto(origin);
    if(section==='Slides')await page.evaluate(()=>{
      save(files.map(file=>file.type==='Slide' && file.name==='Weekly review'
        ? {...file,content:[...file.content,['Second slide','Destination'],['Third slide','Last']]}:file));
    });
    await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
    await page.getByRole('button',{name:filename,exact:true}).click();
    const frame = page.frameLocator('.office-frame');
    await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
    const currentEngine=()=>page.frames().find(frame => frame.url().includes('/office/frame.html'));
    let engine=currentEngine();
    const button = id => frame.locator('#commands [data-command=".uno:'+id+'"]');
    const buttonClick = id => button(id).click({timeout:10000});
    async function shapes(select) {
      return engine.evaluate(select => new Promise((resolve,reject) => {
        const timer = setTimeout(() => { officeThread.removeEventListener('message', receive); reject(Error('No object response')); },5000);
        function receive(event) {
          if(event.data.kind !== 'clipboard-test-shapes') return;
          clearTimeout(timer); officeThread.removeEventListener('message', receive); resolve(event.data.shapes);
        }
        officeThread.addEventListener('message',receive);
        officeThread.postMessage({kind:'clipboard-test-shapes',select});
      }),select);
    }
    async function verify(label,predicate) {
      let last;
      const deadline = Date.now() + 5000;
      do {
        last = await shapes();
        if(predicate(last)) return last;
        await new Promise(resolve => setTimeout(resolve,100));
      } while(Date.now() < deadline);
      assert.fail(section+' '+label+'; shapes '+JSON.stringify(last)+'; '+await frame.locator('#editor-feedback').textContent());
    }
    const initial = await shapes();
    if(section==='Slides'){
      const slides=frame.locator('#page-strip button');
      await slides.nth(1).waitFor();
      const count=await slides.count();
      for(const mod of ['Control','Meta']){
        const destination=mod==='Meta'?1:count-1;
        await slides.first().click();
        await page.keyboard.press(mod+'+c');
        await frame.getByText('Slide copied.',{exact:true}).waitFor();
        await slides.nth(destination).click();
        await page.keyboard.press(mod+'+v');
        await slides.nth(count).waitFor({timeout:5000}).catch(async error=>{
          throw Error((await frame.locator('#editor-feedback').textContent())+' '+error.message);
        });
        assert.equal(await slides.nth(destination+1).getAttribute('aria-current'),'page');
        assert.deepEqual(await shapes(),initial);
        await page.keyboard.press(mod+'+z');
        await slides.nth(count).waitFor({state:'detached',timeout:5000});
      }
      await slides.first().click();
    }
    async function readClipboard() {
      return page.evaluate(async () => {
        const [item]=await navigator.clipboard.read();
        if(!item)return {};
        return Object.fromEntries(await Promise.all(item.types.map(async type=>{
          const blob=await item.getType(type);
          const value=type.startsWith('text/') ? await blob.text() : Array.from(new Uint8Array(await blob.arrayBuffer()));
          return [type,value];
        })));
      });
    }
    async function waitForFormat(type) {
      const deadline=Date.now()+5000;
      let last;
      do {
        try{
          const content=await readClipboard();
          if(type in content)return content;
          last=Object.keys(content).join(', ');
        }catch(error){last=error.message;}
        await new Promise(resolve=>setTimeout(resolve,60));
      }while(Date.now()<deadline);
      assert.fail('Copy did not publish '+type+'; last clipboard read: '+last+'; '+await frame.locator('#editor-feedback').textContent());
    }
    await page.evaluate(() => navigator.clipboard.writeText('Imported text sample'));
    await buttonClick('Paste');
    await verify('paste editable text', items => items.some(item => item.text.includes('Imported text sample')));
    assert.deepEqual(await readClipboard(),{'text/plain':'Imported text sample'});
    await buttonClick('Undo');
    await verify('undo text paste',items => items.length === initial.length && !items.some(item => item.text.includes('Imported text sample')));
    await page.evaluate(async () => {
      const canvas = document.createElement('canvas');
      canvas.width=canvas.height=32;
      canvas.getContext('2d').fillRect(0,0,32,32);
      const image = await new Promise(resolve => canvas.toBlob(resolve,'image/png'));
      await navigator.clipboard.write([new ClipboardItem({'image/png':image})]);
    });
    const sourceImage=await readClipboard();
    await buttonClick('Paste');
    const pasted = await verify('paste an image',items => items.length === initial.length+1 && items.some(item => item.type.endsWith('GraphicObjectShape')));
    const graphic = pasted.findIndex(item => item.type.endsWith('GraphicObjectShape'));
    assert.deepEqual(await readClipboard(),sourceImage,'Paste must preserve the original image for other apps');
    await shapes(graphic);
    await buttonClick('Copy');
    const copied=await waitForFormat('text/html');
    assert.match(copied['text/html'],/data-synchronous-office-copy=/);
    assert.deepEqual(copied['image/png'].slice(0,8),[137,80,78,71,13,10,26,10],'Copied drawings need an interoperable PNG');
    await buttonClick('Paste');
    await verify('copy graphic',items => items.filter(item => item.type.endsWith('GraphicObjectShape')).length === 2);
    await shapes(graphic);
    await buttonClick('Cut');
    await verify('cut graphic',items => items.filter(item => item.type.endsWith('GraphicObjectShape')).length === 1);
    await buttonClick('Paste');
    await verify('paste cut graphic',items => items.filter(item => item.type.endsWith('GraphicObjectShape')).length === 2);
    for(const mod of ['Control','Meta']){
      const graphics=items=>items.filter(item=>item.type.endsWith('GraphicObjectShape')).length;
      const press=async key=>{await frame.locator('#qtcanvas').focus();await page.keyboard.press(mod+'+'+key);};
      const current=await shapes();
      await shapes(current.findIndex(item=>item.type.endsWith('GraphicObjectShape')));
      await page.evaluate(()=>navigator.clipboard.writeText('Before keyboard copy'));
      await press('c');await waitForFormat('image/png');
      await press('v');await verify(mod+' paste copied image',items=>graphics(items)===3);
      await press('z');await verify(mod+' undo',items=>graphics(items)===2);
      await press(mod==='Meta'?'Shift+z':'y');await verify(mod+' redo',items=>graphics(items)===3);
      await shapes((await shapes()).findIndex(item=>item.type.endsWith('GraphicObjectShape')));
      await press('x');await verify(mod+' cut',items=>graphics(items)===2);
      await press('v');await verify(mod+' paste cut image',items=>graphics(items)===3);
      await press('z');await verify(mod+' undo paste',items=>graphics(items)===2);
    }
    await page.evaluate(() => navigator.clipboard.writeText('Keyboard paste sample'));
    await frame.locator('#qtcanvas').focus();
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+v' : 'Control+v');
    await verify('paste once from the keyboard',items => items.filter(item => item.text.includes('Keyboard paste sample')).length === 1);
    const beforeDrawing=await shapes();
    await buttonClick('BasicShapes.rectangle');
    const canvas=frame.locator('#qtcanvas[aria-busy="false"]');
    await canvas.waitFor();
    const bounds=await canvas.boundingBox(),x=bounds.x+bounds.width*.45,y=bounds.y+bounds.height*.45;
    await page.mouse.move(x,y);await page.mouse.down();await page.mouse.move(x+70,y+48,{steps:8});await page.mouse.up();
    const withRectangle=await verify('draw a rectangle',items=>items.length===beforeDrawing.length+1);
    const shapeType=withRectangle.at(-1).type;
    assert.match(shapeType,/RectangleShape|CustomShape/);
    await page.evaluate(()=>navigator.clipboard.writeText('Before copying the rectangle'));
    await shapes(withRectangle.length-1);await buttonClick('Copy');
    await page.getByRole('button',{name:'Back to files',exact:true}).click();
    const customDrawing=browser.browserType()===chromium || await page.evaluate(()=>ClipboardItem.supports?.('web application/x-openoffice-drawing'));
    await waitForFormat(customDrawing?'web application/x-openoffice-drawing':'image/png');
    const destination=section==='Slides'?'Drawings':'Slides';
    await page.locator('#nav').getByRole('button',{name:destination,exact:true}).click();
    await page.getByRole('button',{name:destination==='Slides'?'Weekly review':'Workflow map',exact:true}).click();
    await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
    engine=currentEngine();
    const transferred=items=>items.filter(item=>item.type===shapeType).length;
    const count=transferred(await shapes());
    if(section==='Drawings'){
      await frame.locator('#qtcanvas').focus();
      await page.keyboard.press(process.platform==='darwin'?'Meta+v':'Control+v');
    }else await buttonClick('Paste');
    await verify('paste the rectangle into '+destination,items=>transferred(items)===count+1);
    console.log(section+' verified clipboard shortcuts, undo and redo, and transferred an editable rectangle into '+destination+'.');
  } finally { await page.close(); }
}
(async () => {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const handler = createWorkspaceHandler({models:[],apiKey:''});
  const hook = "if (data.kind === 'open') {";
  const thread = readFileSync('office/thread.js','utf8');
  assert.ok(thread.includes(hook));
  const instrumented = thread.replace(hook,() => inspectShapes+'\n'+hook);
  const server = createServer((req,res) => {
    if(req.url !== '/office/thread.js') return handler(req,res);
    res.setHeader('Content-Type','text/javascript'); res.end(instrumented);
  });
  await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=process.argv.includes('--webkit') ? await webkit.launch() :
      await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    for(const [section,file] of Object.entries({Slides:'Weekly review',Drawings:'Workflow map'})) {
      await check(browser,'http://127.0.0.1:'+server.address().port,section,file);
    }
  } finally { await browser?.close();server.closeAllConnections();server.close(); }
})().catch(error => {console.error(error);process.exitCode=1;});
