// Live integration. Run against a Collabora instance allowed to reach BETA_TEST_WOPI_ORIGIN.
const assert=require('node:assert/strict');
const {mkdtemp,rm}=require('node:fs/promises');
const {tmpdir}=require('node:os');
const {join}=require('node:path');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');
const {spawnSync}=require('node:child_process');
const {ready,dismissIntro,insert}=require('./office-session.cjs');
(async()=>{
  const {createBetaHandler}=await import('../beta/server.mjs');
  const {issueInvite,filesOf}=await import('../beta/database.mjs');
  const directory=await mkdtemp(join(tmpdir(),'synchronous-hosted-'));
  const port=Number(process.env.BETA_TEST_PORT || 19285),origin='http://127.0.0.1:'+port;
  const editorOrigin=process.env.BETA_TEST_EDITOR_ORIGIN || 'http://127.0.0.1:19980';
  const {db,handler}=createBetaHandler({directory,origin,editorOrigin,wopiOrigin:process.env.BETA_TEST_WOPI_ORIGIN || origin});
  const server=createServer((req,res)=>{
    if(req.url.startsWith('/wopi/'))res.on('finish',()=>console.log('Office storage',req.method,req.url.split('?')[0],res.statusCode));
    handler(req,res);
  });
  await new Promise((resolve,reject)=>server.once('error',reject).listen(port,'127.0.0.1',resolve));
  let browser;
  try {
    browser=process.env.BETA_TEST_BROWSER==='webkit'?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const sign=async (email,page)=>{
      page ||= await browser.newPage({viewport:{width:1440,height:960}});
      page.setDefaultTimeout(15000);
      await page.goto(origin+'/beta/login#invite='+issueInvite(db,email));
      await page.getByLabel('Email',{exact:true}).fill(email);await page.getByLabel('Password',{exact:true}).fill('beta-fixture-password-012');
      await page.getByRole('button',{name:'Create beta account'}).click();await page.locator('#nav button[data-view]').first().waitFor();
      return page;
    };
    const owner=await sign('author@example.test'),editor=await sign('reviewer@example.test'),stranger=await sign('third@example.test');
    const nav=(p,name)=>p.locator('#nav').getByRole('button',{name,exact:true}).click();
    const button=(p,name)=>p.getByRole('button',{name,exact:true});
    async function scoutEdit(page,prompt){
      await button(page,'Scout').click();
      await page.locator('#assistant-document-context').click();
      await page.getByRole('radio',{name:'Use current Office selection'}).check();
      const input=page.locator('#assistant-prompt');
      await input.fill(prompt);await input.press('Enter');
      const reply=page.locator('#assistant-thread .assistant-assistant').filter({hasText:'Updated and saved the selection'}).last();
      try{await reply.waitFor({timeout:90000});}
      catch(error){throw Error(await page.locator('#assistant-status').textContent(),{cause:error});}
      await button(page,'Close Scout').click();
    }
    for(const name of await owner.locator('#nav button[data-view]').evaluateAll(bs=>bs.map(b=>b.title))){await nav(owner,name);assert.equal(await owner.locator('#crumb').textContent(),name);}
    await nav(owner,'Docs');await button(owner,'Operating plan').click();const writer=await ready(owner);console.log('Writer loaded');
    if(await owner.evaluate(()=>betaAccount.writerPageTheme)){
      await dismissIntro(writer);
      await require('./writer-appearance.cjs').checkWriterPage(writer.locator('#document-container'));
    }
    await button(owner,'Manage document editors').click();
    await owner.getByLabel('Beta account email').fill('reviewer@example.test');await button(owner,'Grant edit access').click();
    await owner.getByText('Edit access granted.',{exact:false}).waitFor();
    const shared=await owner.getByLabel('Document link').inputValue();await owner.locator('#file-action-dialog').getByRole('button',{name:'Close',exact:true}).click();
    const id=new URL(shared).searchParams.get('edit');
    assert.equal(await stranger.evaluate(async id=>(await fetch('/beta/office/'+id+'/info')).status,id),404);
    await editor.goto(shared);const peer=await ready(editor);console.log('Second Writer loaded');
    const user=db.prepare('SELECT id FROM accounts WHERE email=?').get('author@example.test').id;
    const doc=()=>filesOf(db,user).find(f=>f.name==='Operating plan');
    const bytes=f=>Buffer.from(db.prepare('SELECT data FROM blobs WHERE account=? AND key=?').get(user,f.officeBlob).data);
    const xml=(b,path)=>spawnSync('python3',['-c','import sys,io,zipfile; sys.stdout.buffer.write(zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())).read(sys.argv[1]))',path],{input:b,encoding:'utf8'}).stdout;
    const documentText=()=>xml(bytes(doc()),'word/document.xml').replace(/<[^>]+>/g,'');
    assert.match(documentText(),/List objectives, owners, and milestones/);
    await owner.bringToFront();await insert(owner,writer,'Author collaboration marker');
    await button(owner,'Save').click();
    try{await expectEventually(()=>documentText().includes('Author collaboration marker'),'Author edit committed',10000);}
    catch(error){console.log('Author read-back',JSON.stringify(documentText()),await writer.locator('body').innerText().then(s=>s.slice(-850)));throw error;}
    await editor.bringToFront();await insert(editor,peer,'Reviewer collaboration marker');
    await button(editor,'Save').click();
    try{await expectEventually(()=>['Author collaboration marker','Reviewer collaboration marker'].every(x=>documentText().includes(x)),'Saved DOCX includes both editors’ changes');}
    catch(error){console.log('Read-back document',documentText().slice(-800));throw error;}
    if(await owner.evaluate(()=>betaAccount.writerPageTheme)){
      const before=doc().id;
      await owner.bringToFront();await insert(owner,writer,'Hosted Scout Writer old');
      await owner.keyboard.press('Shift+Home');
      await scoutEdit(owner,'Replace selection with Hosted Scout Writer updated');
      assert.equal(doc().id,before);
      assert.match(documentText(),/Hosted Scout Writer updated/);
      assert.doesNotMatch(documentText(),/Hosted Scout Writer old/);
    }
    await button(editor,'Scout').click();
    await editor.locator('#assistant-prompt').fill('Summarize this file');
    await editor.locator('#assistant-prompt').press('Enter');
    await editor.locator('#assistant-thread').getByText(/Author collaboration marker/).last().waitFor();
    await button(editor,'Close Scout').click();
    console.log('Two named accounts edited one DOCX; both edits survived in the saved package and the assistant read their text.');
    assert.doesNotMatch(xml(bytes(doc()),'word/document.xml'),/<w:(?:background|pgBorders)\b/);
    await button(owner,'Manage document editors').click();
    await button(owner,'Remove reviewer@example.test').click();
    await owner.getByText('Access removed. Remaining editors will reconnect to the saved revision.').waitFor();
    await owner.locator('#file-action-dialog').getByRole('button',{name:'Close',exact:true}).click();
    await editor.getByText('Your access to this document has ended.',{exact:true}).waitFor();
    await ready(owner);
    console.log('Revoking a live collaborator closed their editor and reconnected the owner.');
    await owner.evaluate(async()=>{
      const report=Object.assign(newChartReport(),chartDataset([['Team','Sales'],['East','15'],['West','25']]));
      report.pages[0].visuals.push(newReportVisual(report));
      save([...files,create('Chart','Sales by team',report)]);await betaFlush();
    });
    await button(owner,'Insert workspace chart').click();
    const chartPicker=owner.locator('#file-action-dialog');
    await chartPicker.getByLabel('Report',{exact:true}).selectOption({label:'Sales by team'});
    await button(chartPicker,'Insert into a copy').click();
    await chartPicker.waitFor({state:'hidden',timeout:60000});
    await expectEventually(()=>Boolean(filesOf(db,user).find(f=>f.name==='Operating plan with chart')?.officeBlob),'Inserted chart copy saved to account');
    const copy=filesOf(db,user).find(f=>f.name==='Operating plan with chart');
    assert.match(xml(bytes(copy),'word/document.xml'),/<c:chart\b/);
    assert.match(xml(bytes(copy),'word/document.xml'),/Reviewer collaboration marker/);
    assert.doesNotMatch(xml(bytes(doc()),'word/document.xml'),/<c:chart\b/);
    await button(editor,'Back to files').click();await button(owner,'Back to files').click();
    await nav(owner,'Sheets');await button(owner,'Weekly metrics').click();const calc=await ready(owner);
    await dismissIntro(calc);
    if (await owner.evaluate(()=>betaAccount.writerPageTheme)) {
      assert.equal(await calc.evaluate(()=>getComputedStyle(document.documentElement).getPropertyValue('--color-background-document').trim()),'#000');
      await calc.evaluate(()=>app.map.sendUnoCommand('.uno:InsertCell'));
      const cellDialog=calc.locator('.jsdialog-container').filter({hasText:'Insert Cells'});
      await cellDialog.waitFor();
      assert.deepEqual(await cellDialog.evaluate(async el=>{
        const faces=await document.fonts.load('14px "Instrument Sans"');
        const style=getComputedStyle(el);
        return [faces.length>0,style.backgroundColor,style.borderTopWidth,style.fontFamily.includes('Instrument Sans')];
      }),[true,'rgb(21, 21, 21)','1px',true]);
      await cellDialog.getByRole('button',{name:'Cancel',exact:true}).click();
      await cellDialog.waitFor({state:'hidden'});
    }
    const address=calc.locator('#pos_window-input-address');
    async function setCell(cell,value){
      await address.fill(cell);await address.press('Enter');
      await owner.keyboard.type(value,{delay:18});await owner.keyboard.press('Enter');
    }
    const sheet=()=>filesOf(db,user).find(f=>f.name==='Weekly metrics');
    const sheetXml=()=>xml(bytes(sheet()),'xl/worksheets/sheet1.xml');
    async function verifyCalc(expected){
      await button(owner,'Save').click();
      await expectEventually(()=>{
        const cell=sheetXml().match(/<c\b[^>]*\br="D2"[^>]*>([\s\S]*?)<\/c>/)?.[1] || '';
        return /XLOOKUP/i.test(cell) && cell.includes('<v>'+expected+'</v>');
      },'D2 in saved XLSX should contain the XLOOKUP formula and value '+expected);
    }
    await setCell('D2','=XLOOKUP("Revenue",A2:A4,C2:C4)');
    try{await verifyCalc(45100);await setCell('C2','55555');await verifyCalc(55555);}
    catch(error){console.log('Saved worksheet',sheetXml().slice(-4500));throw error;}
    const download=owner.waitForEvent('download');await button(owner,'Export').click();
    const saved=await download;assert.match(saved.suggestedFilename(),/\.xlsx$/);
    const exported=await require('node:fs/promises').readFile(await saved.path());
    assert.match(xml(exported,'xl/worksheets/sheet1.xml'),/XLOOKUP/);
    await owner.evaluate(()=>activeEditor.requestContext());assert.equal(await owner.evaluate(()=>activeEditor.readFile().officeSheetPreview[1][3]),'55555');
    console.log('XLOOKUP returned 45100 and recalculated to 55555 after editing its source cell. Both saved XLSX versions retained the formula and result.');
    if(await owner.evaluate(()=>betaAccount.writerPageTheme)){
      const before=sheet().id;
      await address.fill('C2');await address.press('Enter');
      await scoutEdit(owner,'Set selected cells to 55666');
      assert.equal(sheet().id,before);
      await verifyCalc(55666);
    }
    await button(owner,'Back to files').click();
    for(const [view,title] of [['Slides','Weekly review'],['Drawings','Workflow map']]){
      await nav(owner,view);await button(owner,title).click();const frame=await ready(owner);
      await dismissIntro(frame);
      if(await owner.evaluate(()=>betaAccount.writerPageTheme)){
        const record=()=>filesOf(db,user).find(file=>file.name===title);
        const before=record().id;
        const label=view==='Slides'?'Impress':'Draw';
        await frame.evaluate(()=>app.map.sendUnoCommand('.uno:Text'));
        await frame.locator('#document-container').click({position:{x:320,y:200}});
        await owner.keyboard.type('Hosted Scout '+label+' old',{delay:25});
        await owner.keyboard.press('Shift+Home');
        await scoutEdit(owner,'Replace selection with Hosted Scout '+label+' updated');
        assert.equal(record().id,before);
        const contents=xml(bytes(record()),view==='Slides'?'ppt/slides/slide1.xml':'content.xml');
        assert.ok(contents.includes('Hosted Scout '+label+' updated'));
        assert.ok(!contents.includes('Hosted Scout '+label+' old'));
      }
      if(view==='Slides' && await owner.evaluate(()=>betaAccount.writerPageTheme)){
        const rail=frame.locator('#slide-sorter');
        await frame.waitForFunction(()=>{
          const img=document.querySelector('#slide-sorter .preview-img-currentpart');
          return img?.fetched && !img.placeholderName && img.complete && img.naturalWidth>0;
        });
        assert.equal(await rail.evaluate(el=>getComputedStyle(el).backgroundColor),'rgb(0, 0, 0)');
        const preview=rail.locator('.preview-img-currentpart');
        await preview.hover();
        const colors=await preview.evaluate(img=>{
          const canvas=document.createElement('canvas'),ctx=canvas.getContext('2d');
          ctx.drawImage(img,0,0);
          return [getComputedStyle(img).outlineColor,...ctx.getImageData(1,1,1,1).data];
        });
        assert.deepEqual(colors,['rgb(238, 238, 238)',0,0,0,255]);
      }
      if(view==='Drawings' && await owner.evaluate(()=>betaAccount.writerPageTheme)){
        const drawing=()=>xml(bytes(filesOf(db,user).find(f=>f.name===title)),'content.xml');
        const strokes=()=>[...drawing().matchAll(/<draw:(?:polyline|path)\b[^>]*>/g)].map(m=>m[0]);
        const before=strokes(),pencil=button(owner,'Pencil');
        const clipMarker='Keep this copied text';
        await frame.evaluate(async text=>{
          const data=new Blob([text]);
          await app.map._clip._sendToInternalClipboard(new Blob(['text/plain\n'+data.size.toString(16)+'\n',data,'\n']));
        },clipMarker);
        await pencil.click();
        await frame.locator('.workspace-pencil-layer').waitFor();
        await button(owner,'Save').click();
        await owner.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved to workspace');
        assert.deepEqual(strokes(),before,'Choosing Pencil must not insert a preset shape');
        const layer=frame.locator('.workspace-pencil-layer');
        const box=await layer.boundingBox(),x=box.width*.36,y=box.height*.48;
        await owner.mouse.move(box.x+x,box.y+y);await owner.mouse.down();
        await owner.mouse.move(box.x+x+24,box.y+y-10,{steps:3});
        const previewPoint=await layer.locator('polyline').evaluate(line=>{
          const p=line.points.getItem(line.points.numberOfItems-1);return [p.x,p.y];
        });
        assert.ok(Math.abs(previewPoint[0]-(x+24))<2 && Math.abs(previewPoint[1]-(y-10))<2,'The live preview follows the pointer');
        await owner.keyboard.press('Escape');await owner.mouse.up();await layer.waitFor({state:'detached'});
        await pencil.click();await layer.waitFor();
        const gestures=[[[0,0],[20,-14],[45,-28],[60,5],[77,14],[92,-4]],
          [[0,0],[12,12],[30,22],[51,-15],[65,-19],[85,7]]];
        const expected=[];
        for(const [index,points] of gestures.entries()){
          const offset=index*52;
          expected.push(await layer.evaluate((node,{x,y,offset,points})=>{
            const view=app.activeDocument.activeLayout.viewedRectangle,anchor=app.sectionContainer.getDocumentAnchor();
            const unit=app.pixelsToTwips,scale=app.dpiScale;
            const xs=points.map(([dx])=>view.x1+((x+dx)*scale-anchor[0])*unit);
            const ys=points.map(([,dy])=>view.y1+((y+offset+dy)*scale-anchor[1])*unit);
            return [Math.min(...xs),Math.min(...ys),Math.max(...xs)-Math.min(...xs),Math.max(...ys)-Math.min(...ys)].map(v=>v*2.54/1440);
          },{x,y,offset,points}));
          await owner.mouse.move(box.x+x,box.y+y+offset);await owner.mouse.down();
          for(const [dx,dy] of points.slice(1))await owner.mouse.move(box.x+x+dx,box.y+y+offset+dy,{steps:4});
          await owner.mouse.up();
        }
        // Save immediately after pointerup, while inserts may still be in flight.
        await button(owner,'Save').click();
        await expectEventually(()=>strokes().length===before.length+2,'Two collaborative pencil strokes must reach workspace storage');
        const saved=strokes().slice(before.length);
        const geometry=saved.map(tag=>tag.match(/draw:points="([^"]+)"/)?.[1]);
        assert.ok(geometry.every(points=>points?.trim().split(/\s+/).length>=6),'Saved vectors retain the bends in the pointer gesture');
        assert.notEqual(geometry[0],geometry[1],'Distinct gestures retain distinct geometry');
        saved.forEach((tag,i)=>['x','y','width','height'].forEach((key,j)=>{
          const value=Number(tag.match(new RegExp('svg:'+key+'="([.\\d-]+)cm"'))?.[1]);
          assert.ok(Math.abs(value-expected[i][j])<0.10,'Stroke '+(i+1)+' '+key+' matches the gesture on the page');
        }));
        await pencil.click();await layer.waitFor({state:'detached'});
        await frame.evaluate(()=>app.map.sendUnoCommand('.uno:Undo'));await button(owner,'Save').click();
        await expectEventually(()=>strokes().length===before.length+1,'One Undo removes one stroke');
        await frame.evaluate(()=>app.map.sendUnoCommand('.uno:Redo'));await button(owner,'Save').click();
        await expectEventually(()=>strokes().length===before.length+2,'One Redo restores the stroke');
        assert.ok(await frame.evaluate(async text=>(await(await fetch(app.map._clip.getMetaURL())).text()).includes(text),clipMarker),'Pencil preserves copied content');
        const originalSize=owner.viewportSize();
        await owner.setViewportSize({width:430,height:850});
        await frame.waitForFunction(()=>innerWidth<700 && app.sectionContainer.getCanvasBoundingClientRect().width>=innerWidth*.8);
        await owner.setViewportSize(originalSize);
        console.log('Shared Drawings persisted two independent editable Pencil gestures at their original page coordinates, including immediate save, undo and redo.');
      }else await button(owner,'Save').click();
      await button(owner,'Back to files').click();
    }
    if(await stranger.evaluate(()=>betaAccount.writerPageTheme))await require('./hosted-insertion.cjs').verifyHostedInsertion(stranger);
    await owner.close();await editor.close();await stranger.close();
    const {verifyWorkspace}=require('./beta-smoke.cjs');
    for(const width of [1366,390])await verifyWorkspace(browser,origin,width,p=>sign('sidebar'+width+'@example.test',p));
  }finally{await browser?.close();server.closeAllConnections();await new Promise(resolve=>server.close(resolve));db.close();await rm(directory,{recursive:true,force:true});}
})().catch(e=>{console.error(e);process.exitCode=1;});
async function expectEventually(read,label,timeout=30000){const end=Date.now()+timeout;while(Date.now()<end){if(await read())return;await new Promise(r=>setTimeout(r,200));}throw Error(label);}
