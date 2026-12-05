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
    await button(editor,'Workspace assistant').click();await button(editor,'Summarize file').click();
    await editor.locator('#assistant-thread').getByText(/Author collaboration marker/).last().waitFor();
    await button(editor,'Close assistant').click();
    console.log('Two named accounts edited one DOCX; both edits survived in the saved package and the assistant read their text.');
    assert.doesNotMatch(xml(bytes(doc()),'word/document.xml'),/<w:(?:background|pgBorders)\b/);
    await button(owner,'Manage document editors').click();
    await button(owner,'Remove reviewer@example.test').click();
    await owner.getByText('Access removed. Remaining editors will reconnect to the saved revision.').waitFor();
    await owner.locator('#file-action-dialog').getByRole('button',{name:'Close',exact:true}).click();
    await editor.getByText('Your access to this document has ended.',{exact:true}).waitFor();
    await ready(owner);
    console.log('Revoking a live collaborator closed their editor and reconnected the owner.');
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
    await button(owner,'Back to files').click();
    for(const [view,title] of [['Slides','Weekly review'],['Drawings','Workflow map']]){
      await nav(owner,view);await button(owner,title).click();const frame=await ready(owner);
      await dismissIntro(frame);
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
      await button(owner,'Save').click();
      await button(owner,'Back to files').click();
    }
    if(await stranger.evaluate(()=>betaAccount.writerPageTheme))await require('./hosted-insertion.cjs').verifyHostedInsertion(stranger);
    await owner.close();await editor.close();await stranger.close();
    const {verifyWorkspace}=require('./beta-smoke.cjs');
    for(const width of [1366,390])await verifyWorkspace(browser,origin,width,p=>sign('sidebar'+width+'@example.test',p));
  }finally{await browser?.close();server.closeAllConnections();await new Promise(resolve=>server.close(resolve));db.close();await rm(directory,{recursive:true,force:true});}
})().catch(e=>{console.error(e);process.exitCode=1;});
async function expectEventually(read,label,timeout=30000){const end=Date.now()+timeout;while(Date.now()<end){if(await read())return;await new Promise(r=>setTimeout(r,200));}throw Error(label);}
