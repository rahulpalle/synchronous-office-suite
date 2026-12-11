const assert=require('node:assert/strict');
const {randomBytes}=require('node:crypto');
const {chromium}=require('playwright');

(async()=>{
  let base=process.env.WORKSPACE_TEST_URL,server,db,invite;
  if(!base){
    const {createBetaHandler}=await import('../beta/server.mjs');
    const {issueInvite}=await import('../beta/database.mjs');
    const directory=await require('node:fs/promises').mkdtemp(require('node:path').join(require('node:os').tmpdir(),'role-sessions-'));
    let handler;
    server=require('node:http').createServer((req,res)=>handler(req,res));
    await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));base='http://127.0.0.1:'+server.address().port;
    ({handler,db}=createBetaHandler({directory,origin:base,editorOrigin:'http://localhost:9980',env:{}}));
    invite=email=>issueInvite(db,email);
  }
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
  const suffix=randomBytes(5).toString('hex'),password=randomBytes(24).toString('hex');
  const users=['owner','writer','reader','other'].map(n=>n+suffix+(server?'@example.test':'')),pages=[];
  const btn=(p,name)=>p.getByRole('button',{name,exact:true});
  try{
    for(const user of users){
      const context=await browser.newContext(),page=await context.newPage();page.setDefaultTimeout(60000);
      pages.push(page);
      if(server){
        const response=await page.request.post(base+'/beta/login',{headers:{origin:base},form:{email:user,password,invite:invite(user)}});
        assert.equal(response.status(),200);await page.goto(base);continue;
      }
      await page.goto(base);
      await page.evaluate(()=>showFileAccess(files.find(file=>file.type==='Note' && !file.trash)));
      await btn(page,'Sign in with a username').click();
      await page.getByLabel('Username',{exact:true}).fill(user);
      await page.getByLabel('Password',{exact:true}).fill(password);await btn(page,'Create account').click();
      await btn(page,'Create restricted link').waitFor();
      await btn(page.locator('dialog.access-dialog'),'Close').click();
    }
    console.log('PASS four independent signed-in sessions');
    const [owner,editor,viewer,other]=pages,name='Finance review '+suffix;
    await owner.evaluate(name=>{
      const note={...create('Note',name,'Ready for review'),parent:null};
      save([...files,note]);navigate('Notes');
    },name);
    await btn(owner,'Actions for '+name).click();await btn(owner.locator('#file-menu'),'Share').click();
    const dialog=owner.locator('dialog.access-dialog');
    await btn(dialog,'Create restricted link').click();
    const link=await dialog.getByLabel('Restricted link').inputValue();
    const id=new URL(link).searchParams.get('sharedFile');assert.ok(id);
    for(const [i,r] of [[1,'editor'],[2,'viewer']]){
      await dialog.getByLabel(server?'Member email':'Username or guest ID').fill(users[i]);await dialog.getByLabel('Access',{exact:true}).selectOption(r);
      await btn(dialog,'Grant access').click();await dialog.getByLabel('Role for '+users[i]).waitFor();
    }
    const api=async(p,action,data)=>{
      const path=base+(server?'/beta/shared-files?':'/api/collab?')+new URLSearchParams({action,id,...(!server?{space:'files'}:{})});
      const result=await p.evaluate(async({path,data})=>{
        const headers=window.betaAccount?{'x-workspace-account':betaAccount.id}:{};
        if(data)headers['Content-Type']='application/json';
        const response=await fetch(path,{method:data?'POST':'GET',headers,body:data?JSON.stringify(data):undefined});
        return {code:response.status,body:await response.json()};
      },{path,data});
      return {status:()=>result.code,json:()=>result.body};
    };
    if(!server){
      for(const [i,page] of pages.entries()){
        const matches=await page.evaluate(async id=>
          (await fileAccountRequest(null,'file-list')).items.filter(item=>item.id===id),id);
        if(i===3) assert.deepEqual(matches,[]);
        else assert.deepEqual(matches,[{id,name,type:'Note',role:['owner','editor','viewer'][i]}]);
      }
      await viewer.goto(base);
      await btn(viewer.locator('#nav'),'Shared').click();
      await btn(viewer,name+' Viewer').click();
    } else await viewer.goto(link);

    await btn(viewer,'View file').click();await viewer.locator('.access-controls pre').getByText('Ready for review').waitFor();
    assert.equal(await btn(viewer,'Open in editor').count(),0);
    assert.equal((await api(other,'file-open')).status(),404);
    const initial=await (await api(viewer,'file-open')).json();
    assert.equal((await api(viewer,'file-save',{revision:initial.revision,file:initial.file})).status(),403);
    assert.equal((await api(editor,'file-access',{revision:initial.revision,member:users[3],role:'editor'})).status(),403);
    await editor.goto(link);await btn(editor,'Open in editor').click();
    await editor.getByLabel('Content',{exact:true}).fill('Approved for review v2');
    await btn(editor,'Save').click();
    await editor.waitForFunction(()=>[...sharedEditingSessions.values()].some(s=>s.status==='Shared · Saved'),null,{timeout:12000}).catch(async e=>{
      console.error(await editor.evaluate(()=>[...sharedEditingSessions.values()].map(({status,error})=>({status,error}))));throw e;
    });
    await btn(viewer,'Reload shared version').click();await btn(viewer,'View file').click();
    await viewer.locator('.access-controls pre').getByText('Approved for review v2').waitFor();
    assert.equal((await api(editor,'file-save',{revision:initial.revision,file:initial.file})).status(),409);
    await btn(dialog,'Reload shared version').click();
    await owner.waitForFunction(()=>!document.querySelector('.access-controls')?.inert);

    await dialog.getByRole('button',{name:/Open (in editor|latest shared version)/}).click();
    await editor.context().setOffline(true);
    await editor.getByLabel('Content',{exact:true}).fill('Approved for review v2\nReviewer signed');
    await btn(editor,'Save').click();
    await owner.getByLabel('Content',{exact:true}).fill('Board approved for review v2');
    await btn(owner,'Save').click();
    await owner.waitForFunction(()=>[...sharedEditingSessions.values()].some(s=>s.status==='Shared · Saved'));
    await editor.context().setOffline(false);
    await editor.waitForFunction(()=>[...sharedEditingSessions.values()].some(s=>s.status==='Shared · Merged changes'));
    const combined='Board approved for review v2\nReviewer signed';
    for(const page of [owner,editor]){
      await page.goto(link);
      await page.locator('dialog.access-dialog').getByRole('button',{name:/Open (in editor|latest shared version)/}).click();
      const reopened=await page.getByLabel('Content',{exact:true}).inputValue({timeout:8000}).catch(async e=>{
        console.error('Reopen',page===owner?'owner':'editor',await page.locator('dialog[open]').allTextContents());throw e;
      });
      assert.equal(reopened,combined);
    }
    console.log('PASS independent owner and editor changes survived disconnect, reconnect and reopening on both accounts');
    await editor.goto(base+'/#notes');
    await btn(editor.locator('#nav'),'Notes').click();
    await btn(editor,'Actions for '+name).click();await btn(editor.locator('#file-menu'),'Open file').click();
    assert.equal(await editor.getByLabel('Content',{exact:true}).inputValue(),combined);
    assert.ok(await editor.locator('.shared-save-state').isVisible());
    console.log('PASS library reopen restores the editing session after a full browser reload');
    await owner.goto(link);
    await dialog.getByLabel('Role for '+users[1]).waitFor();
    await dialog.getByLabel('Role for '+users[1]).selectOption('viewer');
    const writerRow=dialog.locator('.access-member').filter({hasText:users[1]});
    await btn(writerRow,'Update').click();
    await owner.waitForFunction(()=>document.querySelector('.access-dialog [role=status]').textContent==='Access updated.');
    const downgraded=await (await api(editor,'file-open')).json();assert.equal(downgraded.role,'viewer');
    console.log('PASS viewer saw editor changes and owner downgraded editor.');
    await editor.getByLabel('Content',{exact:true}).fill('Downgraded user edits only their own copy');await btn(editor,'Save').click();
    await editor.waitForFunction(()=>[...sharedEditingSessions.values()].some(s=>s.error?.includes('view only')),null,{timeout:12000}).catch(async error=>{
      console.error(await editor.evaluate(()=>({session:[...sharedEditingSessions.values()].map(({status,error})=>({status,error})),dialog:document.querySelector('dialog[open]')?.innerText,local:files.find(f=>f.type==='Note' && f.name.startsWith('Finance review'))?.content})));throw error;
    });
    const confirmed=await (await api(viewer,'file-open')).json();
    assert.equal(confirmed.file.content,combined);
    await btn(dialog.locator('.access-member').filter({hasText:users[2]}),'Remove').click();
    await dialog.getByLabel('Role for '+users[2]).waitFor({state:'detached'});
    assert.equal((await api(viewer,'file-open')).status(),404);
    console.log('PASS restricted link, normal editor Save → viewer, stale revision, editor downgrade, revocation and uninvited account');
    await btn(dialog,'Close').click();
    await owner.goto(base+'/#financial-planning');
    await btn(owner,'Update with Scout').click();
    await owner.locator('#assistant-prompt').fill('Update the board pack and share the deck with '+users[2]+' as viewer');
    await owner.locator('#assistant-send').click();
    const review=owner.getByRole('dialog',{name:'Review board pack'});
    await review.waitFor();assert.match(await review.innerText(),/viewer access to the new presentation/);
    await btn(review,'Apply board pack').click();
    await owner.waitForFunction(()=>!assistantRequests.size,null,{timeout:30000});
    const output=owner.getByRole('link',{name:'Open restricted link'});
    assert.ok(await output.count(),await owner.locator('#assistant-thread').innerText()+' '+await owner.locator('#assistant-status').innerText());
    const deckUrl=await output.getAttribute('href');await viewer.goto(deckUrl);
    await btn(viewer,'View file').waitFor();
    const deck=await viewer.evaluate(async id=>roleRequest('file-open',id),new URL(deckUrl).searchParams.get('sharedFile'));
    assert.equal(deck.role,'viewer');assert.equal(deck.file.ext,'pptx');
    const count=await viewer.evaluate(async payload=>(await readOfficeArchive(sharedOfficeBytes(payload))).names.filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).length,deck.file);
    assert.equal(count,11);
    console.log('PASS Scout built and granted view-only access to an 11-slide deck in one confirmed run');
    if(!server){
      await owner.goto(base);await editor.goto(base);
      const workbook='Shared workbook '+suffix;
      await owner.evaluate(name=>{
        const file=create('Sheet',name,[['Metric','Actual'],['Revenue','10']]);
        save([...files,file]);navigate('Sheets');
      },workbook);
      await btn(owner,'Actions for '+workbook).click();await btn(owner.locator('#file-menu'),'Share').click();
      await btn(dialog,'Create restricted link').click();
      const sheetLink=await dialog.getByLabel('Restricted link').inputValue();
      await dialog.getByLabel('Username or guest ID').fill(users[1]);await dialog.getByLabel('Access',{exact:true}).selectOption('editor');
      await btn(dialog,'Grant access').click();await dialog.getByLabel('Role for '+users[1]).waitFor();
      await editor.goto(sheetLink);await btn(editor,'Open in editor').click();await btn(dialog,'Open in editor').click();
      async function setCell(page,cell,value){
        const frame=page.frameLocator('.office-frame');
        await frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
        const address=frame.getByLabel('Cell address',{exact:true});
        await address.fill(cell);await address.press('Enter');
        await page.waitForFunction(wanted=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-address').dataset.selection===wanted,cell);
        const formula=frame.getByLabel('Cell value or formula',{exact:true});
        await formula.fill(value);await formula.press('Enter');
        await page.getByRole('button',{name:'Save',exact:true}).click();
        await page.waitForFunction(()=>document.querySelector('.shared-save-state')?.textContent==='Shared · Saved');
      }
      async function receive(page,cell,value){
        await page.bringToFront();
        await page.waitForFunction(()=>document.querySelector('.shared-save-state')?.textContent==='Shared · Up to date',null,{timeout:60000});
        const frame=page.frameLocator('.office-frame');
        await frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
        const address=frame.getByLabel('Cell address',{exact:true});await address.fill(cell);await address.press('Enter');
        await page.waitForFunction(([cell,value])=>{
          const doc=document.querySelector('.office-frame').contentDocument;
          return doc.querySelector('#cell-address').dataset.selection===cell && doc.querySelector('#cell-expression').value===value;
        },[cell,value]);
      }
      await setCell(owner,'B2','41');await receive(editor,'B2','41');
      await setCell(editor,'C2','23');await receive(owner,'C2','23');
      console.log('PASS two open native spreadsheet editors received each other’s saved cells without reopening the workbook');
    }
  }finally{await browser.close();if(server){await new Promise(resolve=>server.close(resolve));db.close();}}
})().catch(e=>{console.error(e);process.exitCode=1;});
