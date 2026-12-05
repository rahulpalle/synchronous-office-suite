// Provider consent and transport are fixtures. The app, callbacks, browser UI and imports run normally.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const env=Object.fromEntries(['GOOGLE','MICROSOFT'].flatMap(v=>['ID','SECRET'].map(k=>['SYNCHRONOUS_'+v+'_CLIENT_'+k,'test'])));
  let document,googleReply,graphReply;
  const attached=[],attachment=Buffer.from([0,1,127,140,255]);
  const sends=[],seen=[],folders=[],drafts={gmail:[],outlook:[]};
  const profile='person@example.test',subject='Planning update', body='See the new operating plan.';
  function mockMessage(key,id='msg') {
    const draft=id!=='msg';
    if (key==='gmail') return {id,threadId:'thread1',internalDate:'1700000000000',labelIds:seen.includes(key)?[]:['UNREAD'],
      payload:{parts:[{filename:'review.bin',mimeType:'application/octet-stream',body:{attachmentId:'att-1',size:attachment.length}}],mimeType:'text/plain',body:{data:Buffer.from(body).toString('base64url')},headers:[{name:'Subject',value:subject},{name:'From',value:profile},{name:'To',value:'other@example.test'},{name:'Message-ID',value:'<original@example.test>'}]}};
    return {id,subject,hasAttachments:true,from:{emailAddress:{address:profile}},toRecipients:[{emailAddress:{address:'other@example.test'}}],receivedDateTime:'2023-11-14T22:13:20Z',body:{contentType:'text',content:body},isRead:seen.includes(key),isDraft:draft};
  }
  const googleFile={id:'file',name:'Cloud report',mimeType:'application/vnd.google-apps.document',webViewLink:'https://docs.google.com/document/d/example/edit'};
  const msFile={id:'file',name:'Cloud report.docx',file:{},webUrl:'https://onedrive.live.com/'};
  async function upstream(target,opts={}) {
    const url=new URL(target);
    if (url.pathname.endsWith('/token')) return Response.json({access_token:opts.body.get('redirect_uri').split('/').at(-2),expires_in:3600});
    if (url.host==='files.example.test') {assert.equal(opts.headers,undefined);return new Response(document);}
    const key=opts.headers.Authorization.split(' ')[1],path=url.pathname;
    if (key==='drive' || key==='onedrive') {
      if(path.endsWith('/export')) {assert.match(url.searchParams.get('mimeType'),/wordprocessingml/);return new Response(document);}
      if(path.endsWith('/content'))return new Response(null,{status:302,headers:{location:'https://files.example.test/download'}});
      if(path.endsWith('/file'))return Response.json(key==='drive'?googleFile:msFile);
      if (key==='drive') {
        const sub=url.searchParams.get('q').includes("'child' in parents");
        folders.push(sub?'child':'root');
        return Response.json({files:sub?[googleFile]:[{id:'child',name:'Reports',mimeType:'application/vnd.google-apps.folder'}]});
      }
      if(path.includes('root/children'))return Response.json({value:[{id:'child',name:'Reports',folder:{}}]});
      assert.ok(path.endsWith('items/child/children'));return Response.json({value:[msFile]});
    }
    const dto=opts.body && JSON.parse(opts.body);
    if(path.endsWith('/attachments/att-1')) return Response.json({data:attachment.toString('base64url')});
    if(path.endsWith('/attachments/att-1/$value')) return new Response(attachment);
    if(path.endsWith('/attachments')) {
      if(opts.method==='POST'){attached.push(dto);return Response.json({id:'added'});}
      return Response.json({value:[{'@odata.type':'#microsoft.graph.fileAttachment',id:'att-1',name:'review.bin',size:attachment.length}]});
    }
    if (path.endsWith('/send')) {sends.push(key);return key==='gmail'?Response.json({id:'new'}):new Response(null,{status:202});}
    if (path.endsWith('/modify') || opts.method==='PATCH') {seen.push(key);return Response.json({});}
    if (opts.method==='POST') {
      if(key==='gmail') googleReply=dto.message;
      else graphReply=dto;
      const id='draft'+(drafts[key].length+1);drafts[key].push(id);return Response.json({id});
    }
    if (path.endsWith('/drafts'))return Response.json({drafts:drafts[key].map(id=>({id,message:{id}}))});
    if (path.includes('/mailFolders/')) return Response.json({value:path.includes('/drafts/')?drafts[key].map(id=>mockMessage(key,id)):[mockMessage(key)]});
    if(path.endsWith('/messages'))return Response.json({messages:[{id:'msg'}]});
    return Response.json(mockMessage(key,path.split('/').at(-1)));
  }
  const server=createServer(createWorkspaceHandler({calendarOptions:{env,upstream}}));
  await new Promise(r=>server.listen(0,'127.0.0.1',r));
  const url='http://127.0.0.1:'+server.address().port;
  let browser;
  try {
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page=await browser.newPage({viewport:{width:1100,height:800}});
    const errors=[];page.on('pageerror',e=>errors.push(e.message));
    await page.route('https://**/*',route=>route.abort());
    await page.route(/\/api\/accounts\/\w+\/connect$/,async route=>{
      const reply=await route.fetch({maxRedirects:0}),auth=new URL(reply.headers().location);
      assert.equal(auth.searchParams.get('code_challenge_method'),'S256');
      const target=new URL(auth.searchParams.get('redirect_uri'));target.searchParams.set('code','fixture');target.searchParams.set('state',auth.searchParams.get('state'));
      await route.fulfill({status:302,headers:{Location:target.href},body:''});
    });
    await page.goto(url);
    document=Buffer.from(await page.evaluate(async()=>Array.from(new Uint8Array(await nativeExport.Doc[3]({name:'Cloud report',content:'Portable cloud contents'}).arrayBuffer()))));
    const btn=(name,parent=page)=>parent.getByRole('button',{name,exact:true});
    const nav=name=>btn(name,page.locator('#nav')).click();
    const dialog=page.locator('#file-action-dialog');
    for (const [key,label] of [['drive','Google Drive'],['onedrive','OneDrive']]) {
      await nav('Docs');await btn('Cloud files').click();
      await dialog.getByLabel('File account').selectOption(key);
      await btn('Connect '+label,dialog).click();
      await btn('Reports',dialog).click();
      await dialog.getByRole('link',{name:'Open original'}).waitFor();
      await btn('Import copy',dialog).click();
      await page.locator('.office-frame').waitFor();
      const imported=await page.evaluate(()=>files.filter(f=>f.name==='Cloud report').at(-1));
      assert.equal(imported.officeExtension,'docx');
      const stored=await page.evaluate(async f=>Array.from(new Uint8Array(await (await savedOfficeBlob(f)).arrayBuffer())),imported);
      assert.deepEqual(Buffer.from(stored),document);
      await page.reload();
    }
    assert.ok(folders.includes('child'));
    for (const [key,label] of [['gmail','Gmail'],['outlook','Outlook']]) {
      await nav('Email');await page.getByLabel('Mailbox',{exact:true}).selectOption(key);
      await btn('Connect '+label).click();
      const row=page.locator('.mailbox-row').filter({hasText:subject});
      await row.click();await dialog.getByText(body,{exact:true}).waitFor();
      const pendingDownload=page.waitForEvent('download');await btn('Download review.bin',dialog).click();
      const chunks=[];for await(const part of await(await pendingDownload).createReadStream())chunks.push(part);
      assert.deepEqual(Buffer.concat(chunks),attachment);
      await btn('Mark as read',dialog).click();await row.click();await btn('Reply',dialog).click();
      assert.equal(await dialog.getByLabel('To',{exact:true}).inputValue(),profile);
      await dialog.getByLabel('Attachment files').setInputFiles({name:'review.bin',mimeType:'application/octet-stream',buffer:attachment});
      await dialog.getByLabel('Attach workspace file').selectOption({label:'Operating plan · Doc'});
      await dialog.getByText('Operating plan.docx ×',{exact:true}).waitFor();
      await dialog.getByLabel('Message',{exact:true}).fill('Revised figures');await btn('Save to drafts',dialog).click();
      await dialog.getByText('Draft saved in '+label+'.').waitFor();await btn('Close',dialog).click();
      await page.getByLabel('Mail folder').selectOption('drafts');
      await page.locator('.mailbox-row').first().click();
      await btn('Send saved draft',dialog).click();await btn('Send',page.locator('.workspace-dialog')).click();await dialog.waitFor({state:'hidden'});
    }
    assert.equal(googleReply.threadId,'thread1');assert.match(Buffer.from(googleReply.raw,'base64url').toString(),/In-Reply-To: <original@example.test>/);
    const mime=Buffer.from(googleReply.raw,'base64url').toString();
    assert.match(mime,/multipart\/mixed/);assert.match(mime,/filename="Operating plan.docx"/);assert.ok(mime.includes(attachment.toString('base64')));
    assert.deepEqual(Buffer.from(attached[0].contentBytes,'base64'),attachment);
    assert.equal(Buffer.from(attached[1].contentBytes,'base64').subarray(0,2).toString(),'PK');
    assert.equal(graphReply.message.toRecipients[0].emailAddress.address,profile);
    assert.deepEqual(sends,['gmail','outlook']);assert.deepEqual(seen,['gmail','outlook']);assert.deepEqual(errors,[]);
    console.log('Drive and OneDrive imported original bytes. Gmail and Outlook read, marked, drafted threaded replies and sent saved drafts with simulated accounts.');
  } finally {if(browser)await browser.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1});
