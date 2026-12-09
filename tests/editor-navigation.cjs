const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');

(async()=>{
  let browser,server;
  try{
    let url=process.env.WORKSPACE_TEST_URL;
    if(!url){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
      url='http://127.0.0.1:'+server.address().port;
    }
    browser=process.env.EDITOR_BROWSER==='webkit'?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH});
    const failures=[];
    for(const type of process.argv.slice(2).length?process.argv.slice(2):['Sheet','Doc','Slide','Drawing','Board','Note','History']){
      const page=await browser.newPage({viewport:{width:1490,height:940}});
      page.setDefaultTimeout(12000);
      const errors=[];
      page.on('pageerror',e=>errors.push(e.message));
      const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true});
      try{
        await page.goto(url);
        if(type==='Board'){
          // Isolate the export from storage and membership. public-messages.cjs exercises actual shared delivery.
          const room={id:'board-test',kind:'board',name:'Weekly board',members:['designer']};
          const shapes=[
            {type:'note',x:-40,y:-20,w:150,h:75,text:'Research & review'},
            {type:'rect',x:160,y:0,w:24,h:27},
            {type:'ellipse',x:196,y:27,w:60,h:25,color:'#ffaa66'},
            {type:'arrow',x:180,y:50,w:-50,h:20},
            {type:'pen',x:130,y:75,w:18,h:20,points:[[0,0],[15,20],[18,4]]}
          ];
          await page.route('**/api/collab?*',route=>{
            const action=new URL(route.request().url()).searchParams.get('action');
            const result={session:{user:'designer'},inbox:{rooms:[room]},history:{items:shapes.map((shape,i)=>({id:String(i),sent:i,shape:{...shape,id:String(i)}}))}};
            return route.fulfill({json:result[action]});
          });
          await page.evaluate(()=>sharedWhiteboards());await button(room.name).click();
          await page.locator('canvas[aria-label="Whiteboard canvas"][aria-busy=false]').waitFor();
          const pending=page.waitForEvent('download');await button('Export SVG').click();const download=await pending;
          assert.equal(download.suggestedFilename(),'Weekly board.svg');
          const pieces=[];for await(const part of await download.createReadStream())pieces.push(part);
          const svg=await page.evaluate(raw=>{
            const doc=new DOMParser().parseFromString(raw,'image/svg+xml');
            return {view:doc.documentElement.getAttribute('viewBox'),text:doc.querySelector('text')?.textContent,
              color:doc.querySelector('ellipse')?.parentNode.getAttribute('stroke'),paths:doc.querySelectorAll('path').length,images:doc.querySelectorAll('image').length};
          },Buffer.concat(pieces).toString());
          assert.deepEqual(svg,{view:'-60 -40 336 155',text:'Research & review',color:'#ffaa66',paths:2,images:0});
          assert.deepEqual(errors,[]);console.log('Board passed');continue;
        }
        await page.evaluate(async type=>{
          const content={Sheet:{worksheets:[{name:'Inputs',rows:[[2],[4],['text'],['=A1+A2']]},{name:"Owner's plan",rows:[[25]]}]},Doc:{html:'<h1>Review</h1><p>Body copy</p><h4>Details</h4><p style="text-align:center;line-height:1.5"><span style="font-family:Rubik;font-size:18pt;color:#445566;background-color:#ffccdd">Final copy</span></p><ol start="4"><li>Decision</li><li>Vote</li></ol>'},
            Slide:[['First','One'],['Second','Two'],['Third','Three']],Note:'One A+B and a+b.'}[type];
          const file=create(type==='History'?'Doc':type,'Navigation fixture',content);
          if(type==='History'){
            const blob=wordPackage({content:'First checkpoint'});
            let saved=await commitOfficeBlob({...file,officeExtension:'docx'},undefined,blob);
            saved=await commitOfficeBlob(saved,saved,blob);
            showOfficeHistory(saved);return;
          }
          if(type==='Note')file.note={items:[{id:crypto.randomUUID(),text:'A+B task',done:true}]};
          if(type==='Drawing'){
            const source=await readOfficeArchive(drawingPackage({content:[]}));
            const parts={};
            for(const name of source.names){
              const member=await source.read(name,1000000);
              parts[name]=name==='content.xml'?new TextEncoder().encode((await member.text()).replace(/<draw:page .*?<\/draw:page>/,
                ['First','Second','Third'].map(label=>'<draw:page draw:name="'+label+'" draw:master-page-name="Canvas"/>').join(''))):new Uint8Array(await member.arrayBuffer());
            }
            openWorkspaceFile(await commitOfficeBlob({...file,officeExtension:'odg'},undefined,zipOffice(parts)));
            return;
          }
          save([...files,file]);openWorkspaceFile(file);
        },type);
        const frame=page.frameLocator('.office-frame');
        if(!['History','Note'].includes(type))await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:100000});
        if(type==='Sheet'){
          const address=frame.getByRole('textbox',{name:'Cell address'});
          await address.fill('A1:A4');await address.press('Enter');
          const stat=frame.getByLabel('Selection statistic'),value=frame.getByLabel('Selection result');
          for(const [kind,expected] of Object.entries({SUM:12,AVERAGE:4,COUNT:4,COUNTNUMS:3,MIN:2,MAX:6})){
            await stat.selectOption(kind);await value.filter({hasText:new RegExp('^'+expected+'$')}).waitFor();
          }
          await address.fill('A1');await address.press('Enter');await stat.waitFor({state:'hidden'});
          await address.fill("'Owner''s plan'!$A$1");await address.press('Enter');
          await frame.getByRole('button',{name:"Owner's plan",exact:true,pressed:true}).waitFor();
          assert.equal(await frame.getByLabel('Cell value or formula').inputValue(),'25');
          await frame.getByRole('button',{name:'Inputs',exact:true}).click();
          await frame.getByRole('button',{name:'Inputs',exact:true,pressed:true}).waitFor();
          await address.fill('A4');await address.press('Enter');
          await frame.locator('#cell-address[data-selection="A4"]').waitFor();
          assert.equal(await frame.getByLabel('Cell value or formula').inputValue(),'=A1+A2');
          await frame.getByRole('tab',{name:'Data',exact:true}).click();
          await button('Goal Seek',frame).click();
          const dialog=frame.getByRole('dialog',{name:'Goal Seek'}),result=dialog.locator('output');
          await dialog.getByLabel('Formula cell').fill('A4');
          await dialog.getByLabel('Target value').fill('20');await dialog.getByLabel('Changing cell').fill('A1');
          await button('Calculate',dialog).click();await result.filter({hasText:/./}).waitFor();assert.equal(await result.textContent(),'A1 = 16');
          await button('Apply',dialog).click();await dialog.waitFor({state:'hidden'});
          await button('Save').click();await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
          const values=await page.evaluate(async()=>{
            const book=await chartWorkbook(files.find(f=>f.name==='Navigation fixture'));
            return book.read('Inputs').map(row=>Number(row[0]));
          });
          assert.equal(values[0],16);assert.equal(values[3],20);
        }
        if(type==='Doc'){
          const view=frame.getByRole('tab',{name:'View',exact:true});
          if(await view.count())await view.click();else await frame.getByLabel('More tool groups').selectOption('View');
          await button('Document outline',frame).click();
          const outline=frame.getByRole('navigation',{name:'Document outline'});
          await button('Details',outline).waitFor();
          assert.deepEqual(await outline.locator('.outline-entries button').allTextContents(),['Review','Details']);
          await button('Details',outline).click();await page.keyboard.type('Edited ');
          await button('Save').click();
          await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
          const text=await page.evaluate(async()=>{
            const f=files.find(f=>f.name==='Navigation fixture'),zip=await readOfficeArchive(await savedOfficeBlob(f));
            return (await zip.read('word/document.xml',1000000)).text();
          });
          assert.match(text.replace(/<[^>]+>/g,''),/Edited Details/);
          assert.match(text,/w:ascii="Rubik"/);assert.match(text,/w:val="445566"/i);
          assert.match(text,/w:fill="ffccdd"/i);assert.match(text,/w:jc w:val="center"/);assert.match(text,/<w:numPr>/);
        }
        if(type==='Slide' || type==='Drawing'){
          const engine=page.frames().find(f=>f.url().includes('/office/frame.html'));
          await engine.evaluate(()=>{
            window.pageFeedback=[];
            officeThread.addEventListener('message',({data})=>{if(data.kind==='view-feedback')window.pageFeedback.push(data.message);});
            for(const name of ['contextmenu','mousedown','mouseup'])document.querySelector('#page-strip').addEventListener(name,event=>{
              if(event.button===2)window.pageFeedback.push([name,event.target.closest('[data-page]')?.dataset.page]);
            });
          });
          const pageTab=i=>frame.locator('#page-strip button[data-page="'+i+'"]');
          await pageTab(2).waitFor();
          await pageTab(0).dragTo(pageTab(2));
          await frame.locator('#page-strip button[data-page="2"][aria-current=page]').waitFor();
          await pageTab(2).click({button:'right'});
          await frame.getByRole('menuitem',{name:'Move up',exact:true}).click();
          await frame.locator('#page-strip button[data-page="1"][aria-current=page]').waitFor();
          await button('Save').click();
          await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
          const order=await page.evaluate(async type=>{
            const f=files.find(f=>f.name==='Navigation fixture'),zip=await readOfficeArchive(await savedOfficeBlob(f));
            const xml=async path=>new DOMParser().parseFromString(await(await zip.read(path,2000000)).text(),'application/xml');
            const tags=(doc,name)=>Array.from(doc.getElementsByTagNameNS('*',name));
            if(type==='Drawing')return tags(await xml('content.xml'),'page').map(node=>node.getAttribute('draw:name'));
            const rels=tags(await xml('ppt/_rels/presentation.xml.rels'),'Relationship');
            return Promise.all(tags(await xml('ppt/presentation.xml'),'sldId').map(async node=>{
              const target=rels.find(r=>r.getAttribute('Id')===node.getAttribute('r:id')).getAttribute('Target');
              return tags(await xml('ppt/'+target),'t')[0].textContent;
            }));
          },type);
          assert.deepEqual(order,['Second','First','Third']);
          await button('Back to files').click();
          await page.locator('#nav [data-view="'+(type==='Slide'?'Slides':'Drawings')+'"]').click();
          await button('Navigation fixture').click();
          await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:100000});
          await pageTab(2).waitFor();
          for(const format of ['svg','png']){
            await page.getByLabel('Export format',{exact:true}).selectOption(format+'-zip');
            const pending=page.waitForEvent('download');
            await button('Export').click();const download=await pending;
            const stream=await download.createReadStream(),parts=[];for await(const part of stream)parts.push(part);
            const images=await page.evaluate(async bytes=>{
              const zip=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
              return Promise.all(zip.names.map(async name=>{
                const blob=await zip.read(name,10000000);
                const valid=name.endsWith('.svg')?new DOMParser().parseFromString(await blob.text(),'image/svg+xml').documentElement.localName==='svg':
                  Array.from(new Uint8Array(await blob.slice(0,8).arrayBuffer())).join(',')==='137,80,78,71,13,10,26,10';
                return {name,valid};
              }));
            },[...Buffer.concat(parts)]);
            assert.deepEqual(images,[1,2,3].map(i=>({name:(type==='Slide'?'Slide ':'Page ')+i+'.'+format,valid:true})));
          }
        }
        if(type==='Note'){
          const body=page.getByRole('textbox',{name:'Content',exact:true}),item=page.getByRole('textbox',{name:'List item',exact:true});
          await body.press(process.platform==='darwin'?'Meta+f':'Control+f');
          const query=page.getByRole('searchbox',{name:'Find text in note'});await query.fill('a+b');
          assert.equal(await page.locator('.note-find output').textContent(),'3 matches');
          await button('Previous match').click();assert(await item.evaluate(e=>e===document.activeElement && e.selectionStart===0 && e.selectionEnd===3));
          await page.getByRole('textbox',{name:'Replace with'}).fill('review');
          await button('Replace all').click();assert.equal(await body.inputValue(),'One review and review.');
          await button('Close find').click();await button('Hide completed items').click();await item.waitFor({state:'hidden'});
          await button('Hide completed items').click();await item.waitFor();
          await button('Save').click();
          await page.waitForFunction(()=>files.some(f=>f.content==='One review and review.' && f.note?.items[0].text==='review task' && f.note.items[0].done));
          await body.fill('Follow up\n- [x] Received');await button('Convert text to checklist').click();
          await button('Save').click();
          await page.waitForFunction(()=>files.some(f=>f.name==='Navigation fixture' && f.content==='' &&
            f.note?.items.map(i=>i.text+':'+i.done).join('|')==='review task:true|Follow up:false|Received:true'));
        }
        if(type==='History'){
          await button('Name version').first().click();
          await page.getByRole('textbox',{name:'Version name'}).fill('Approved checkpoint');
          await button('OK').click();await page.getByText(/Current · Approved checkpoint/).waitFor();
          await button('Close',page.locator('#file-action-body')).click();
          const checkpoint=await page.evaluate(async()=>{
            let f=files.find(f=>f.name==='Navigation fixture');
            const key=f.officeBlob,blob=await savedOfficeBlob(f);
            for(let i=0;i<8;i++)f=await commitOfficeBlob(f,f,blob);
            const restored=await restoreArchive(await inspectArchive(await makeWorkspaceBackup()));
            const copy=files.find(item=>item.parent===restored.root && item.name===f.name);
            const named=Object.keys(copy.officeVersionNames)[0];
            return {name:copy.officeVersionNames[named],distinct:named!==copy.officeBlob,retained:copy.officeVersions.some(v=>v.key===named),bytes:(await readOfficeRevision(named)).size};
          });
          assert.equal(checkpoint.name,'Approved checkpoint');assert(checkpoint.distinct && checkpoint.retained && checkpoint.bytes>0);
        }
        assert.deepEqual(errors,[]);console.log(type+' passed');
      }catch(error){
        failures.push(type);const engine=page.frames().find(f=>f.url().includes('/office/frame.html'));
        console.error(type,await page.locator('.office-notice:not([hidden]), .office-status').allTextContents(),
          await engine?.evaluate(()=>window.pageFeedback || document.querySelector('#editor-feedback')?.textContent).catch(()=>null),errors,error.message);
      }finally{await page.close();}
    }
    assert.equal(failures.length,0,'Failed workflows: '+failures.join(', '));
  }finally{await browser?.close();server?.closeAllConnections();server?.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
