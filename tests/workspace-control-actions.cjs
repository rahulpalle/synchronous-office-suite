// Exercise the catalog and editing controls using disposable browser storage.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');
const button = (root,name) => root.getByRole('button',{name,exact:true});
async function catalog(page) {
  await button(page.locator('#nav'),'Plugins').click();
  const apps=await page.evaluate(()=>pluginApps.map(({name,group,url})=>({name,group,url})));
  const rows=page.locator('.plugin-entry');
  const detail=page.locator('#plugin-detail');
  for(const [index,app] of apps.entries()){
    await rows.nth(index).click();
    assert.equal(await detail.locator('#plugin-detail-title').innerText(),app.name);
    assert.equal(await detail.getByRole('link',{name:/Open app/}).getAttribute('href'),app.url);
    const icon=detail.locator('img').first();
    assert.ok(await icon.evaluate(async img=>{await img.decode();return img.naturalWidth>0;}));
    await button(detail,'Add to workspace').click();
    await button(detail,'Remove from Added').waitFor();
    await page.keyboard.press('Escape');
  }
  async function menu(id,option){
    const details=page.locator(id);
    await details.locator('summary').click();
    await button(details,option).click();
  }
  await menu('#plugin-filter-menu','Added');
  assert.equal(await rows.count(),apps.length);
  for(const group of new Set(apps.map(a=>a.group))){
    await menu('#plugin-filter-menu',group);
    assert.deepEqual(await rows.locator('strong').allTextContents(),apps.filter(a=>a.group===group).map(a=>a.name));
  }
  await menu('#plugin-filter-menu','Added');
  for(const [sort,order] of [['Name A–Z',1],['Name Z–A',-1]]){
    await menu('#plugin-sort-menu',sort);
    const names=await rows.locator('strong').allTextContents();
    assert.deepEqual(names,apps.map(a=>a.name).sort((a,b)=>order*a.localeCompare(b)));
  }
  await page.reload();
  await button(page.locator('#nav'),'Plugins').click();
  await menu('#plugin-filter-menu','Added');
  assert.equal(await rows.count(),apps.length);
  for(let i=0;i<apps.length;i++){
    await rows.first().click();
    await button(detail,'Remove from Added').click();
    await page.keyboard.press('Escape');
  }
  assert.equal(await rows.count(),0);
  await menu('#plugin-filter-menu','All apps');
  assert.equal(await rows.count(),apps.length);
  console.log('Verified each of '+apps.length+' catalog icons, destinations, add/remove actions, filters and both sort orders.');
}

async function checkTextClipboard(page,input){
  const original=await input.inputValue();
  await input.press('ControlOrMeta+a');await input.press('ControlOrMeta+c');
  assert.equal(await page.evaluate(()=>navigator.clipboard.readText()),original);
  await input.press('ControlOrMeta+x');assert.equal(await input.inputValue(),'');
  await input.press('ControlOrMeta+v');assert.equal(await input.inputValue(),original);
  await input.press('ControlOrMeta+z');assert.equal(await input.inputValue(),'');
  await input.press('ControlOrMeta+Shift+z');assert.equal(await input.inputValue(),original);
}

async function controls(page){
  const nav=name=>button(page.locator('#nav'),name).click(),editor=page.locator('#editor');
  const tool=name=>button(editor,name).click();
  await nav('Notes');
  await toolOutside('Grid view');
  await page.locator('.notes-grid:not(.list)').waitFor();
  await toolOutside('List view');
  await page.locator('.notes-grid.list').waitFor();
  await toolOutside('Team sync notes');
  const text=editor.getByLabel('Content',{exact:true});await text.fill('Plan ');
  await page.context().grantPermissions(['clipboard-read','clipboard-write'],{origin:new URL(page.url()).origin});
  await checkTextClipboard(page,text);
  await tool('Bullet');await tool('Date');
  assert.match(await text.inputValue(),/Plan • \S/);
  await tool('Checklist item');await editor.getByLabel('List item',{exact:true}).fill('Review');
  await tool('Remove checklist item');assert.equal(await editor.getByLabel('List item',{exact:true}).count(),0);
  await tool('Save');await toolOutside('Back to files');await toolOutside('Team sync notes');
  assert.match(await text.inputValue(),/Plan • \S/);await toolOutside('Back to files');
  await nav('Forms');await toolOutside('New form');
  await page.getByLabel('File name',{exact:true}).fill('Questions');
  const questions=editor.getByLabel('Question',{exact:true});
  await questions.first().fill('Alpha');await tool('Add question');await questions.nth(1).fill('Beta');
  await checkTextClipboard(page,questions.nth(1));
  const card=editor.locator('.form-question');
  await button(card.nth(1),'Duplicate question').click();await questions.nth(2).fill('Gamma');
  await button(card.nth(2),'Move question up').click();await button(card.first(),'Move question down').click();
  await button(card.last(),'Remove question').click();
  await tool('Save');await toolOutside('Back to files');await toolOutside('Questions');
  assert.deepEqual(await questions.evaluateAll(list=>list.map(q=>q.value)),['Gamma','Alpha']);
  await tool('Preview questions');await editor.getByText('Gamma',{exact:true}).waitFor();
  await tool('Edit questions');await questions.first().waitFor();await tool('Responses');await editor.getByText('Responses (0)').waitFor();
  await toolOutside('Back to files');
  async function toolOutside(name){await button(page,name).click();}
}
async function lightweightEditors(page){
  const editor=page.locator('#editor');
  async function open(section,name){
    await button(page.locator('#nav'),section).click();
    await button(page,'Actions for '+name).click();
    await button(page,'Open lightweight editor').click();
  }
  await open('Docs','Operating plan');
  const body=editor.getByRole('textbox',{name:'Document content'});
  await page.evaluate(()=>navigator.clipboard.write([new ClipboardItem({
    'text/html':new Blob(['<b>Formatted paste</b>'],{type:'text/html'}),
    'text/plain':new Blob(['Plain paste'],{type:'text/plain'})
  })]));
  await body.press('ControlOrMeta+a');await body.press('ControlOrMeta+v');
  assert.equal(await body.innerText(),'Formatted paste');
  assert.equal(await body.locator('b,strong').textContent(),'Formatted paste');
  await body.press('ControlOrMeta+z');
  await body.press('ControlOrMeta+a');await body.press('ControlOrMeta+Shift+v');
  await page.waitForFunction(()=>document.querySelector('.document-page').innerText==='Plain paste');
  assert.equal(await body.innerText(),'Plain paste');assert.equal(await body.locator('b,strong').count(),0);
  await body.fill('Review formatting');
  await body.selectText();await body.dispatchEvent('mouseup');
  const active=command=>body.evaluate((_,name)=>document.queryCommandState(name),command);
  for(const [label,command] of [['Bold','bold'],['Italic','italic'],['Underline','underline'],['Strikethrough','strikeThrough']]){
    await button(editor,label).click();
    assert.ok(await active(command),label+' must apply to the selected text');
  }
  await button(editor,'Clear formatting').click();assert.equal(await active('bold'),false);
  await button(editor,'Undo').click();assert.equal(await active('bold'),true);
  await button(editor,'Redo').click();assert.equal(await active('bold'),false);
  await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Docs','Operating plan');assert.equal(await body.innerText(),'Review formatting');
  await button(page,'Back to files').click();

  await open('Sheets','Weekly metrics');
  await page.context().grantPermissions(['clipboard-read','clipboard-write'],{origin:new URL(page.url()).origin});
  const cells=editor.getByRole('table',{name:'Worksheet cells'});
  const cell=address=>cells.getByLabel(address,{exact:true});
  const location=editor.getByLabel('Cell or range',{exact:true});
  const range=async address=>{await location.fill(address);await location.press('Enter');};
  await cell('H1').fill('42');await cell('I1').fill('=H1+1');await cell('J1').fill('=$I$1+1');await cell('J1').press('Enter');
  await range('H1:I1');await page.keyboard.press('ControlOrMeta+b');await page.keyboard.press('ControlOrMeta+c');
  assert.equal(await page.evaluate(()=>navigator.clipboard.readText()),'42\t43');
  await cell('H2').click();await cell('H2').press('ControlOrMeta+v');
  assert.equal(await cell('I2').inputValue(),'43');
  await cell('I2').click();assert.equal(await editor.getByLabel('Formula bar',{exact:true}).inputValue(),'=H2+1');
  await range('H1:I1');await page.keyboard.press('ControlOrMeta+x');
  assert.equal(await cell('H1').inputValue(),'');assert.equal(await cell('I1').inputValue(),'');
  await page.keyboard.press('ControlOrMeta+z');assert.equal(await cell('I1').inputValue(),'43');
  await page.keyboard.press('Control+y');assert.equal(await cell('I1').inputValue(),'');
  await cell('H3').click();await cell('H3').press('ControlOrMeta+v');
  await cell('I3').click();assert.equal(await editor.getByLabel('Formula bar',{exact:true}).inputValue(),'=H3+1');
  assert.equal(await cell('J1').inputValue(),'44');
  await cell('J1').click();assert.equal(await editor.getByLabel('Formula bar',{exact:true}).inputValue(),'=$I$3+1');
  await cell('I4').click();await cell('I4').press('ControlOrMeta+d');
  assert.equal(await editor.getByLabel('Formula bar',{exact:true}).inputValue(),'=H4+1');
  assert.equal(await cell('I3').evaluate(el=>el.style.fontWeight),'bold');
  await cell('I3').press('ControlOrMeta+a');assert.equal(await location.inputValue(),'A1:R42');
  await cell('I3').click();await cell('I3').press('ControlOrMeta+f');
  const find=editor.getByRole('searchbox',{name:'Find in worksheet'});await find.fill('Metric');await find.press('Enter');
  assert.equal(await location.inputValue(),'A1');await button(editor,'Home').click();
  await cells.getByLabel('A1',{exact:true}).click();
  await button(editor,'Copy values').click();
  await page.waitForFunction(async()=>await navigator.clipboard.readText()==='Metric');
  await cells.getByLabel('D1',{exact:true}).click();
  await button(editor,'Paste values').click();
  await page.waitForFunction(()=>document.querySelector('#editor [aria-label="D1"]').value==='Metric');
  const lookup=cells.getByLabel('E1',{exact:true});
  await lookup.fill('=XLOOKUP("Revenue",A2:A4,C2:C4)');
  await lookup.press('Enter');
  assert.equal(await lookup.inputValue(),'45100');
  await cells.getByLabel('F1',{exact:true}).click();await button(editor,'Formulas').click();
  await button(editor,'Function library').click();
  const library=page.getByRole('dialog',{name:'Function library'});
  assert.equal(await library.getByRole('option').count(),7);
  await library.getByRole('searchbox').fill('xlookup');
  await button(library,'Insert function').click();
  const builder=page.getByRole('dialog',{name:'Insert XLOOKUP'});
  await builder.getByLabel('Lookup value or cell').fill('Orders');
  await builder.getByLabel('Lookup range').fill('A2:A4');await builder.getByLabel('Return range').fill('C2:C4');
  await button(builder,'Insert').click();
  await button(editor,'Home').click();await button(editor,'Copy values').waitFor();
  assert.equal(await cells.getByLabel('F1',{exact:true}).inputValue(),'349');
  await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Sheets','Weekly metrics');
  assert.equal(await cells.getByLabel('D1',{exact:true}).inputValue(),'Metric');
  assert.equal(await lookup.inputValue(),'45100');
  assert.equal(await cells.getByLabel('F1',{exact:true}).inputValue(),'349');
  const sheets=editor.getByRole('group',{name:'Worksheets'});
  await button(sheets,'Add worksheet').click();
  await sheets.getByRole('button',{name:'Sheet 2',exact:true,pressed:true}).waitFor();
  await cells.getByLabel('A1',{exact:true}).fill('Second tab');
  await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Sheets','Weekly metrics');await button(sheets,'Sheet 2').click();
  assert.equal(await cells.getByLabel('A1',{exact:true}).inputValue(),'Second tab');
  await button(sheets,'Sheet 1').click();
  assert.equal(await cells.getByLabel('A1',{exact:true}).inputValue(),'Metric');
  const menu=page.getByRole('menu',{name:'Worksheet actions'});
  await button(sheets,'Sheet 2').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Rename worksheet',exact:true}).click();
  const rename=page.getByRole('dialog',{name:'Worksheet name'});
  await rename.getByRole('textbox').fill('Examples');
  await button(rename,'OK').click();
  await button(sheets,'Examples').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Duplicate worksheet',exact:true}).click();
  await sheets.getByRole('button',{name:'Examples (copy)',exact:true,pressed:true}).waitFor();
  assert.equal(await cell('A1').inputValue(),'Second tab');
  await button(sheets,'Examples (copy)').press('Shift+F10');
  await menu.getByRole('menuitem',{name:'Move left',exact:true}).click();
  assert.deepEqual(await sheets.locator('.worksheet-names button').allTextContents(),['Sheet 1','Examples (copy)','Examples']);
  const copy=button(sheets,'Examples (copy)'),original=button(sheets,'Examples');
  const target=await original.boundingBox();
  await copy.dragTo(original,{targetPosition:{x:target.width-2,y:target.height/2}});
  assert.deepEqual(await sheets.locator('.worksheet-names button').allTextContents(),['Sheet 1','Examples','Examples (copy)']);
  await original.click({button:'right'});
  await menu.getByRole('menuitem',{name:'Hide worksheet',exact:true}).click();
  await original.waitFor({state:'detached'});
  assert.ok(await page.evaluate(async()=>{
    const archive=await readOfficeArchive(excelPackage(activeEditor.readFile()));
    return /name="Examples"[^>]*state="hidden"/.test(await (await archive.read('xl/workbook.xml',100000)).text());
  }));
  await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Sheets','Weekly metrics');
  assert.deepEqual(await sheets.locator('.worksheet-names button').allTextContents(),['Sheet 1','Examples (copy)']);
  await button(sheets,'Worksheet options').click();
  await menu.getByRole('menuitem',{name:'Unhide worksheets',exact:true}).click();
  const unhide=page.getByRole('dialog',{name:'Unhide worksheets'});
  await unhide.getByRole('checkbox',{name:'Examples',exact:true}).check();
  await button(unhide,'Unhide').click();
  await original.waitFor();
  assert.deepEqual(await sheets.locator('.worksheet-names button').allTextContents(),['Sheet 1','Examples','Examples (copy)']);
  for(const name of ['Examples','Examples (copy)']){
    await button(sheets,name).click({button:'right'});
    await menu.getByRole('menuitem',{name:'Delete worksheet',exact:true}).click();
    await button(page.getByRole('dialog',{name:'Delete worksheet “'+name+'”?'}),'Delete worksheet').click();
    await button(sheets,name).waitFor({state:'detached'});
  }
  await button(sheets,'Sheet 1').click({button:'right'});
  assert.equal(await menu.getByRole('menuitem',{name:'Delete worksheet',exact:true}).isDisabled(),true);
  assert.equal(await menu.getByRole('menuitem',{name:'Hide worksheet',exact:true}).isDisabled(),true);
  await page.keyboard.press('Escape');
  await button(sheets,'Sheet 1').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Tab color…',exact:true}).click();
  const color=page.getByRole('dialog',{name:'Worksheet tab color'});
  await color.locator('input[type=color]').fill('#2563eb');await button(color,'Apply color').click();
  assert.equal(await button(sheets,'Sheet 1').evaluate(el=>el.style.getPropertyValue('--worksheet-tab-ink')),'#2563eb');
  await button(sheets,'Sheet 1').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Protect worksheet',exact:true}).click();
  assert.equal(await editor.locator('.sheet-grid').evaluate(el=>el.inert),true);
  assert.equal(await button(page,'Save').isEnabled(),true);
  await button(sheets,'Sheet 1').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Unprotect worksheet',exact:true}).click();
  assert.equal(await editor.locator('.sheet-grid').evaluate(el=>el.inert),false);
  await button(sheets,'Sheet 1').click({button:'right'});
  await menu.getByRole('menuitem',{name:'Move or copy to workbook…',exact:true}).click();
  const transfer=page.locator('#file-action-dialog');
  await transfer.getByLabel('Workbook name').fill('Worksheet copy test');
  await button(transfer,'Continue').click();
  const copiedSheet=page.getByRole('dialog',{name:'Worksheet copied to Worksheet copy test.'});
  await button(copiedSheet,'OK').click();
  assert.deepEqual(await page.evaluate(()=>{
    const sheet=files.find(file=>file.name==='Worksheet copy test').content.worksheets[0];
    return [sheet.name,sheet.tabColor,sheet.rows[0][0]];
  }),['Sheet 1','#2563eb','Metric']);
  await button(page,'Save').click();
  await button(page,'Back to files').click();
  await open('Slides','Weekly review');
  await checkTextClipboard(page,editor.getByLabel('Slide title',{exact:true}));
  const font=editor.getByRole('combobox',{name:'Slide font'});
  const bold=button(editor,'Bold slide text');
  const thumbnails=editor.locator('.slide-thumbnail');
  await font.selectOption('Georgia');
  await button(editor,'Duplicate slide').click();
  await font.selectOption('Verdana');
  await bold.click();
  await thumbnails.nth(0).click();
  assert.equal(await font.inputValue(),'Georgia');
  assert.equal(await bold.getAttribute('aria-pressed'),'false');
  await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Slides','Weekly review');await thumbnails.nth(1).click();
  assert.equal(await font.inputValue(),'Verdana');
  assert.equal(await bold.getAttribute('aria-pressed'),'true');
  await button(page,'Back to files').click();
  console.log('Duplicated slides retained independent font and emphasis after saving and reopening.');
  await open('Drawings','Workflow map');
  const drawing=editor.locator('.drawing-canvas');
  const initialCount=await drawing.locator('polyline').count();
  await drawing.scrollIntoViewIfNeeded();
  const bounds=await drawing.boundingBox();
  for(const [tool,pointCount] of [['Line',2],['Rectangle',5],['Ellipse',65],['Pen',6]]){
    await button(editor,tool).click();
    await page.mouse.move(bounds.x+60,bounds.y+45);
    await page.mouse.down();await page.mouse.move(bounds.x+140,bounds.y+100,{steps:4});await page.mouse.up();
    const count=await drawing.locator('polyline').last().evaluate(line=>line.points.numberOfItems);
    assert.equal(count,pointCount,tool+' stroke geometry');
  }
  await button(editor,'Undo drawing').click();assert.equal(await drawing.locator('polyline').count(),initialCount+3);
  const surface=editor.getByRole('group',{name:'Drawing canvas'});
  await surface.press('Meta+Shift+z');assert.equal(await drawing.locator('polyline').count(),initialCount+4);
  await surface.press('Control+z');assert.equal(await drawing.locator('polyline').count(),initialCount+3);
  await button(editor,'Redo drawing').click();await button(page,'Save').click();await button(page,'Back to files').click();
  await open('Drawings','Workflow map');assert.equal(await drawing.locator('polyline').count(),initialCount+4);
  await button(page,'Back to files').click();
  console.log('Lightweight Drawings verified four stroke tools, Undo, Redo and saved strokes after reopening.');
  await page.getByRole('link',{name:'Synchronous',exact:true}).click();
  assert.equal(await page.locator('#crumb').textContent(),'Home');
  await page.locator('#assistant').click();
  const prompt=page.locator('#assistant-prompt');
  await prompt.fill('Draft for editing');
  await checkTextClipboard(page,prompt);
  console.log('Notes, Forms, slide titles and the Scout composer passed native text clipboard and history checks.');
  console.log('Lightweight Docs applied and cleared four text formats, reversed and repeated the edit. Sheets copied and pasted through the browser clipboard and retained the new cell after reopening.');
}
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const page=await browser.newPage({viewport:{width:1366,height:850}});
    await page.route('https://**/*',r=>r.abort());
    const errors=[];page.on('pageerror',e=>errors.push(e.message));
    await page.goto('http://127.0.0.1:'+server.address().port);
    await catalog(page);await controls(page);await lightweightEditors(page);assert.deepEqual(errors,[]);
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
