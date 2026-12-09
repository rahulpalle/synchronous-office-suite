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
async function fullEditors(page){
  for(const [view,name] of [['Docs','Operating plan'],['Sheets','Weekly metrics'],['Slides','Weekly review'],['Drawings','Workflow map']]){
    await button(page.locator('#nav'),view).click();
    await button(page,'Actions for '+name).click();
    assert.equal(await button(page,'Open lightweight editor').count(),0);
    await button(page,'Open file').click();
    await page.frameLocator('.office-frame').getByRole('tab',{name:'Home',exact:true}).waitFor({timeout:90000});
    await button(page,'Back to files').click();
  }
  await page.getByRole('link',{name:'Synchronous',exact:true}).click();
  assert.equal(await page.locator('#crumb').textContent(),'Home');
  await page.locator('#assistant').click();
  const prompt=page.locator('#assistant-prompt');
  await prompt.fill('Draft for editing');
  await checkTextClipboard(page,prompt);
  console.log('Verified the four full editor entry points and checked clipboard and history in the Scout composer.');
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
    await catalog(page);await controls(page);await fullEditors(page);assert.deepEqual(errors,[]);
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
