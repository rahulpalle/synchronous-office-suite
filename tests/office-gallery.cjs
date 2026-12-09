// Exercise the real pointer tools. The observer is served only by this test's local server.
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

const editors = {
  Docs:['swriter','Operating plan'], Sheets:['scalc','Weekly metrics'],
  Slides:['simpress','Weekly review'], Drawings:['sdraw','Workflow map']
};
const drawingMenus = new Set([
  'BasicShapes','SymbolShapes','ArrowShapes','StarShapes','CalloutShapes','FlowChartShapes',
  'ConnectorToolbox','Objects3DToolbox','ArrowsToolbox','LineToolbox'
].map(name=>'.uno:'+name));
const query = `
  if (data.kind==='gallery-test') {
    const controller=model.getCurrentController();
    const page=model.getDrawPage?.() || controller.getActiveSheet?.()?.getDrawPage() || controller.getCurrentPage();
    if (Number.isInteger(data.restore)) {
      if (controller.getActiveSheet) controller.select(controller.getActiveSheet().getCellByPosition(0,0));
      while (page.getCount()>data.restore) page.remove(page.getByIndex(page.getCount()-1));
    }
    port.postMessage({kind:'gallery-test',count:page.getCount()});
    return;
  }`;
async function draw(page,canvas,id){
  const bounds=await canvas.boundingBox();
  const x=bounds.x+bounds.width*.47,y=bounds.y+bounds.height*.42;
  await page.mouse.move(x,y);await page.mouse.down();
  await page.mouse.move(x+70,y+48,{steps:4});await page.mouse.up();
  if(/CircleCut|\.uno:Arc$|Pie|EllipseCut|CircleArc|EllipseArc/.test(id)){
    await page.mouse.click(x+55,y+15);await page.mouse.click(x+20,y+32);
  }
  if(/Polygon|Bezier/.test(id)){
    await page.mouse.click(x+55,y+15);await page.mouse.dblclick(x+20,y+32);
  }
  if(/Freeline/.test(id)) await page.keyboard.press('Escape');
}
async function checkSection(browser,origin,section,catalog,menuFilter){
  const [module,file]=editors[section];
  const context=await browser.newContext({viewport:{width:1440,height:900}});
  let parent,choice;
  try{
    const page=await context.newPage();
    await page.goto(origin);await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
    await page.getByRole('button',{name:file,exact:true}).click();
    const frame=page.frameLocator('.office-frame'),canvas=frame.locator('#qtcanvas');
    const ready=()=>frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
    await ready();
    const engine=page.frames().find(f=>f.url().includes('/office/frame.html'));
    const count=restore=>engine.evaluate(restore=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>{officeThread.removeEventListener('message',receive);reject(Error('Drawing editor did not respond.'));},7000);
      function receive(event){
        if(event.data.kind!=='gallery-test') return;
        clearTimeout(timer);officeThread.removeEventListener('message',receive);resolve(event.data.count);
      }
      officeThread.addEventListener('message',receive);
      officeThread.postMessage({kind:'gallery-test',restore});
    }),restore);
    let checked=0;
    const groups=catalog.modules[module];
    for(const [menu,options] of Object.entries(catalog.palettes[module])){
      if(!drawingMenus.has(menu))continue;
      if(menuFilter && menu!=='.uno:'+menuFilter)continue;
      parent=menu;
      const group=['Insert','Draw','Home','3d',...Object.keys(groups)].find(name=>groups[name]?.includes(parent));
      assert.ok(group,parent+' is reachable');
      const tab=frame.getByRole('tab',{name:group,exact:true});
      for(const option of options){
        choice=option;
        // Inserting a drawing object can open its contextual formatting ribbon.
        if(await tab.count()){
          if(await tab.getAttribute('aria-selected')!=='true')await tab.click();
        }else{
          const more=frame.getByLabel('More tool groups');
          if(await more.inputValue()!==group)await more.selectOption(group);
        }
        await ready();
        const initial=await count();
        await frame.locator('#commands [data-command="'+catalog.commands[parent][2]+'"]').click();
        await ready();await frame.locator('dialog[open] [data-command="'+catalog.commands[option][2]+'"]').click();
        await frame.locator('canvas[aria-busy="false"]').waitFor();
        await draw(page,canvas,option);
        let result=await count();
        for(let attempt=0;attempt<10 && result===initial;attempt++){
          await page.waitForTimeout(100);result=await count();
        }
        assert.ok(result>initial,section+' '+option+' must create an editable drawing object');
        await page.keyboard.press('Escape');await count(initial);
        checked++;
      }
      console.log(section+' '+parent.slice(5)+': '+options.length+' choices created objects.');
    }
    return checked;
  }catch(error){
    throw new Error(section+' '+parent+' / '+choice+': '+error.message,{cause:error});
  }finally{await context.close();}
}
(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const handler=createWorkspaceHandler({apiKey:'',models:[]});
  const thread=readFileSync('office/thread.js','utf8');
  const hook="if (data.kind === 'open') {";
  assert.ok(thread.includes(hook));
  const fixture=thread.replace(hook,()=>query+'\n'+hook);
  const catalog=JSON.parse(readFileSync('office/runtime/ribbon.json','utf8'));
  const server=createServer((req,res)=>{
    if(req.url!=='/office/thread.js')return handler(req,res);
    res.setHeader('Content-Type','text/javascript');res.end(fixture);
  });
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const names=process.argv[2]?[process.argv[2]]:Object.keys(editors);
    for(const name of names){
      let count=0;
      count=await checkSection(browser,'http://127.0.0.1:'+server.address().port,name,catalog,process.argv[3]);
      console.log(name+' created objects with all '+count+' shape and line choices.');
    }
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
