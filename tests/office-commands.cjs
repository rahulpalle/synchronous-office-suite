// Exercise the compact ribbon through the same focus, selection and save paths as users.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

async function verifyControls(page, section, file) {
  const frame = page.frameLocator('.office-frame');
  const tab = name => frame.getByRole('tab', {name,exact:true});
  const tool = name => frame.getByRole('button', {name,exact:true});
  const canvas = frame.locator('#qtcanvas');
  const ready = () => frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
  async function savedContents() {
    await page.getByRole('button',{name:'Save',exact:true}).click();
    await page.waitForFunction(() =>
      document.querySelector('.office-status')?.textContent === 'Saved');
    return page.evaluate(async ({file,section}) => {
      const record = files.find(f => f.name === file);
      const zip = await readOfficeArchive(await savedOfficeBlob(record));
      const part = {Docs:'word/document.xml',Slides:'ppt/slides/slide1.xml',Drawings:'content.xml'}[section];
      const body = new DOMParser().parseFromString(await (await zip.read(part,4000000)).text(),'application/xml');
      const names = {Docs:['tbl','tr','tc'],Slides:['tbl','tr','tc'],Drawings:['table','table-row','table-cell']}[section];
      const table = body.getElementsByTagNameNS('*',names[0])[0];
      return {
        rows:table ? [...table.getElementsByTagNameNS('*',names[1])].map(row => row.getElementsByTagNameNS('*',names[2]).length) : [],
        text:table?.textContent,
        paths:[...body.getElementsByTagNameNS('*','path')].map(path=>path.getAttribute('svg:d')),
        merged:!!table?.getElementsByTagNameNS('*','gridSpan').length,
        diamond:[...body.getElementsByTagNameNS('*','enhanced-geometry')].some(el=>
          el.getAttributeNS('urn:oasis:names:tc:opendocument:xmlns:drawing:1.0','type') === 'diamond')
      };
    },{file,section});
  }

  await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
  await page.getByRole('button',{name:file,exact:true}).click();
  await ready();
  if(section==='Docs' || section==='Drawings'){
    // Hold just the final acknowledgement. Commands already confirmed for
    // this tab must stay clickable while other toolbar states are arriving.
    await frame.locator('body').evaluate(()=>{
      const receive=applyCommandState;
      let pending;
      applyCommandState=message=>{
        if(message.kind==='watch-ready')pending=message;
        else receive(message);
      };
      window.finishRibbonCheck=()=>{
        applyCommandState=receive;
        if(pending)receive(pending);
        delete window.finishRibbonCheck;
      };
    });
    await tab('Insert').click();
    const table=frame.locator('#commands [data-command=".uno:InsertTable"]');
    await table.click();
    assert.equal(await frame.locator('#commands').getAttribute('aria-busy'),'true');
    await frame.getByRole('dialog',{name:'Insert table',exact:true}).getByRole('button',{name:'Cancel'}).click();
    await frame.locator('body').evaluate(()=>window.finishRibbonCheck());
    await ready();await tab('Home').click();await ready();
  }
  const tabs = await frame.getByRole('tab').allTextContents();
  const viewport=page.viewportSize();
  for(const width of [viewport.width,390,320]){
    await page.setViewportSize({...viewport,width});
    const layout=await frame.locator('body').evaluate(body=>{
      const tools=[...body.querySelectorAll('#commands button,#commands select')].filter(el=>el.getClientRects().length);
      return {
        background:getComputedStyle(body).backgroundColor,
        overflow:document.documentElement.scrollWidth>innerWidth,
        sizes:[...new Set(tools.map(el=>el.getBoundingClientRect().height))],
        matchingFont:tools.every(el=>getComputedStyle(el).fontFamily===getComputedStyle(body).fontFamily)
      };
    });
    assert.equal(layout.background,'rgb(0, 0, 0)');
    assert.ok(layout.matchingFont && !layout.overflow,section+' toolbar font and viewport at '+width);
    assert.deepEqual(layout.sizes,[32],section+' toolbar targets at '+width);
  }
  await page.setViewportSize(viewport);
  const firstTab=tab(tabs[0]),lastTab=tab(tabs.at(-1));
  await firstTab.press('End');
  assert.equal(await lastTab.getAttribute('aria-selected'),'true');
  await lastTab.press('ArrowRight');
  assert.equal(await firstTab.getAttribute('aria-selected'),'true');
  await firstTab.press('ArrowLeft');
  await lastTab.press('Home');
  assert.deepEqual(await frame.locator('[role=tab][tabindex="0"]').allTextContents(),[tabs[0]]);
  const more = frame.getByRole('combobox',{name:'More tool groups',exact:true});
  const groups = await more.locator('option').evaluateAll(options => options.map(o=>o.value).filter(v=>v && v!=='desktop'));
  const paletteGroups = new Set();
  let commandCount = 0, choiceCount = 0;
  for (const title of [...tabs,...groups]) {
    if (tabs.includes(title)) await tab(title).click();
    else await more.selectOption(title);
    await ready();
    if(title==='View' && ['Slides','Drawings'].includes(section)){
      const toggle=tool(section==='Slides'?'Slide Pane':'Page Pane');
      const rail=frame.locator('#page-strip');
      await toggle.click();assert.equal(await rail.isHidden(),true);
      assert.equal(await toggle.getAttribute('aria-pressed'),'false');
      await toggle.click();assert.equal(await rail.isVisible(),true);
      assert.equal(await toggle.getAttribute('aria-pressed'),'true');
    }
    {
      const missing=await frame.locator('#commands button[data-command]:visible').evaluateAll(async buttons=>{
        const absent=await Promise.all(buttons.map(async button=>{
          const path=button.querySelector('svg path')?.getAttribute('d');
          if(path && path!=='undefined')return null;
          const image=button.querySelector('img');
          if(image){await image.decode().catch(()=>{});if(image.naturalWidth)return null;}
          return button.getAttribute('aria-label');
        }));
        return absent.filter(Boolean);
      });
      assert.deepEqual(missing,[],section+' '+title+' toolbar commands missing a rendered icon');
    }
    const controls = await frame.locator('#commands button[data-command]').evaluateAll(buttons =>
      buttons.map(b => ({id:b.dataset.command,name:b.getAttribute('aria-label'),visible:!b.hidden,
        available:!b.disabled,palette:b.hasAttribute('aria-haspopup') && b.dataset.command!=='.uno:InsertTable'})));
    assert.ok(controls.length,section+' '+title+' has commands');
    assert.equal(new Set(controls.map(c=>c.id)).size,controls.length);
    for (const c of controls) {
      assert.ok(c.name,section+' '+title+' '+c.id+' accessible name');
      if (!c.visible || !c.available || !c.palette || paletteGroups.has(c.id)) continue;
      const trigger=frame.locator('#commands [data-command="'+c.id+'"]');
      // Closing a native popup can change which tools apply to the active selection.
      if(!await trigger.isVisible() || !await trigger.isEnabled()) continue;
      paletteGroups.add(c.id);
      await trigger.click();
      const palette = frame.getByRole('dialog',{name:c.name.split(' (')[0],exact:true});
      await ready();
      const choices = palette.locator('button[data-command]:visible');
      assert.ok(await choices.count(),section+' '+c.name+' offers native commands');
      choiceCount += await choices.count();
      await palette.getByRole('button',{name:'Cancel',exact:true}).click();
      await ready();
    }
    commandCount += controls.length;
  }
  // Change groups without waiting for each engine update. The last selection must win.
  await tab('Home').click();
  await tab('View').click();
  await tab('Insert').click();
  await ready();
  const basicShapes = frame.getByRole('button',{name:/^Basic Shapes/});
  await basicShapes.click();
  const shapes = frame.getByRole('dialog',{name:'Basic Shapes',exact:true});
  await ready();
  assert.ok(await shapes.getByRole('button',{name:'Diamond',exact:true}).isEnabled());
  if (section === 'Drawings') {
    await shapes.getByRole('button',{name:'Diamond',exact:true}).click();
    await frame.locator('canvas[aria-busy="false"]').waitFor();
    const area = await canvas.boundingBox();
    await page.mouse.move(area.x + area.width*.45,area.y + area.height*.45);
    await page.mouse.down();
    await page.mouse.move(area.x + area.width*.58,area.y + area.height*.57,{steps:12});
    await page.mouse.up();
    assert.ok((await savedContents()).diamond,'The selected shape must be in the saved drawing');
    await page.keyboard.press('Escape');
    await tab('Home').click();await ready();
    const before=(await savedContents()).paths;
    await tool('Pencil').click();
    await frame.locator('canvas[aria-busy="false"]').waitFor();
    const x=area.x+area.width*.42,y=area.y+area.height*.55;
    for(const [offset,sign] of [[0,1],[40,-1]]) {
      await page.mouse.move(x,y+offset);await page.mouse.down();
      for(const [dx,dy] of [[20,-14],[38,-25],[58,8],[74,22],[94,-3]]) {
        await page.mouse.move(x+dx,y+offset+sign*dy,{steps:5});
      }
      await page.mouse.up();
    }
    const drawn=(await savedContents()).paths;
    assert.equal(drawn.length,before.length+2,'Pencil stays active between strokes');
    const strokes=drawn.filter(path=>!before.includes(path));
    assert.equal(new Set(strokes).size,2,'Each gesture supplies its own geometry');
    assert.ok(strokes.every(path=>/[cq]/i.test(path) && !/z\s*$/i.test(path)),'Both curves are open and editable');
    await tool('Undo').click();assert.deepEqual((await savedContents()).paths,drawn.slice(0,-1));
    await tool('Redo').click();assert.deepEqual((await savedContents()).paths,drawn);
    await page.getByRole('button',{name:'Back to files',exact:true}).click();
    await page.getByRole('button',{name:file,exact:true}).click();await ready();
    assert.deepEqual((await savedContents()).paths,drawn,'Pencil stroke survives reopening');
    await tab('Draw').click();await ready();
    assert.ok(await tool('Pencil').isEnabled(),'Draw tab offers the same freehand pencil');
  } else await shapes.getByRole('button',{name:'Cancel',exact:true}).click();
  await ready();

  if (section === 'Slides') {
    await tab('Home').click();
    const layout = frame.getByRole('combobox',{name:'Slide layout',exact:true});
    await layout.selectOption({label:'Title and two content areas'});
    await tab('View').click();
    await tab('Home').click();
    await ready();
    await page.waitForFunction(()=>document.querySelector('.office-frame')?.contentDocument
      .querySelector('select[aria-label="Slide layout"]')?.value === '3');
  }
  if (section !== 'Sheets') {
    await tab('Table').click();
    await tool('Table…').click();
    const chooser = frame.getByRole('dialog',{name:'Insert table',exact:true});
    await chooser.getByRole('spinbutton',{name:'Rows'}).fill('0');
    await chooser.getByRole('button',{name:'Insert',exact:true}).click();
    assert.ok(await chooser.isVisible(),'Invalid dimensions must keep the chooser open');
    await chooser.getByRole('button',{name:'Cancel',exact:true}).click();
    await tab('Insert').click();
    await tool('Table…').click();
    await chooser.getByRole('spinbutton',{name:'Rows'}).fill('3');
    await chooser.getByRole('spinbutton',{name:'Columns'}).fill('2');
    await chooser.getByRole('button',{name:'Insert',exact:true}).click();
    await chooser.waitFor({state:'hidden'});
    if (section === 'Docs') {
      await canvas.focus();
      await page.keyboard.type('North');
      await page.keyboard.press('Tab');
      await page.keyboard.type('South');
      await tab('Table').click();
      await tool('Insert Row Below').click();
      await tool('Insert Column After').click();
      await tab('Home').click();
      await tool('Undo').click();
      await tool('Redo').click();
      await tab('Table').click();
      await tool('Table Properties…').click();
      await frame.locator('canvas[aria-label*="Table" i][aria-label$=" dialog"]').waitFor();
      await page.keyboard.press('Escape');
      await frame.locator('canvas[aria-label$=" dialog"]').waitFor({state:'hidden'});
      await tool('Select Row').click();
      await tool('Merge Cells').click();
      assert.ok((await savedContents()).merged,'Merged cells must be stored in the DOCX');
      await tab('Home').click();
      await tool('Undo').click();
    }
    const expected = section==='Docs' ? [3,3,3,3] : [2,2,2];
    const result = await savedContents();
    assert.deepEqual(result.rows,expected,section+' saved table dimensions');
    if (section==='Docs'){
      assert.match(result.text,/North.*South/s);
      await canvas.focus();await page.keyboard.press('Tab');
      await tab('Table').click();await ready();
      await tool('Insert Row Above').click();
      await tool('Insert Column Before').click();
      assert.deepEqual((await savedContents()).rows,[4,4,4,4,4],'Insert a row above and a column before the active cell');
      await tool('Delete selected columns').click();
      await tool('Delete Row').click();
      assert.deepEqual((await savedContents()).rows,expected,'Remove the selected column and row');
      await tool('Delete Table').click();
      assert.deepEqual((await savedContents()).rows,[],'Remove the table from the file');
      await tab('Home').click();await tool('Undo').click();
      assert.deepEqual((await savedContents()).rows,expected,'Restore the table with Undo');
    }
    await page.getByRole('button',{name:'Back to files',exact:true}).click();
    await page.getByRole('button',{name:file,exact:true}).click();
    await ready();
    assert.deepEqual((await savedContents()).rows,expected,section+' reopened table');
  }
  console.log(section+' checked '+(tabs.length+groups.length)+' tool groups, '+commandCount+' ribbon buttons and '+choiceCount+' choices in '+paletteGroups.size+' menus');
}
(async () => {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    for (const [section,file] of Object.entries({Docs:'Operating plan',Sheets:'Weekly metrics',Slides:'Weekly review',Drawings:'Workflow map'})) {
      if (process.env.OFFICE_QA_SECTION && process.env.OFFICE_QA_SECTION !== section) continue;
      const page = await browser.newPage({viewport:{width:1366,height:850}});
      const errors=[];
      page.on('pageerror',e=>errors.push(e.message));
      try {
        await page.goto('http://127.0.0.1:'+server.address().port);
        await verifyControls(page, section, file);
        assert.deepEqual(errors,[],section+' browser errors');
      } finally { await page.close(); }
    }
  } finally { await browser?.close(); server.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
