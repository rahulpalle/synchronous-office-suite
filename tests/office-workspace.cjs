// Playwright regression for the embedded editors. Uses a temporary server and browser profile.
const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { chromium } = require('playwright');

async function checkSlideThumbnails(page, frame) {
  const deck=await page.evaluate(async()=>{
    const slides=Array.from({length:16},(_,i)=>['Slide '+(i+1),'Body '+(i+1)]);
    slides[1]=['Priorities','Launch','columns','Hiring'];
    slides[2]=['',''];
    return Array.from(new Uint8Array(await powerpointPackage({content:slides}).arrayBuffer()));
  });
  const pick=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Import PPTX',exact:true}).click();
  await (await pick).setFiles({name:'Slide previews.pptx',mimeType:'application/octet-stream',buffer:Buffer.from(deck)});
  const size=page.viewportSize();
  const rail=frame.locator('#page-strip');
  for (const [width,index] of [[size.width,2],[390,3],[390,16]]) {
    await page.setViewportSize({width,height:size.height});
    const tab=rail.getByRole('button',{name:'Slide '+index,exact:true});
    await tab.click();
    const current=rail.locator('[aria-current="page"][aria-label="Slide '+index+'"]');
    await current.locator('img[src]').evaluate(img=>img.decode());
    const preview=await current.evaluate(row=>{
      const box=row.querySelector('.page-thumbnail'),img=box.firstElementChild;
      const rect=box.getBoundingClientRect(),track=row.getBoundingClientRect();
      const style=getComputedStyle(box),edge=parseFloat(style.outlineOffset)+parseFloat(style.outlineWidth);
      const canvas=document.createElement('canvas');
      canvas.width=img.naturalWidth;canvas.height=img.naturalHeight;
      const ctx=canvas.getContext('2d');ctx.drawImage(img,0,0);
      const pixels=ctx.getImageData(0,0,canvas.width,canvas.height).data;
      return {
        number:row.firstElementChild.textContent,background:style.backgroundColor,
        fullBorder:edge>=2 && Math.min(rect.left-track.left,track.right-rect.right,rect.top-track.top,track.bottom-rect.bottom)>=edge,
        fits:Math.abs(rect.height-rect.width*img.naturalHeight/img.naturalWidth)<1,
        hasContent:pixels.some((channel,i)=>i%4===0 && channel>100)
      };
    });
    assert.deepEqual(preview,{number:String(index),background:'rgb(0, 0, 0)',fullBorder:true,fits:true,hasContent:index!==3});
    assert.equal(await rail.locator('[aria-current="page"]').count(),1);
  }
  await page.setViewportSize(size);
  await page.getByRole('button',{name:'Back to files',exact:true}).click();
}

async function verifyEditors(browser, url) {
  const page = await browser.newPage({ colorScheme: 'light', viewport: { width: 1440, height: 900 } });
  const errors = [];
  page.on('pageerror', error => errors.push(error.message));
  await page.route('https://**/*', route => route.abort());
  const button = name => page.getByRole('button', { name, exact: true });
  const navigate = pageName => page.locator('#nav').getByRole('button', { name: pageName, exact: true }).click();
  const frame = page.frameLocator('.office-frame');
  const tab = name => frame.getByRole('tab', { name, exact: true });
  const ready = async () => {
    await page.locator('.office-frame:not([data-opening])').waitFor({timeout:90000});
    await tab('Home').waitFor();
  };
  async function save() {
    await button('Save').click();
    await page.waitForFunction(() => document.querySelector('.office-status')?.textContent === 'Saved' &&
      document.querySelector('.native-file-actions [aria-label="Save"]')?.disabled === false);
  }
  async function download(format) {
    await page.getByLabel('Export format', { exact: true }).selectOption(format);
    const pending = page.waitForEvent('download');
    await button('Export').click();
    const file = await pending;
    assert.equal(await file.failure(), null);
    const stream = await file.createReadStream();
    const chunks = [];
    for await (const chunk of stream) chunks.push(chunk);
    return Buffer.concat(chunks);
  }
  async function storedFile(name) {
    return page.evaluate(key => JSON.parse(localStorage.getItem('synchronous.files')).find(f => f.name === key), name);
  }
  try {
    await page.goto(url);
    await navigate('Sheets');
    const fixture = await page.evaluate(async () => {
      const content = { worksheets: [
        { name: 'Inputs', rows: [['Label', 'Units'], ['North', '9'], ['South', '15'], ['East', '21']] },
        { name: 'Review', rows: [['Total', '=SUM(Inputs!$B$2:$B$4)'], ['Formula check', '=1/0']] }
      ] };
      return Array.from(new Uint8Array(await excelPackage({ content }).arrayBuffer()));
    });
    const pick = page.waitForEvent('filechooser');
    await button('Import XLSX').click();
    await (await pick).setFiles({ name: 'Forecast.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from(fixture) });
    await ready();
    await page.locator('.office-notice').waitFor({state:'hidden'});
    await page.waitForFunction(() => getComputedStyle(document.querySelector('.office-frame')).opacity === '1');
    const canvas = frame.locator('canvas');
    const address=frame.getByRole('textbox',{name:'Cell address'}),formula=frame.getByRole('textbox',{name:'Cell value or formula'});
    async function goToCell(value) {
      await address.fill(value);await address.press('Enter');
      await page.waitForFunction(expected=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-address').dataset.selection===expected,value);
    }
    await goToCell('B2');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value==='9');
    await tab('Insert').click();
    await frame.getByRole('button',{name:'Insert Cells…',exact:true}).click();
    const insertCells=frame.getByRole('dialog',{name:'Insert Cells',exact:true});
    await insertCells.waitFor();
    assert.equal(await insertCells.getByLabel('Shift cells down').isChecked(),true);
    assert.deepEqual(await insertCells.evaluate(el=>{
      const style=getComputedStyle(el),label=getComputedStyle(el.querySelector('label'));
      return [style.backgroundColor,style.borderTopWidth,style.fontFamily.split(',')[0].replaceAll('"',''),label.fontSize,label.textDecorationLine];
    }),['rgb(21, 21, 21)','1px','Instrument Sans','14px','none']);
    await page.keyboard.press('Enter');
    await insertCells.waitFor({state:'hidden'});
    await goToCell('B3');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value==='9');
    await tab('Home').click();
    await frame.getByRole('button',{name:'Undo',exact:true}).click();
    await goToCell('B2');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value==='9');
    await tab('Insert').click();
    await frame.getByRole('button',{name:'Insert Cells…',exact:true}).click();
    await insertCells.getByLabel('Shift cells right').check();
    await insertCells.getByRole('button',{name:'OK',exact:true}).click();
    await insertCells.waitFor({state:'hidden'});
    await goToCell('C2');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value==='9');
    await tab('Home').click();
    await frame.getByRole('button',{name:'Undo',exact:true}).click();
    await address.fill('A1:B4');await address.press('Enter');
    await tab('Insert').click();
    const pivot=frame.getByRole('button',{name:'Insert or Edit Pivot Table',exact:true});
    const source=frame.getByRole('dialog',{name:'Select Source',exact:true});
    await pivot.click();
    await source.getByRole('radio',{name:'Current selection'}).waitFor();
    await page.keyboard.press('Escape');
    await source.waitFor({state:'hidden'});
    await pivot.click();
    await source.getByRole('button',{name:'OK',exact:true}).click();
    const layout=frame.getByLabel('Pivot Table Layout dialog',{exact:true});
    await layout.waitFor();
    await require('./native-dialog-appearance.cjs').checkNativeDialog(layout);
    await page.keyboard.press('Escape');
    await frame.getByLabel('Office editing canvas',{exact:true}).waitFor();
    await goToCell('B2');
    await tab('Home').click();
    await formula.fill('12');await formula.press('Enter');
    await frame.getByLabel('Cell fill',{exact:true}).fill('#345678');
    await frame.getByRole('button',{name:'Review',exact:true}).click();await goToCell('B1');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value.startsWith('='));
    await goToCell('C1');
    await formula.fill('=Inputs!$B$2*10');await formula.press('Enter');
    await frame.getByRole('button',{name:'Inputs',exact:true}).click();
    await goToCell('D1');
    await page.keyboard.type('=IF(Review!$B$1>10,SUM(B2:B4),0)');
    // Save must commit a formula that is still in Calc's cell editor.
    await save();
    await tab('Formulas').click();
    await frame.getByRole('button', { name: 'Recalculate Hard', exact: true }).click();
    await frame.getByRole('button', { name: 'Check formulas', exact: true }).click();
    await frame.getByRole('button', { name: /Review!B2.*DIV\/0/ }).waitFor();
    await frame.getByRole('button', { name: 'Close formula check' }).click();
    await save();
    const workbook = await storedFile('Forecast');
    assert.ok(workbook.officeBlob);
    assert.match(workbook.officeExcerpt, /North\t12/);
    assert.match(workbook.officeExcerpt, /Total\t48/);
    assert.match(workbook.officeExcerpt, /Total\t48\t120/);
    const csv = (await download('csv')).toString();
    assert.match(csv, /48/);
    const xlsx = await download('xlsx');
    assert.equal(xlsx.subarray(0, 2).toString(), 'PK');
    const metadata=require('node:child_process').execFileSync('python3',['-c',[
      'import io, sys, zipfile',
      'from xml.etree import ElementTree as ET',
      'with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as book:',
      '    view=ET.fromstring(book.read("xl/workbook.xml")).find(".//{*}workbookView")',
      '    assert view is not None and all(view.get(k) not in ("0","false") for k in ("showSheetTabs","showHorizontalScroll","showVerticalScroll"))',
      '    print(book.read("xl/styles.xml").decode())'
    ].join('\n')],{input:xlsx,encoding:'utf8'});
    assert.match(metadata,/345678/i);
    assert.equal((await download('xls')).subarray(0,8).toString('hex'), 'd0cf11e0a1b11ae1');
    await button('Back to files').click();
    await button('Forecast').click();
    await ready();
    await save();
    assert.match((await storedFile('Forecast')).officeExcerpt, /Total\t48/);
    await button('Back to files').click();
    await button('Actions for Forecast').click();
    await page.locator('#file-menu').getByRole('button', { name: 'Version history' }).click();
    const history = page.locator('.version-history .version-entry');
    assert.ok(await history.count() >= 2);
    const originalDownload = page.waitForEvent('download');
    await history.last().getByRole('button', { name: 'Download' }).click();
    const original = await (await originalDownload).createReadStream();
    const originalChunks = [];
    for await (const chunk of original) originalChunks.push(chunk);
    assert.deepEqual(Buffer.concat(originalChunks), Buffer.from(fixture));
    async function copyVersion(row,name) {
      await row.getByRole('button',{name:'Make a copy',exact:true}).click();
      const prompt=page.getByRole('dialog',{name:'Name this version’s copy'});
      await prompt.getByRole('textbox').fill(name);
      await prompt.getByRole('button',{name:'OK',exact:true}).click();
      await page.locator('#file-action-dialog').waitFor({state:'hidden'});
    }
    await copyVersion(history.last(),'Original forecast');
    await button('Original forecast').click();await ready();await save();
    assert.match((await storedFile('Original forecast')).officeExcerpt,/Total\t45/);
    assert.match((await storedFile('Forecast')).officeExcerpt,/Total\t48/);
    await button('Back to files').click();await button('Actions for Forecast').click();
    await page.locator('#file-menu').getByRole('button',{name:'Version history'}).click();
    await history.last().getByRole('button', { name: 'Restore' }).click();
    await button('Forecast').click();
    await ready();
    await save();
    assert.match((await storedFile('Forecast')).officeExcerpt, /Total\t45/);
    await frame.getByRole('button',{name:'Inputs',exact:true}).click();
    await goToCell('D3');
    await formula.fill('=');
    await frame.getByRole('button',{name:'Review',exact:true}).click();
    await frame.locator('#sheet-strip button[aria-pressed="true"]').filter({hasText:'Review'}).waitFor();
    await canvas.click({position:{x:60,y:30}});
    await page.waitForFunction(()=>/^='Review'![A-Z]+1$/.test(document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value));
    await formula.press('Enter');
    await frame.locator('#sheet-strip button[aria-pressed="true"]').filter({hasText:'Inputs'}).waitFor();
    await save();
    assert.match((await storedFile('Forecast')).officeExcerpt,/South\t15\t\tTotal/);
    const worksheets=frame.getByRole('navigation',{name:'Worksheets'});
    await goToCell('E2');
    await page.keyboard.type('Before adding');
    await worksheets.getByRole('button',{name:'Add worksheet'}).click();
    await worksheets.getByRole('button',{name:'Sheet 3',exact:true,pressed:true}).waitFor();
    await goToCell('A1');await formula.fill('New tab entry');
    await worksheets.getByRole('button',{name:'Add worksheet'}).click();
    await worksheets.getByRole('button',{name:'Sheet 4',exact:true,pressed:true}).waitFor();
    await save();
    await button('Back to files').click();await button('Forecast').click();await ready();
    for(const [sheet,cell,text] of [['Inputs','E2','Before adding'],['Sheet 3','A1','New tab entry'],['Sheet 4','A1','']]){
      await worksheets.getByRole('button',{name:sheet,exact:true}).click();await goToCell(cell);
      await page.waitForFunction(value=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value===value,text);
    }
    await formula.fill("='Sheet 3'!A1");await formula.press('Enter');
    await worksheets.getByRole('button',{name:'Sheet 3',exact:true}).click();
    await tab('Layout').click();
    await frame.locator('[data-command=".uno:RenameTable"]').click();
    const rename=frame.getByRole('dialog',{name:'Rename worksheet'});
    await rename.getByRole('textbox').fill('Forecast FY27');
    await rename.getByRole('button',{name:'Rename',exact:true}).click();
    const renamed=worksheets.getByRole('button',{name:'Forecast FY27',exact:true});
    await renamed.waitFor();
    await renamed.dblclick();
    await rename.getByRole('textbox').fill('Inputs');
    await rename.getByRole('button',{name:'Rename',exact:true}).click();
    await frame.locator('#editor-feedback').filter({hasText:'already has that name'}).waitFor();
    await save();await button('Back to files').click();
    await button('Forecast').click();await ready();await renamed.waitFor();
    await worksheets.getByRole('button',{name:'Sheet 4',exact:true}).click();await goToCell('A1');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value.includes('Forecast FY27'));
    const worksheetMenu=frame.getByRole('menu',{name:'Worksheet actions'});
    const copied=worksheets.getByRole('button',{name:'Forecast FY27 (copy)',exact:true});
    for(const action of ['Move','Copy']){
      await renamed.click({button:'right'});
      await worksheetMenu.getByRole('menuitem',{name:action+' to workbook…',exact:true}).click();
      const dialog=page.getByRole('dialog',{name:action+' worksheet',exact:true});
      await dialog.getByRole('button',{name:action,exact:true}).waitFor();
      assert.equal(await dialog.getByLabel('Operation',{exact:true}).count(),0);
      await dialog.getByRole('button',{name:'Cancel',exact:true}).click();
    }
    await renamed.click({button:'right'});
    await worksheetMenu.getByRole('menuitem',{name:'Duplicate worksheet',exact:true}).click();
    await copied.waitFor();await goToCell('A1');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value==='New tab entry');
    await copied.click({button:'right'});
    await worksheetMenu.getByRole('menuitem',{name:'Rename worksheet',exact:true}).click();
    await rename.getByRole('textbox').fill('Comparison');
    await rename.getByRole('button',{name:'Rename',exact:true}).click();
    const comparison=worksheets.getByRole('button',{name:'Comparison',exact:true});
    await comparison.waitFor();
    const orderedTabs=worksheets.locator('.sheet-names button');
    await comparison.press('Shift+F10');
    await worksheetMenu.getByRole('menuitem',{name:'Move right',exact:true}).click();
    await orderedTabs.last().filter({hasText:'Comparison'}).waitFor();
    await comparison.click({button:'right'});
    await worksheetMenu.getByRole('menuitem',{name:'Move left',exact:true}).click();
    await orderedTabs.nth(3).filter({hasText:'Comparison'}).waitFor();
    const sheetFour=worksheets.getByRole('button',{name:'Sheet 4',exact:true});
    const fourSize=await sheetFour.boundingBox();
    await comparison.dragTo(sheetFour,{targetPosition:{x:fourSize.width-3,y:fourSize.height/2}});
    await orderedTabs.last().filter({hasText:'Comparison'}).waitFor();
    for(const sheet of [sheetFour,comparison]){
      await sheet.click({button:'right'});
      await worksheetMenu.getByRole('menuitem',{name:'Hide worksheet',exact:true}).click();
      await sheet.waitFor({state:'detached'});
    }
    await save();await button('Back to files').click();await button('Forecast').click();await ready();
    await renamed.waitFor();
    assert.deepEqual(await orderedTabs.allTextContents(),['Inputs','Review','Forecast FY27']);
    await worksheets.getByRole('button',{name:'Worksheet options'}).click();
    await worksheetMenu.getByRole('menuitem',{name:'Unhide worksheets',exact:true}).click();
    const unhide=frame.getByRole('dialog',{name:'Unhide worksheets'});
    await unhide.getByRole('checkbox',{name:'Comparison',exact:true}).check();
    await unhide.getByRole('checkbox',{name:'Sheet 4',exact:true}).check();
    await unhide.getByRole('button',{name:'Unhide',exact:true}).click();
    await orderedTabs.last().filter({hasText:'Comparison'}).waitFor();
    await comparison.dragTo(sheetFour,{targetPosition:{x:3,y:fourSize.height/2}});
    await orderedTabs.nth(3).filter({hasText:'Comparison'}).waitFor();
    await renamed.click({button:'right'});
    await worksheetMenu.getByRole('menuitem',{name:'Delete worksheet',exact:true}).click();
    const deleteSheet=frame.getByRole('dialog',{name:'Delete worksheet “Forecast FY27”?'});
    await deleteSheet.getByRole('button',{name:'Cancel'}).click();
    await renamed.waitFor();
    await renamed.click({button:'right'});
    await worksheetMenu.getByRole('menuitem',{name:'Delete worksheet',exact:true}).click();
    await deleteSheet.getByRole('button',{name:'Delete worksheet',exact:true}).click();
    await renamed.waitFor({state:'detached'});
    await save();await button('Back to files').click();await button('Forecast').click();await ready();
    await comparison.waitFor();
    assert.deepEqual(await orderedTabs.allTextContents(),['Inputs','Review','Comparison','Sheet 4']);
    await worksheets.getByRole('button',{name:'Sheet 4',exact:true}).click();await goToCell('A1');
    await page.waitForFunction(()=>document.querySelector('.office-frame').contentDocument.querySelector('#cell-expression').value.includes('#REF!'));
    await button('Back to files').click();

    const lockedBytes=await page.evaluate(async bytes=>{
      const archive=await readOfficeArchive(new Blob([new Uint8Array(bytes)])),parts={};
      for(const path of archive.names){
        const member=await archive.read(path,1000000);
        if(path==='xl/workbook.xml'){
          const doc=new DOMParser().parseFromString(await member.text(),'application/xml');
          const lock=doc.createElementNS(doc.documentElement.namespaceURI,'workbookProtection');
          lock.setAttribute('lockStructure','1');lock.setAttribute('workbookPassword','CC1A');
          doc.documentElement.prepend(lock);
          parts[path]=new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
        }else parts[path]=new Uint8Array(await member.arrayBuffer());
      }
      return Array.from(new Uint8Array(await zipOffice(parts).arrayBuffer()));
    },fixture);
    const lockPick=page.waitForEvent('filechooser');
    await button('Import XLSX').click();
    await(await lockPick).setFiles({name:'Structure locked.xlsx',mimeType:'application/octet-stream',buffer:Buffer.from(lockedBytes)});
    await ready();
    await worksheets.getByRole('button',{name:'Inputs',exact:true}).waitFor();
    assert.equal(await worksheets.getByRole('button',{name:'Add worksheet'}).isDisabled(),true);
    await worksheets.getByRole('button',{name:'Inputs',exact:true}).click({button:'right'});
    assert.equal(await worksheetMenu.getByRole('menuitem',{name:'Delete worksheet'}).isDisabled(),true);
    assert.equal(await worksheetMenu.getByRole('menuitem',{name:'Move to workbook…',exact:true}).isDisabled(),true);
    assert.equal(await worksheetMenu.getByRole('menuitem',{name:'Copy to workbook…',exact:true}).isEnabled(),true);
    assert.equal(await worksheetMenu.getByRole('menuitem',{name:'Rename worksheet'}).isDisabled(),true);
    assert.equal(await worksheetMenu.getByRole('menuitem',{name:'Hide worksheet',exact:true}).isDisabled(),true);
    assert.equal(await worksheets.getByRole('button',{name:'Inputs',exact:true}).getAttribute('data-worksheet-movable'),null);
    await page.keyboard.press('Escape');
    await goToCell('A2');await formula.fill('Edited within the lock');await formula.press('Enter');
    await save();
    assert.match((await storedFile('Structure locked')).officeExcerpt,/Edited within the lock/);
    const savedLock=await page.evaluate(async()=>{
      const blob=await savedOfficeBlob(files.find(f=>f.name==='Structure locked'));
      return (await readWorkbookStructureLock(blob))?.getAttribute('workbookPassword');
    });
    assert.equal(savedLock,'CC1A');
    await button('Back to files').click();

    await navigate('Slides');
    await checkSlideThumbnails(page,frame);
    await button('Weekly review').click();
    await ready();
    await tab('Insert').click();
    await frame.getByRole('button', { name: 'Duplicate Slide', exact: true }).click();
    await save();
    assert.match((await storedFile('Weekly review')).officeExcerpt, /Page 2/);
    const slides=frame.getByRole('navigation',{name:'Pages'});
    await slides.getByRole('button',{name:'Slide 1',exact:true}).click();
    await slides.locator('[aria-label="Slide 1"][aria-current="page"] img[src]').evaluate(image=>image.decode());
    await slides.getByRole('button',{name:'Slide 2',exact:true}).click();
    await slides.locator('[aria-label="Slide 2"][aria-current="page"]').waitFor();
    const pdf = await download('pdf');
    assert.equal(pdf.subarray(0, 5).toString(), '%PDF-');
    await button('Back to files').click();
    await button('Weekly review').click();
    await ready();
    assert.equal((await download('ppt')).subarray(0,8).toString('hex'), 'd0cf11e0a1b11ae1');
    await tab('Slide Show').click();
    await frame.getByRole('button', { name: 'Start from First Slide', exact: true }).click();
    await frame.getByText('1 / 2', { exact: true }).waitFor();
    await frame.locator('#slide-image').evaluate(image => image.decode());
    await frame.getByRole('button', { name: 'Speaker notes', exact: true }).click();
    assert.equal(await frame.locator('#slide-notes').isVisible(), true);
    await page.keyboard.press('ArrowRight');
    await frame.getByText('2 / 2', { exact: true }).waitFor();
    await page.keyboard.press('Escape');
    await frame.locator('#slide-player').waitFor({ state: 'hidden' });
    await tab('Transitions').click();
    await frame.getByRole('button', { name: 'Slide Transition', exact: true }).click();
    await tab('Animations').click();
    await frame.getByRole('button', { name: 'Animation', exact: true }).click();
    await button('Back to files').click();

    // Two slides with an on-click entrance on the first. The first click must
    // reveal the object, the next must advance to the next slide.
    const pickDeck = page.waitForEvent('filechooser');
    await button('Import PPTX').click();
    await (await pickDeck).setFiles(require('node:path').join(__dirname, 'fixtures', 'shape-entrance.odp'));
    await ready();
    const vectorShow = (await download('svg')).toString();
    assert.match(vectorShow, /ooo:number-of-slides="2"/);
    await tab('Slide Show').click();
    await frame.getByRole('button', { name: 'Start from First Slide', exact: true }).click();
    const stage = frame.frameLocator('#animated-view');
    await stage.locator('#id5[visibility="hidden"]').waitFor({ state: 'attached' });
    await stage.locator('svg').first().click({ position: { x: 90, y: 90 } });
    await stage.locator('#id5').waitFor({ state: 'visible' });
    await stage.locator('#id2').waitFor({ state: 'hidden' });
    // Impress completes this slide's transition before accepting the next key.
    await stage.locator('svg').first().evaluate(() => new Promise(resolve => setTimeout(resolve, 1100)));
    await page.keyboard.press('ArrowRight');
    await stage.locator('#id2').waitFor({ state: 'visible' });
    await frame.getByRole('button', { name: 'End show' }).click();
    await frame.locator('#slide-player').waitFor({ state: 'hidden' });
    await button('Back to files').click();

    await navigate('Docs');
    await button('Operating plan').click();
    await ready();
    await require('./writer-appearance.cjs').checkWriterPage(frame.locator('#qtcanvas'));
    await require('./writer-appearance.cjs').checkPropertiesTooltip(frame);
    await frame.locator('canvas').focus();
    await page.keyboard.press('Control+End');
    await page.keyboard.type(' Document edit');
    await page.keyboard.press('Control+a');
    await frame.getByRole('combobox',{name:'Font family'}).selectOption('Courier New');
    await frame.getByRole('combobox',{name:'Font size'}).selectOption('24');
    await frame.getByLabel('Text color',{exact:true}).fill('#3ca9be');
    await save();
    assert.match((await storedFile('Operating plan')).officeExcerpt, /Document edit/);
    assert.equal((await download('doc')).subarray(0,8).toString('hex'), 'd0cf11e0a1b11ae1');
    const rtf=(await download('rtf')).toString();
    assert.match(rtf.slice(0,10),/rtf1/);
    assert.match(rtf,/Courier New/);
    assert.ok(rtf.includes('\\fs48') && rtf.includes('\\red60\\green169\\blue190'));
    await button('Back to files').click();

    await navigate('Drawings');
    await button('New drawing').click();
    await ready();
    await save();
    const drawing = await download('odg');
    assert.match(drawing.subarray(0, 96).toString(), /opendocument.graphics/);
    await button('Back to files').click();
    await page.evaluate(() => {
      const legacy = create('Drawing', 'Legacy line work', [
        [[10,20],[40,80],[70,30]], { points: [[20,60],[90,80],[100,10]], width: 5 }
      ]);
      save([...files,legacy]);
    });
    await navigate('Drawings');
    await button('Legacy line work').click();
    await ready();
    const layers=frame.getByRole('navigation',{name:'Drawing layers'});
    for (const name of ['Controls','Layout']) {
      await layers.getByRole('button',{name,exact:true}).click();
      await layers.locator('[aria-pressed="true"]').filter({hasText:name}).waitFor();
    }
    await save();
    const svg = (await download('svg')).toString();
    assert.equal((svg.match(/class="com.sun.star.drawing.PolyLineShape"/g) || []).length, 2);
    const png = await download('png');
    assert.equal(png.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
    assert.equal(png.readUInt32BE(16),1920);
    const jpeg = await download('jpg');
    assert.equal(jpeg.subarray(0,3).toString('hex'),'ffd8ff');

    await tab('Draw').click();
    await frame.getByRole('button',{name:'Insert Rectangle',exact:true}).click();
    await frame.locator('canvas[aria-busy="false"]').waitFor();
    const bounds = await canvas.boundingBox();
    await page.mouse.move(bounds.x + bounds.width*0.46,bounds.y + bounds.height*0.50);
    await page.mouse.down();
    await page.mouse.move(bounds.x + bounds.width*0.55,bounds.y + bounds.height*0.59,{steps:12});
    await page.mouse.up();
    await tab('Arrange').click();
    await frame.getByRole('button',{name:'Send to Back',exact:true}).click();
    await save();
    const arranged = (await download('svg')).toString();
    assert.match(arranged,/com.sun.star.drawing.RectangleShape/);
    assert.ok(arranged.indexOf('com.sun.star.drawing.RectangleShape') < arranged.indexOf('com.sun.star.drawing.PolyLineShape'));

    await button('Back to files').click();await button('Actions for Legacy line work').click();
    await page.locator('#file-menu').getByRole('button',{name:'Version history'}).click();
    await copyVersion(history.last(),'Original line work');
    await button('Original line work').click();await ready();
    const originalDrawing=(await download('svg')).toString();
    assert.equal((originalDrawing.match(/class="com.sun.star.drawing.PolyLineShape"/g) || []).length,2);
    assert.doesNotMatch(originalDrawing,/com.sun.star.drawing.RectangleShape/);
    await button('Back to files').click();
    const vectorPick = page.waitForEvent('filechooser');
    await button('Import diagram').click();
    await (await vectorPick).setFiles({name:'Office artwork.svg',mimeType:'image/svg+xml',buffer:Buffer.from(
      '<svg xmlns="http://www.w3.org/2000/svg" width="320" height="160"><rect x="10" y="10" width="140" height="70" fill="#a02280"/></svg>')});
    await ready();
    await page.waitForFunction(() => JSON.parse(localStorage.getItem('synchronous.files')).some(item => item.name === 'Office artwork' && item.officeBlob));
    assert.equal((await storedFile('Office artwork')).officeExtension,'odg');
    const reviewPreview = await page.evaluate(async () => {
      const item=await publishedFile(files.find(f=>f.name==='Office artwork'));
      return {format:item.ext,preview:item.image?.slice(0,11)};
    });
    assert.deepEqual(reviewPreview,{format:'odg',preview:'iVBORw0KGgo'});
    assert.equal((await download('png')).readUInt32BE(16),1920);
    await button('Back to files').click();
    const visio = await page.evaluate(async () => {
      const ns = 'http://schemas.microsoft.com/office/visio/2012/main';
      const rel = 'http://schemas.microsoft.com/visio/2010/relationships/';
      const links = (t,id,path) => '<Relationships xmlns="' + packageBase + '/relationships"><Relationship Id="' + id + '" Type="' + rel + t + '" Target="' + path + '"/></Relationships>';
      const parts = {
        '[Content_Types].xml':'<Types xmlns="' + packageBase + '/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          ['document','pages/pages','pages/page1'].map((path,i) => '<Override PartName="/visio/' + path + '.xml" ContentType="application/vnd.ms-visio.' + ['drawing.main','pages','page'][i] + '+xml"/>').join('') + '</Types>',
        '_rels/.rels':links('document','r1','visio/document.xml'),
        'visio/document.xml':'<VisioDocument xmlns="' + ns + '"><DocumentSettings/></VisioDocument>',
        'visio/_rels/document.xml.rels':links('pages','r1','pages/pages.xml'),
        'visio/pages/pages.xml':'<Pages xmlns="' + ns + '" xmlns:r="' + officeRelationships + '"><Page ID="0" NameU="Page-1" Name="Page-1"><PageSheet><Cell N="PageWidth" V="8"/><Cell N="PageHeight" V="5"/></PageSheet><Rel r:id="r1"/></Page></Pages>',
        'visio/pages/_rels/pages.xml.rels':links('page','r1','page1.xml'),
        'visio/pages/page1.xml':'<PageContents xmlns="' + ns + '"><Shapes><Shape ID="1" Type="Shape"><Cell N="PinX" V="2"/><Cell N="PinY" V="2"/><Cell N="Width" V="3"/><Cell N="Height" V="1"/><Text>Visio pilot</Text></Shape></Shapes></PageContents>'
      };
      return Array.from(new Uint8Array(await zipOffice(parts).arrayBuffer()));
    });
    const visioPick = page.waitForEvent('filechooser');
    await button('Import diagram').click();
    await (await visioPick).setFiles({name:'Test diagram.vsdx',mimeType:'application/octet-stream',buffer:Buffer.from(visio)});
    await ready();
    await page.waitForFunction(() => JSON.parse(localStorage.getItem('synchronous.files')).some(item => item.name === 'Test diagram' && item.officeBlob));
    assert.match((await download('svg')).toString(),/Visio pilot/);

    assert.deepEqual(errors, []);
    console.log('Writer, Calc, Impress and Draw passed editing, persistence and file-format checks.');
  } finally { await page.close(); }
}

(async () => {
  const { createWorkspaceHandler } = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({ apiKey: '', models: [] }));
  await new Promise((resolve, reject) => server.once('error', reject).listen(0, '127.0.0.1', resolve));
  let browser;
  try {
    browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || undefined });
    await verifyEditors(browser, 'http://127.0.0.1:' + server.address().port);
  } finally {
    if (browser) await browser.close();
    server.close();
  }
})().catch(error => { console.error(error); process.exitCode = 1; });
