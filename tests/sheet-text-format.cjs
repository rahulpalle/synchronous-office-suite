// Exercise the formatting strip that Calc opens for a drawn text box, then inspect the saved workbook.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
  const page=await browser.newPage({viewport:{width:1280,height:800}});
  const base=process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port;
  try{
    await page.goto(base+'/#sheets');
    await page.getByRole('button',{name:'Weekly metrics',exact:true}).first().click();
    const frame=page.frameLocator('.office-frame');
    const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
    const button=name=>frame.getByRole('button',{name,exact:true});
    const canvas=frame.locator('#qtcanvas');
    await ready();
    const address=frame.getByLabel('Cell address',{exact:true});
    await address.fill('G2');await address.press('Enter');
    await frame.getByLabel('Cell fill',{exact:true}).fill('#178b62');
    await button('Cell fill options').click();await button('No fill').click();
    await address.fill('G3');await address.press('Enter');
    await frame.getByLabel('Cell fill',{exact:true}).fill('#dc8543');
    await frame.getByRole('tab',{name:'Insert',exact:true}).click();await ready();
    await button('Insert Text Box').click();
    await frame.locator('[role=tab][aria-selected=true]').filter({hasText:'Text format'}).waitFor({timeout:10000});
    await ready();await frame.locator('#qtcanvas[aria-busy=false]').waitFor();
    const box=await canvas.boundingBox(),x=box.x+210,y=box.y+110;
    await page.mouse.move(x,y);await page.mouse.down();await page.mouse.move(x+300,y+70,{steps:10});await page.mouse.up();
    await page.keyboard.type('Ribbon color check',{delay:15});
    // Re-enter the existing text object as a user would when formatting an inserted box.
    await canvas.press('Escape');
    await page.mouse.dblclick(x+25,y+12);
    await frame.locator('#commands [data-command=".uno:SelectAll"]').click();
    await frame.getByLabel('Font family',{exact:true}).selectOption('Rubik');
    await frame.getByLabel('Font size',{exact:true}).selectOption('24');
    await frame.getByLabel('Text color',{exact:true}).fill('#3568ab');
    await button('Highlight color options').click();await button('Yellow').click();
    await frame.locator('#commands [data-command=".uno:Bold"]').click();
    await frame.locator('#commands [data-command=".uno:Bold"][aria-pressed=true]').waitFor();
    await page.mouse.click(x+320,y+110);
    await page.getByRole('button',{name:'Save',exact:true}).click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved' && document.querySelector('.native-file-actions [aria-label=Save]')?.disabled===false);
    const readSaved=()=>page.evaluate(async()=>{
      const item=files.find(f=>f.name==='Weekly metrics' && f.officeBlob);
      const zip=await readOfficeArchive(await savedOfficeBlob(item));
      async function xml(name){return new DOMParser().parseFromString(await (await zip.read(name,2000000)).text(),'application/xml');}
      const drawings=zip.names.filter(n=>/^xl\/drawings\/drawing\d+\.xml$/.test(n));
      const shapes=await Promise.all(drawings.map(xml));
      const runs=shapes.flatMap(doc=>[...doc.getElementsByTagNameNS('*','r')].map(r=>r.outerHTML));
      const styles=await xml('xl/styles.xml'),sheet=await xml('xl/worksheets/sheet1.xml');
      const fill=ref=>{
        const cell=sheet.querySelector('c[r="'+ref+'"]');
        const style=styles.querySelector('cellXfs').children[Number(cell?.getAttribute('s') || 0)];
        if(!style)return null;
        const fill=styles.querySelector('fills').children[Number(style.getAttribute('fillId') || 0)];
        return fill?.querySelector('patternFill')?.outerHTML;
      };
      return {runs,cleared:fill('G2'),colored:fill('G3')};
    });
    const output=await readSaved();
    assert.match(output.cleared,/patternType="none"/);
    assert.match(output.colored,/DC8543/i);
    const run=output.runs.find(r=>r.includes('Ribbon color check'));
    assert.ok(run,'The saved text box contains the typed text');
    assert.match(run,/3568ab/i);assert.match(run,/Rubik/);assert.match(run,/sz="2400"/);assert.match(run,/b="1"/);
    assert.match(run,/ffdc62/i);
    await page.getByRole('button',{name:'Back to files',exact:true}).click();
    await page.getByRole('button',{name:'Weekly metrics',exact:true}).first().click();
    await ready();
    await address.fill('G4');await address.press('Enter');
    await frame.getByLabel('Cell fill',{exact:true}).fill('#447744');
    await page.getByRole('button',{name:'Save',exact:true}).click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved' && document.querySelector('.native-file-actions [aria-label=Save]')?.disabled===false);
    const reopened=await readSaved();
    assert.match(reopened.runs.find(r=>r.includes('Ribbon color check')) || '',/ffdc62/i,'Highlight survives reopening and resaving');
    console.log('PASS contextual ribbon, font, size, bold, text color, highlight, cell fill and clear fill in saved XLSX');
  }finally{await browser.close();server.closeAllConnections();server.close();}
})().catch(e=>{console.error(e.message);process.exitCode=1;});
