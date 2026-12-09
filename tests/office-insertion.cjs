const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {spawnSync} = require('node:child_process');
const {chromium} = require('playwright');
const {PNG} = require('playwright-core/lib/utilsBundle');

function savedXml(buffer) {
  const inspected=spawnSync('python3',['-c',`import io,sys,zipfile
z=zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read()))
for n in z.namelist():
 if n.endswith('.xml'):
  print(z.read(n).decode('utf8'))`],{input:buffer,encoding:'utf8'});
  assert.equal(inspected.status,0,inspected.stderr);
  return inspected.stdout;
}

async function downloadWorkbook(page, extension) {
  await page.getByLabel('Export format',{exact:true}).selectOption(extension);
  const result=page.waitForEvent('download');
  await page.getByRole('button',{name:'Export',exact:true}).click();
  const stream=await (await result).createReadStream();
  const chunks=[];
  for await (const chunk of stream) chunks.push(chunk);
  return Buffer.concat(chunks);
}

async function verifyOdsConversion(page, frame) {
  const ods=await downloadWorkbook(page,'ods');
  await page.getByRole('button',{name:'Back to files'}).click();
  const chooser=page.waitForEvent('filechooser');
  await page.getByRole('button',{name:'Import XLSX'}).click();
  await (await chooser).setFiles({name:'Native math.ods',mimeType:'application/vnd.oasis.opendocument.spreadsheet',buffer:ods});
  const insert=frame.getByRole('tab',{name:'Insert',exact:true});
  await insert.waitFor({timeout:90000});
  await insert.click();
  await frame.getByRole('button',{name:'Equation',exact:true}).click();
  const dialog=frame.getByRole('dialog',{name:'Insert equation'});
  await dialog.getByRole('textbox').fill('sqrt {y}');
  await dialog.getByRole('button',{name:'Insert',exact:true}).click();
  await dialog.waitFor({state:'hidden'});
  const excel=savedXml(await downloadWorkbook(page,'xlsx'));
  assert.ok(excel.includes('StarMath: sqrt {y}'),'ODS equation missing from exported XLSX');
  const original=savedXml(await downloadWorkbook(page,'ods'));
  assert.ok(original.includes('sqrt {y}') && /<math:math|<math xmlns=/.test(original),'The ODS should retain its native formula object');
}

async function checkWriterComment(canvas) {
  const deadline = Date.now() + 8000;
  do {
    const image = PNG.sync.read(await canvas.screenshot({scale:'css'}));
    let ink = 0, face = 0, yellow = 0, grayGutter = 0;
    // Look within the card itself, excluding the document's body text.
    for (let y = 0; y < image.height; y++) {
      let start = -1;
      for (let x = Math.floor(image.width * .45); x < image.width; x++) {
        const i = (y * image.width + x) * 4;
        const r=image.data[i],g=image.data[i+1],b=image.data[i+2];
        if (r >= 245 && g >= 235 && b < 200) yellow++;
        if (r===g && g===b && r>=65 && r<=150) grayGutter++;
        if (r === g && g === b && r >= 41 && r <= 53) {
          face++;
          if (start < 0) start = x;
        } else if (start >= 0 && x - start < 240 && r > 190 && g > 190 && b > 190) ink++;
        else if (r < 25) start = -1;
      }
    }
    if (face > 1500 && ink > 20 && yellow < 120 && grayGutter < image.height*14) {
      if(process.env.OFFICE_QA_ARTIFACTS) await canvas.screenshot({path:require('node:path').join(process.env.OFFICE_QA_ARTIFACTS,'writer-comment.png')});
      return;
    }
    await new Promise(r=>setTimeout(r,120));
  } while (Date.now()<deadline);
  if(process.env.OFFICE_QA_ARTIFACTS) await canvas.screenshot({path:require('node:path').join(process.env.OFFICE_QA_ARTIFACTS,'writer-comment.png')});
  throw Error('Expected a dark comment card with light text and a dark surrounding margin.');
}

async function run() {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const cases = [['Docs','Operating plan'],['Sheets','New sheet'],['Slides','Weekly review'],['Drawings','Workflow map']];
    const errors = [];
    for (const [section,entry] of cases) {
      if (process.env.OFFICE_QA_SECTION && section!==process.env.OFFICE_QA_SECTION) continue;
      const page = await browser.newPage({colorScheme:'light',viewport:{width:1440,height:900}});
      const frame = page.frameLocator('.office-frame');
      const button = name => frame.getByRole('button',{name,exact:true});
      page.on('console',m=>{if(m.text().startsWith('Office insertion'))console.error(section,m.text());});
      try {
        await page.goto(process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port);
        await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
        await page.getByRole('button',{name:entry,exact:true}).click();
        const tab = name => frame.getByRole('tab',{name,exact:true});
        await tab('Insert').waitFor({timeout:90000});
        await tab('Insert').click();
        for (const [tool,choice] of [['Symbol','Omega'],['Equation','Fraction']]) {
          await button(tool).click();
          const dialog=frame.getByRole('dialog',{name:'Insert '+tool.toLowerCase()});
          assert.equal(await dialog.evaluate(el=>getComputedStyle(el).backgroundColor),'rgb(21, 21, 21)');
          if(tool==='Equation'){
            await dialog.getByLabel('Equation notation').selectOption('latex');
            await dialog.getByRole('textbox').fill('\\frac{');
            await dialog.getByRole('button',{name:'Insert',exact:true}).click();
            await dialog.getByText('Check the LaTeX equation.').waitFor();
          }
          await dialog.getByRole('button',{name:choice,exact:true}).click();
          if(tool==='Equation')assert.equal(await dialog.getByRole('textbox').inputValue(),'\\frac{a}{b}');
          await dialog.getByRole('button',{name:'Insert',exact:true}).click();
          await dialog.waitFor({state:'hidden',timeout:8000});
        }
        if (section!=='Docs') {
          await button('Equation').click();
          const edit = frame.getByRole('dialog',{name:'Edit equation'});
          assert.match(await edit.getByRole('textbox').inputValue(),/frac[\s{}]*a[\s{}]*b|a[\s{}]*over[\s{}]*b/);
          await edit.getByRole('textbox').fill('{a} over {c}');
          await edit.getByRole('button',{name:'Update'}).click();
          await edit.waitFor({state:'hidden',timeout:8000});
          if(section==='Sheets'){
            const address=frame.getByRole('textbox',{name:'Cell address'});
            await address.fill('B2');await address.press('Enter');
          }
        }
        {
          await tab('Insert').click();
          await frame.locator('canvas').focus();
          if(section==='Docs')await page.keyboard.press('Control+End');
          await button('Insert Comment').click();
          const dialog = frame.getByRole('dialog',{name:'Add comment'});
          await dialog.getByLabel('Comment text').fill('Review the fraction');
          await dialog.getByRole('button',{name:'Add comment',exact:true}).click();
          await dialog.waitFor({state:'hidden',timeout:8000});
          if(section==='Docs')await checkWriterComment(frame.locator('canvas'));
          await page.keyboard.press('Escape');
        }
        await page.getByRole('button',{name:'Save',exact:true}).click();
        await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
        const saved = await page.evaluate(async()=>{
          const record=files.filter(f=>f.officeBlob).sort((a,b)=>b.officeSavedAt-a.officeSavedAt)[0];
          return {name:record.name,bytes:Array.from(new Uint8Array(await (await savedOfficeBlob(record)).arrayBuffer()))};
        });
        if (process.env.OFFICE_QA_ARTIFACTS) require('node:fs').writeFileSync(require('node:path').join(process.env.OFFICE_QA_ARTIFACTS, section+'.zip'),Buffer.from(saved.bytes));
        const xml=savedXml(Buffer.from(saved.bytes));
        assert.ok(xml.includes('Ω'),'Symbol missing from saved '+section);
        assert.ok(xml.includes('Review the fraction'),'Comment missing from saved '+section);
        if (section==='Docs' || section==='Slides') assert.match(xml,/<m:f[ >]/,'Expected an editable Office fraction');
        if (section==='Sheets') {
          assert.match(xml,/<comment\b[^>]*\bref="B2"/,'The comment should attach to the cell selected after editing an equation');
          assert.ok(xml.includes('StarMath: {a} over {c}') && xml.includes('<xdr:pic>'),'Missing Excel equation rendering or source');
          const extracted=spawnSync('python3',['-c',`import io,sys,zipfile
z=zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read()))
sys.stdout.buffer.write(z.read(next(n for n in z.namelist() if n.startswith('xl/media/') and n.endswith('.png'))))`],{input:Buffer.from(saved.bytes)});
          assert.equal(extracted.status,0,extracted.stderr.toString());
          const {data}=PNG.sync.read(extracted.stdout);
          let ink=0,backing=0;
          for(let i=0;i<data.length;i+=4) {
            if(data[i+3]===255 && data[i]>180) ink++;
            if(data[i+3]===255 && data[i]<65) backing++;
          }
          assert.ok(ink>10 && backing>50,'The saved Excel equation needs legible ink on a dark background');
        } else assert.ok(/m:oMath|<math:math|<m:f>|<mml:math|<math xmlns=/.test(xml),'Equation missing from saved '+section);
        await page.getByRole('button',{name:'Back to files',exact:true}).click();
        await page.getByRole('button',{name:saved.name,exact:true}).click();
        await tab('Insert').waitFor({timeout:90000});
        if (section==='Sheets') await verifyOdsConversion(page,frame);
        if (section==='Docs') {
          await checkWriterComment(frame.locator('canvas'));
          await page.setViewportSize({width:390,height:760});
          await tab('Insert').click();
          await button('Symbol').click();
          const chooser=frame.getByRole('dialog',{name:'Insert symbol'});
          const fits=await chooser.evaluate(el=>el.getBoundingClientRect().width<=innerWidth && el.scrollWidth===el.clientWidth);
          assert.ok(fits,'Symbol chooser must fit a narrow editor');
          await chooser.getByRole('button',{name:'More symbols…'}).click();
          await chooser.getByRole('combobox',{name:'Character group'}).selectOption({label:'Math operators'});
          await chooser.getByRole('button',{name:'Next',exact:true}).click();
          await chooser.getByRole('button',{name:'Previous',exact:true}).click();
          await chooser.getByRole('button',{name:'∫ U+222B',exact:true}).click();
          assert.equal(await chooser.getByRole('textbox').inputValue(),'∫');
          await chooser.getByRole('button',{name:'Insert',exact:true}).click();
          await chooser.waitFor({state:'hidden'});
        }
        console.log(section+' saved and reopened');
      } catch(error) {console.error(section,error.message);errors.push(section+' '+error.message);}
      finally {await page.close();}
    }
    assert.deepEqual(errors,[]);
  } finally {await browser?.close();server.close();}
}
run().catch(error=>{console.error(error);process.exitCode=1;});
