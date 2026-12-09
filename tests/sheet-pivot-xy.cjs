// Exercise the native chart wizard with a PivotTable authored in Synchronous.
// The four row labels are deliberately nonuniform so an ordinal X axis fails.
const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { chromium } = require('playwright');

async function run() {
  let browser, server;
  try {
    let url = process.env.SYNCHRONOUS_URL;
    if (!url) {
      const { createWorkspaceHandler } = await import('../server.mjs');
      server = createServer(createWorkspaceHandler({}));
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      url = 'http://127.0.0.1:' + server.address().port;
    }
    browser = await chromium.launch({executablePath: process.env.CHROME_PATH || undefined});
    const page = await browser.newPage({viewport: {width: 1720, height: 1080}});
    page.setDefaultTimeout(90000);
    await page.goto(url);
    await page.locator('#new').click();
    const chooser = page.waitForEvent('filechooser');
    await page.getByRole('button', {name: 'Import Office file', exact: true}).click();
    await (await chooser).setFiles(path.join(__dirname, 'fixtures', 'market-pivot.xlsx'));
    const editor = page.frameLocator('.office-frame');
    await editor.locator('#commands[aria-busy="false"]').waitFor();
    const sheets = editor.getByRole('navigation', {name: 'Worksheets'});
    const select = async (sheet, cell, expected) => {
      await sheets.getByRole('button', {name: sheet, exact: true}).click();
      const address = editor.getByLabel('Cell address');
      await address.fill(cell);
      await address.press('Enter');
      await page.waitForFunction(([a, v]) => {
        const doc = document.querySelector('.office-frame').contentDocument;
        return doc.querySelector('#cell-address').dataset.selection === a && doc.querySelector('#cell-expression').value === v;
      }, [cell, expected]);
    };
    await select('Market pivot', 'B3', '125');
    await editor.getByRole('tab', {name: 'Insert', exact: true}).click();
    await editor.getByRole('button', {name: 'Insert Chart', exact: true}).click();
    // The bundled Qt dialog paints its picker and Finish button on a canvas.
    await editor.locator('#qtcanvas[aria-label*="Chart Wizard" i]').waitFor();
    await page.mouse.click(706, 608);  // Bubble
    await page.mouse.click(1130, 791); // Finish
    await editor.locator('#qtcanvas[aria-label="Office editing canvas"]').waitFor();
    await page.keyboard.press('Escape');
    await select('Sheet1', 'B2', '125');
    const formula = editor.getByLabel('Cell value or formula');
    await formula.fill('175');
    await formula.press('Enter');
    await select('Market pivot', 'B3', '125');
    await editor.getByRole('tab', {name: 'Data', exact: true}).click();
    await editor.getByRole('button', {name: 'Refresh Pivot Table', exact: true}).click();
    await select('Market pivot', 'B3', '175');

    await page.getByLabel('Export format', {exact: true}).selectOption('xlsx');
    const download = page.waitForEvent('download');
    await page.getByRole('button', {name: 'Export', exact: true}).click();
    const bytes = await readFile(await (await download).path());
    const outcome = await page.evaluate(async data => {
      const {CFB} = await chartLibrary('workbook');
      const zip = CFB.read(Uint8Array.from(data), {type:'array'});
      const xml = name => new DOMParser().parseFromString(new TextDecoder().decode(CFB.find(zip, '/xl/'+name).content),'application/xml');
      const chart = xml('charts/chart1.xml');
      const series = chart.querySelectorAll('bubbleChart > ser');
      const numbers = role => Array.from(series[0]?.querySelectorAll(role+' > numRef > numCache > pt > v') || [], n => Number(n.textContent));
      return {
        count: series.length, x: numbers('xVal'), y: numbers('yVal'), size: numbers('bubbleSize'),
        xRange: series[0]?.querySelector('xVal > numRef > f')?.textContent,
        pivot: chart.getElementsByTagNameNS('urn:synchronous:spreadsheet:pivot-chart:1','pivot')[0]?.getAttribute('name'),
        left: Number(xml('drawings/drawing1.xml').querySelector('from > col')?.textContent)
      };
    }, Array.from(bytes));
    assert.equal(outcome.count, 1);
    assert.equal(outcome.pivot, 'DataPilot1');
    assert.equal(outcome.xRange, "'Market pivot'!$A$3:$A$6");
    assert.deepEqual(outcome.x, [1, 2, 4, 8]);
    assert.deepEqual(outcome.y, [175, 160, 110, 145]);
    assert.deepEqual(outcome.size, [80, 100, 70, 95]);
    assert.ok(outcome.left >= 4, 'The chart covers the pivot result');
    console.log('Passed: native Bubble chart, numeric X, paired measures, refresh and range-linked XLSX export.');
  } finally {
    await browser?.close();
    server?.close();
  }
}
run().catch(error => {console.error(error); process.exitCode = 1;});
