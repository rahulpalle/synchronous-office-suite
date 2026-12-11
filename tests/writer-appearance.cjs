const assert = require('node:assert/strict');
const { PNG } = require('playwright-core/lib/utilsBundle');

// Check the painted page itself. The canvas element's CSS is the same on
// both sides of the page and cannot tell us whether the paper is visible.
async function checkWriterPage(canvas) {
  const deadline = Date.now() + 10000;
  do {
    const image = PNG.sync.read(await canvas.screenshot({scale:'css'}));
    const row = Math.floor(image.height * 0.6) * image.width * 4;
    const shade = (x,value) => {
      const i=row+x*4;
      return image.data[i]===value && image.data[i+1]===value && image.data[i+2]===value;
    };
    const mid = Math.floor(image.width / 2);
    let left = mid, right = mid;
    while (left > 0 && shade(left - 1,32)) left--;
    while (right < image.width - 1 && shade(right + 1,32)) right++;
    const hasEdge = x => [0,1,2,3,4,5].some(d => image.data[row+(x < mid ? x-d : x+d)*4] >= 48);
    if (shade(mid,32) && right - left > 700 && left > 60 &&
        Math.abs(left - (image.width - right)) < 32 &&
        shade(left - 10,0) && shade(right + 10,0) &&
        hasEdge(left - 1) && hasEdge(right + 1)) return;
    await new Promise(resolve => setTimeout(resolve,150));
  } while (Date.now() < deadline);
  assert.fail('Expected a centered charcoal page with a visible edge and black gutters on both sides.');
}

// The Properties deck is painted by Qt inside the canvas. Exercise the
// visible rail and hover its font field, as a CSS-only check misses both.
async function checkPropertiesTooltip(frame) {
  const canvas = frame.locator('#qtcanvas');
  await frame.getByRole('tab', {name:'View', exact:true}).click();
  const sidebar = frame.getByRole('button', {name:'Sidebar', exact:true});
  await sidebar.click();
  const {width} = await canvas.boundingBox();
  // Dispatch returns before Qt paints the rail or expands the deck.
  async function waitForPanelSurface(offset) {
    const end = Date.now() + 6000;
    while (Date.now() < end) {
      const img = PNG.sync.read(await canvas.screenshot({scale:'css'}));
      const i = (3*img.width+img.width-offset)*4;
      if (img.data[i]===22 && img.data[i+1]===22 && img.data[i+2]===22) return;
      await new Promise(resolve=>setTimeout(resolve,100));
    }
    assert.fail('The native Properties sidebar did not appear.');
  }
  await waitForPanelSurface(20);
  await canvas.click({position:{x:width-20, y:44}});
  await waitForPanelSurface(225);
  await canvas.hover({position:{x:width-200, y:135}});
  const deadline = Date.now() + 8000;
  try {
    while (Date.now() < deadline) {
      const image = PNG.sync.read(await canvas.screenshot({scale:'css'}));
      // The tooltip appears just below the pointer, extending left when it
      // reaches the right edge. Count its solid surface and readable text.
      let charcoal = 0, light = 0, yellow = 0;
      for (let y=145; y<181; y++) for (let x=image.width-620; x<image.width-150; x++) {
        const i = (y*image.width+x)*4;
        const [r,g,b] = image.data.subarray(i,i+3);
        if (r===36 && g===36 && b===36) charcoal++;
        if (r>215 && g>215 && b>215) light++;
        if (r>245 && g>245 && b<235) yellow++;
      }
      if (charcoal>400 && light>12 && yellow<20) return;
      await new Promise(resolve=>setTimeout(resolve,120));
    }
    assert.fail('Expected a charcoal Properties tooltip with light text.');
  } finally {
    await sidebar.click();
    await frame.getByRole('tab', {name:'Home', exact:true}).click();
  }
}

module.exports = {checkWriterPage,checkPropertiesTooltip};
