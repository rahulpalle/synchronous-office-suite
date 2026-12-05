const assert = require('node:assert/strict');
const {PNG} = require('playwright-core/lib/utilsBundle');

// Qt creates a native window before painting its children. Wait for actual
// foreground pixels to check the dialog, not the blank, newly allocated window.
async function checkNativeDialog(canvas) {
  const deadline = Date.now() + 8000;
  do {
    const image = PNG.sync.read(await canvas.screenshot({scale:'css'}));
    let face = 0, text = 0;
    for (let dy = -60; dy < 60; dy++) for (let dx = -90; dx < 90; dx++) {
      const y = Math.floor(image.height / 2) + dy;
      const x = Math.floor(image.width / 2) + dx;
      const i = (y * image.width + x) * 4;
      if ([16,22].includes(image.data[i]) && image.data[i + 1]===image.data[i]) face++;
      if (image.data[i] > 220 && image.data[i + 1] > 220) text++;
    }
    if (face > 4000 && text > 40 && text < 3000) return;
    await new Promise(resolve => setTimeout(resolve,150));
  } while (Date.now() < deadline);
  assert.fail('Expected a painted native dialog with a dark face and light text.');
}
module.exports = {checkNativeDialog};
