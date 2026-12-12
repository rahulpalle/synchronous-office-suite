// Verify upstream assets before building the native palette and ribbon for this release.
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { createWriteStream } from 'node:fs';
import { get } from 'node:https';
import { pipeline } from 'node:stream/promises';
import { spawnSync } from 'node:child_process';
import { brotliDecompressSync } from 'node:zlib';
import workspaceIcons from '../workspace-icons.js';
import { buildNativePalette } from './build-native-palette.mjs';
import { fileURLToPath } from 'node:url';

const hashes = {
  'soffice.js': '5143e5354f470b87f86ba272bcfef857bd13e6f07b59666e48a7ccb89643cd77',
  'soffice.wasm': 'a11808aaba3c9a4412a865bde645247fd9d0b262b5baa0680a9fced29a8656e4',
  'soffice.data': '9d3c1cf3c904ce570905052ba6844f3383fde93ad1267b65a3ae4b236db2fd05',
  'soffice.data.js.metadata': '5d9d909d0b9b38443c0f19704032d0fc12d654f6c9c24c2c3b237739c4848ae3'
};
const dir = new URL('./runtime/', import.meta.url);
await mkdir(dir, { recursive: true });
async function digest(url) {
  return createHash('sha256').update(await readFile(url)).digest('hex');
}
for (const [name, expected] of Object.entries(hashes)) {
  const target = new URL(name, dir);
  if (await digest(target).catch(() => '') === expected) continue;
  const temporary = new URL(name + '.' + randomUUID(), dir);
  try {
    const source = await new Promise((resolve, reject) =>
      get('https://cdn.zetaoffice.net/zetaoffice_latest/' + name, resolve).on('error', reject));
    if (source.statusCode !== 200) {
      source.resume();
      throw Error('Download failed for ' + name + ' (' + source.statusCode + ')');
    }
    await pipeline(source, createWriteStream(temporary));
    if (await digest(temporary) !== expected) throw Error('Unexpected engine release for ' + name);
    await rename(temporary, target);
  } finally {
    await rm(temporary, { force: true });
  }
}
const themed = new URL('soffice.dark.wasm', dir);
const paletteDigest = 'a60a5a36436441e9408abb990274808b92feb8e72c079ef647b96beb3867ba11';
const decodedDigest = bytes => createHash('sha256').update(brotliDecompressSync(bytes)).digest('hex');
if (await readFile(themed).then(decodedDigest).catch(() => '') !== paletteDigest) {
  const built = buildNativePalette(await readFile(new URL('soffice.wasm', dir)));
  if (decodedDigest(built) !== paletteDigest) throw Error('Unexpected native palette build.');
  const temp = new URL('soffice.dark.' + randomUUID() + '.wasm', dir);
  try {
    await writeFile(temp, built);
    await rename(temp, themed);
  } finally { await rm(temp, { force:true }); }
}
const catalog = spawnSync('python3', [fileURLToPath(new URL('./build-ribbon.py', import.meta.url)), JSON.stringify(workspaceIcons)], {
  input: brotliDecompressSync(await readFile(new URL('soffice.data', dir))),
  stdio: ['pipe', 'inherit', 'inherit']
});
if (catalog.error || catalog.status !== 0) throw catalog.error || Error('Could not build the command catalog.');
console.log('Office engine installed and verified.');
