// ZetaOffice 24.2 ships Qt 5 for WebAssembly. Its platform theme constructs
// the system palette in qt_fusionPalette() and exposes no OS palette setting.
// Apply the workspace colors to that initializer at install time. The digest
// binds these role offsets to this exact function in the pinned distribution.
import { createHash } from 'node:crypto';
import { brotliCompressSync, brotliDecompressSync, constants } from 'node:zlib';
import { includeCalcAddins } from './build-calc-addins.mjs';

export function buildNativePalette(source) {
  const wasm = brotliDecompressSync(source);
  const palette = wasm.subarray(97527715, 97527715 + 1257);
  if (createHash('sha256').update(palette).digest('hex') !== '46fd0c32539f65af87307b121ad0f43473499acd910918126b6c35e4ec4a5cf0') {
    throw Error('The native Qt palette has changed. Review the editor colors before installing this engine.');
  }

  // The compiler packs the 16-bit QColor channels and alpha in an i64.const.
  // Preserve each signed LEB operand's width, so all section sizes stay intact.
  function gray(bytes, offset, shade) {
    const channel = BigInt(shade * 257);
    let rgba = BigInt.asIntN(64, channel << 48n | channel << 32n | channel << 16n | 65535n);
    let i = offset + 1;
    while (bytes[i] & 128) {
      bytes[i++] = Number(rgba & 127n) | 128;
      rgba >>= 7n;
    }
    if (rgba < -64n || rgba > 63n) throw Error('Color exceeds native palette slot');
    bytes[i] = Number(rgba & 127n);
  }
  gray(palette, 23, 0x16);    // Window and button face
  gray(palette, 178, 0x34);   // Disabled border
  gray(palette, 252, 0x98);   // Disabled text
  gray(palette, 928, 0x39);   // Active highlight and title bar
  gray(palette, 1036, 0x39);  // Inactive highlight
  gray(palette, 1146, 0x2e);  // Disabled highlight
  palette[109] = 2;  // Editable field base, Qt::black
  palette[222] = 3;  // Text, Qt::white
  palette[346] = 3;  // Window and button text, Qt::white

  // QPalette::setColorGroup installs separate tooltip roles even when the
  // rest of the palette is dark. Newly created windows read these defaults.
  const group = wasm.subarray(97522354, 97522354 + 1079);
  if (createHash('sha256').update(group).digest('hex') !== '51a5620598cc2f43daae1b44495ebd75ab88ddc01baf76eb83417e664ddc7cea')
    throw Error('Review the native tooltip palette for this engine release.');
  gray(group, 612, 0x24);
  group[636] = 0x7f; // i64.const -1: white tooltip text channels

  // Qt WASM loads its UI fonts from a short list of resources, separate from
  // the office document font database. Register the workspace font in the
  // previous UI-family slot and select it in QWasmFontDatabase::defaultFont.
  // Preserve both DejaVu fallbacks and the document font collection.
  function replaceString(offset, original, replacement, encoding) {
    const expected = Buffer.from(original, encoding);
    const value = Buffer.from(replacement, encoding);
    const slot = wasm.subarray(offset, offset + expected.length);
    if (!slot.equals(expected) || value.length > slot.length)
      throw Error('Review the native UI font resources for this engine release.');
    slot.fill(0);
    value.copy(slot);
  }
  const family = 'Instrument Sans';
  replaceString(161630828, ':/fonts/Vera.ttf', '/ui/typeface.ttf', 'utf16le');
  replaceString(161630944, 'Bitstream Vera Sans', family, 'utf16le');
  wasm.writeInt32LE(family.length, 161630944 - 12); // QStringData::size
  replaceString(103831019, 'Bitstream Vera Sans', family, 'ascii');
  const defaultFont = wasm.subarray(102700239, 102700239 + 103);
  if (createHash('sha256').update(defaultFont).digest('hex') !== '22debbf936943ac88691fa4e54a7f3febf92e2feb076e85749877672f5c943fe')
    throw Error('Review the native UI font initializer for this engine release.');
  defaultFont[17] = family.length; // QString::fromLatin1 length
  defaultFont[33] = 10; // QFont point size (about 13 CSS pixels)
  // Writer (SwPostItMgr) and Draw/Impress (AnnotationManagerImpl) each keep
  // three nine-author tables: card fill, light fill and anchor/metadata ink.
  // The separate tracked-changes author table is outside these two ranges.
  for (const offset of [111082845, 111291974]) {
    const comments = wasm.subarray(offset, offset + 132);
    if (createHash('sha256').update(comments).digest('hex') !== 'd4b5c2285910fa94afce4aeb08f5a94945f6ae6548b98cc0751d3c2b3bd62a42') {
      throw Error('Review the native annotation theme for this engine release.');
    }
    for (let author = 0; author < 9; author++) {
      comments.writeUInt32LE(0x292929, author * 4);
      comments.writeUInt32LE(0x353535, 48 + author * 4);
      comments.writeUInt32LE(0xcacaca, 96 + author * 4);
    }
  }
  return brotliCompressSync(includeCalcAddins(wasm), {params:{[constants.BROTLI_PARAM_QUALITY]:5}});
}
