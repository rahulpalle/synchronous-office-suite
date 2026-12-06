import { createHash } from 'node:crypto';

// The pinned engine's wasmbridgegen uses offapi and udkapi. Calc's
// XAnalysis and XPricingFunctions IDLs live in scaddins, outside those inputs.
// See bridges/CustomTarget_gcc3_wasm.mk and scaddins/idl/com/sun/star/sheet/addin
// at upstream revision efaf0670b4d055f838a2849becb10f08aa06a257.
// Their implementations and Wasm function types already ship in the module.
// Supply the missing typed calls at the generated dispatcher's fallback.
// Signature notation is the upstream bridge ABI: result first, i = i32,
// d = f64 and v = void. Strings use a caller-provided result pointer.
const addinTypes = new Map([
  ['diiiii', 84], ['diiii', 91], ['didddi', 264], ['didd', 82], ['didi', 78],
  ['viiidi', 49], ['diidi', 265], ['viiddi', 116], ['didii', 146],
  ['diidiidddi', 199], ['diiiiidiii', 267], ['diiiidii', 268],
  ['diiiiddi', 126], ['diiiiddii', 200], ['dididiii', 201], ['diiiidddii', 202],
  ['diiiiiddi', 203], ['diiiid', 160], ['diiiiiidddii', 204], ['diiiiidddii', 205],
  ['diiiiii', 97], ['didddddddddiiii', 269], ['didddddddiiii', 270],
  ['didddddd', 271], ['diddddddii', 272]
]);

function leb(value, signed = false) {
  const bytes = [];
  while (true) {
    const byte = value & 127;
    value >>>= 7;
    if (value === 0 && (!signed || (byte & 64) === 0)) return [...bytes, byte];
    bytes.push(byte | 128);
  }
}

function typedCall(signature, typeIndex) {
  // Locals in this pinned build's callVirtualFunction. The digest below
  // covers every local assignment and the original success/error branches.
  const target = 1, length = 2, name = 3, args = 10, result = 15;
  const get = local => [0x20, local];
  const constant = value => [0x41, ...leb(value, true)];
  const nextIfDifferent = [0x47, 0x0d, 0]; // i32.ne; br_if to end of block
  const code = [0x02, 0x40, ...get(length), ...constant(signature.length), ...nextIfDifferent];
  const bytes = Buffer.from(signature, 'ascii');
  for (let offset = 0; offset < bytes.length;) {
    const remaining = bytes.length - offset;
    const width = remaining >= 4 ? 4 : remaining >= 2 ? 2 : 1;
    const load = {1: 0x2d, 2: 0x2f, 4: 0x28}[width]; // unaligned unsigned integer load
    code.push(...get(name), load, 0, offset, ...constant(bytes.readUIntLE(offset, width)), ...nextIfDifferent);
    offset += width;
  }
  if (signature[0] === 'd') code.push(...get(result));
  for (const [index, parameter] of [...signature.slice(1)].entries()) {
    // Upstream packs arguments in 8-byte slots, including interface pointers.
    const load = parameter === 'd' ? [0x2b, 3] : [0x28, 2];
    code.push(...get(args), ...load, ...leb(index * 8));
  }
  code.push(...get(target), 0x11, ...leb(typeIndex), 0); // typed call_indirect
  if (signature[0] === 'd') code.push(0x39, 3, 0); // f64.store
  code.push(0x0c, 1, 0x0b); // rejoin the original success path; end block
  return Buffer.from(code);
}

export function includeCalcAddins(wasm) {
  const codeStart = 1002688, codeEnd = 103356819;
  const bodyStart = 76020263, bodyEnd = 76032656;
  const original = wasm.subarray(bodyStart, bodyEnd);
  if (createHash('sha256').update(original).digest('hex') !== '941f25274749cf82600b2bec3331aac5207ea4596cbd4a6973c192cfd739a0ea') {
    throw Error('Review the Calc add-in ABI before upgrading this office engine.');
  }
  const fallback = bodyStart + 9693; // first instruction of the unknown-signature branch
  const extra = Buffer.concat(Array.from(addinTypes, ([signature, index]) => typedCall(signature, index)));
  const bodyLength = Buffer.from(leb(original.length + extra.length));
  const oldBodySize = bodyStart - leb(original.length).length;
  const codeLength = codeEnd - codeStart;
  const added = extra.length + bodyLength.length - (bodyStart - oldBodySize);
  return Buffer.concat([
    wasm.subarray(0, codeStart - leb(codeLength).length), Buffer.from(leb(codeLength + added)),
    wasm.subarray(codeStart, oldBodySize), bodyLength,
    wasm.subarray(bodyStart, fallback), extra, wasm.subarray(fallback)
  ]);
}
