function writeStoredZip(parts, type, asBytes = false) {
  const encoder = new TextEncoder();
  const crcTable = Uint32Array.from({length:256},(_, index)=>{
    let crc=index;
    for(let bit=0;bit<8;bit++)crc=(crc>>>1)^((crc&1)?0xedb88320:0);
    return crc;
  });
  const local = [];
  const central = [];
  let offset = 0;
  let centralSize = 0;
  for (const [path, content] of Object.entries(parts)) {
    const name = encoder.encode(path);
    const data = content instanceof Uint8Array ? content : encoder.encode(content);
    let crc = -1;
    for (const byte of data) crc=(crc>>>8)^crcTable[(crc^byte)&255];
    crc ^= -1;
    const header = new DataView(new ArrayBuffer(30));
    header.setUint32(0, 0x04034b50, true);
    header.setUint16(4, 20, true);
    header.setUint16(6, 0x0800, true);
    header.setUint16(12, 33, true);
    header.setUint32(14, crc, true);
    header.setUint32(18, data.length, true);
    header.setUint32(22, data.length, true);
    header.setUint16(26, name.length, true);
    const entry = new DataView(new ArrayBuffer(46));
    entry.setUint32(0, 0x02014b50, true);
    entry.setUint16(4, 20, true);
    new Uint8Array(entry.buffer, 6, 26).set(new Uint8Array(header.buffer, 4, 26));
    entry.setUint32(42, offset, true);
    local.push(header.buffer, name, data);
    central.push(entry.buffer, name);
    offset += 30 + name.length + data.length;
    centralSize += 46 + name.length;
  }
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, central.length / 2, true);
  end.setUint16(10, central.length / 2, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);
  const chunks = [...local, ...central, end.buffer];
  if (asBytes) {
    const bytes = new Uint8Array(offset + centralSize + end.byteLength);
    let position = 0;
    for (const chunk of chunks) {
      const view = chunk instanceof Uint8Array ? chunk : new Uint8Array(chunk);
      bytes.set(view, position);
      position += view.byteLength;
    }
    return bytes;
  }
  return new Blob(chunks, {type});
}

if(typeof module!=='undefined')module.exports=writeStoredZip;
