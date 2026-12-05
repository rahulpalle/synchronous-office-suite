const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageBase = 'http://schemas.openxmlformats.org/package/2006';
const officeMime = 'application/vnd.openxmlformats-officedocument.';
const xmlHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const xml = value => String(value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
  .replace(/[&<>"']/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[character]));

function zipOffice(parts) {
  const encoder = new TextEncoder();
  const local = [];
  const central = [];
  let offset = 0;
  let centralSize = 0;
  for (const [path, content] of Object.entries(parts)) {
    const name = encoder.encode(path);
    const data = content instanceof Uint8Array ? content : encoder.encode(xmlHeader + content);
    let crc = -1;
    for (const byte of data) {
      crc ^= byte;
      for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0);
    }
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
  return new Blob([...local, ...central, end.buffer]);
}

function relationships(links) {
  return '<Relationships xmlns="' + packageBase + '/relationships">' + links.map(([id, type, target, external]) =>
    '<Relationship Id="' + id + '" Type="' + officeRelationships + '/' + type + '" Target="' + xml(target) + '"' + (external ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>';
}

function officePackage(main, parts) {
  const payload = Object.fromEntries(Object.entries(parts).map(([name, [data]]) => [name, data]));
  payload['_rels/.rels'] = relationships([['rId1', 'officeDocument', main]]);
  payload['[Content_Types].xml'] = '<Types xmlns="' + packageBase + '/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' + Object.entries(parts).filter(([, [, kind]]) => kind).map(([name, [, kind]]) =>
      '<Override PartName="/' + name + '" ContentType="' + officeMime + kind + '+xml"/>').join('') + '</Types>';
  return zipOffice(payload);
}

function wordPackage(file) {
  const paragraphs = [];
  const links = [];
  let runs = [];
  let heading = false;
  function flush() {
    paragraphs.push('<w:p>' + runs.join('') + '</w:p>');
    runs = [];
  }
  function visit(node, format = '') {
    const tag = node.tagName;
    if (node.nodeType === 3) {
      const properties = format + (heading ? '<w:sz w:val="32"/>' : '');
      runs.push('<w:r>' + (properties ? '<w:rPr>' + properties + '</w:rPr>' : '') +
        '<w:t xml:space="preserve">' + xml(node.textContent) + '</w:t></w:r>');
      return;
    }
    if (tag === 'A' && documentLink(node.getAttribute('href'))) {
      const id = 'rId' + (links.length + 1);
      links.push([id, 'hyperlink', node.getAttribute('href'), true]);
      runs.push('<w:hyperlink r:id="' + id + '"><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">' +
        xml(node.textContent) + '</w:t></w:r></w:hyperlink>');
      return;
    }
    if (tag === 'HR') {
      if (runs.length) flush();
      paragraphs.push('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6"/></w:pBdr></w:pPr></w:p>');
      return;
    }
    if (tag === 'TABLE') {
      if (runs.length) flush();
      const rows = Array.from(node.rows);
      const columns = Math.max(1, ...rows.map(row => row.cells.length));
      const tableRows = rows.map(row => '<w:tr>' + Array.from(row.cells).map(cell => {
        const start = paragraphs.length;
        for (const child of cell.childNodes) visit(child);
        if (runs.length) flush();
        return '<w:tc>' + (paragraphs.splice(start).join('') || '<w:p/>') + '</w:tc>';
      }).join('') + '</w:tr>').join('');
      if (tableRows) paragraphs.push('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
        ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge => '<w:' + edge + ' w:val="single" w:sz="4"/>').join('') +
        '</w:tblBorders></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="2400"/>'.repeat(columns) + '</w:tblGrid>' + tableRows + '</w:tbl>');
      return;
    }
    if (tag === 'BR') {
      runs.push('<w:r><w:br/></w:r>');
      return;
    }
    const block = ['DIV', 'P', 'H1', 'H2', 'H3', 'LI', 'BLOCKQUOTE'].includes(tag);
    if (block && runs.length) flush();
    if (['H1', 'H2', 'H3'].includes(tag)) heading = true;
    if (tag === 'LI') {
      const list = node.parentElement;
      const marker = list?.tagName === 'OL' ? Array.from(list.children).indexOf(node) + 1 + '. ' : '• ';
      runs.push('<w:r><w:t xml:space="preserve">' + marker + '</w:t></w:r>');
    }
    const emphasis = { B: '<w:b/>', STRONG: '<w:b/>', I: '<w:i/>', EM: '<w:i/>', U: '<w:u w:val="single"/>', S: '<w:strike/>', STRIKE: '<w:strike/>' }[tag] ?? '';
    for (const child of node.childNodes) visit(child, format + emphasis);
    if (block && (runs.length || !node.childNodes.length)) flush();
    if (['H1', 'H2', 'H3'].includes(tag)) heading = false;
  }
  for (const node of documentContent(file).childNodes) visit(node);
  if (runs.length) flush();
  const parts = {
    'word/document.xml': ['<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="' + officeRelationships + '"><w:body>' +
      (paragraphs.join('') || '<w:p/>') + '</w:body></w:document>', 'wordprocessingml.document.main']
  };
  if (links.length) parts['word/_rels/document.xml.rels'] = [relationships(links)];
  return officePackage('word/document.xml', parts);
}

function excelPackage(file) {
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const sheets = workbookSheets(file.content);
  const parts = {};
  const links = [];
  const formats = [{}];
  const formatIds = new Map([['{}', 0]]);
  function styleIndex(style = {}) {
    const key = JSON.stringify(style, Object.keys(style).sort());
    if (!formatIds.has(key)) {
      formatIds.set(key, formats.length);
      formats.push(style);
    }
    return formatIds.get(key);
  }
  const entries = sheets.map((sheet, index) => {
    const id = index + 1;
    const path = 'worksheets/sheet' + id + '.xml';
    const computed = evaluateSheet(sheet.rows,sheets,sheet.name);
    const rows = sheet.rows.map((row, r) => '<row r="' + (r + 1) + '">' + row.map((value, c) => {
      const address = columnName(c) + (r + 1);
      const style = styleIndex(sheet.styles?.[address]);
      const cell = '<c r="' + address + '"' + (style ? ' s="' + style + '"' : '');
      if (!value) return style ? cell + '/>' : '';
      if (value.startsWith('=')) {
        const result = computed[r][c];
        const error = spreadsheetError(result);
        const type = error ? ' t="e"' : result!=='' && Number.isFinite(Number(result)) ? '' : ' t="str"';
        const cached = ['#CYCLE!','#ERROR!'].includes(result) ? '#VALUE!' : result;
        return cell + type + '><f>' + xml(excelLookupNames(value.slice(1))) + '</f><v>' + xml(cached) + '</v></c>';
      }
      if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value) && Number.isFinite(Number(value))) {
        return cell + '><v>' + xml(value) + '</v></c>';
      }
      return cell + ' t="inlineStr"><is><t xml:space="preserve">' + xml(value) + '</t></is></c>';
    }).join('') + '</row>').join('');
    parts['xl/' + path] = ['<worksheet xmlns="' + ns + '"><sheetData>' + rows + '</sheetData></worksheet>', 'spreadsheetml.worksheet'];
    links.push(['rId' + id, 'worksheet', path]);
    return '<sheet name="' + xml(sheet.name) + '" sheetId="' + id + '" r:id="rId' + id + '"/>';
  });
  if (formats.length > 1) {
    const rgb = color => /^#[a-f0-9]{6}$/i.test(color) ? 'FF' + color.slice(1).toUpperCase() : null;
    const fonts = formats.map(f => '<font>' + (f.bold ? '<b/>' : '') + (f.italic ? '<i/>' : '') +
      (f.underline ? '<u/>' : '') + '<sz val="' + xml(f.size || 9) + '"/>' +
      (rgb(f.color) ? '<color rgb="' + rgb(f.color) + '"/>' : '') + '<name val="' + xml(f.font || 'Arial') + '"/></font>');
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    const xfs = formats.map((f, i) => {
      const fillId = rgb(f.fill) ? fills.push('<fill><patternFill patternType="solid"><fgColor rgb="' + rgb(f.fill) +
        '"/><bgColor indexed="64"/></patternFill></fill>') - 1 : 0;
      return '<xf xfId="0" fontId="' + i + '" fillId="' + fillId + '" borderId="' + (f.border ? 1 : 0) +
        '" numFmtId="' + ({Currency:164, Number:4, Percentage:10}[f.format] || 0) +
        '" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1">' +
        (f.align ? '<alignment horizontal="' + xml(f.align) + '"/>' : '') + '</xf>';
    });
    const borders = ['left','right','top','bottom'].map(side => '<' + side + ' style="thin"><color rgb="FF888888"/></' + side + '>').join('');
    parts['xl/styles.xml'] = ['<styleSheet xmlns="' + ns + '"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/></numFmts><fonts count="' +
      fonts.length + '">' + fonts.join('') + '</fonts><fills count="' + fills.length + '">' + fills.join('') +
      '</fills><borders count="2"><border/><border>' + borders + '</border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="' +
      xfs.length + '">' + xfs.join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>', 'spreadsheetml.styles'];
    links.push(['rIdStyles','styles','styles.xml']);
  }
  parts['xl/workbook.xml'] = ['<workbook xmlns="' + ns + '" xmlns:r="' + officeRelationships + '"><sheets>' + entries.join('') + '</sheets></workbook>', 'spreadsheetml.sheet.main'];
  parts['xl/_rels/workbook.xml.rels'] = [relationships(links)];
  return officePackage('xl/workbook.xml', parts);
}

function powerpointPackage(file) {
  const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const namespaces = ' xmlns:p="' + p + '" xmlns:a="' + a + '" xmlns:r="' + officeRelationships + '"';
  const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  const colorMap = ' bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
  const inherit = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
  const parts = {};
  const links = [['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'presProps', 'presProps.xml']];
  const slideIds = file.content.map(([title, body, layout, right = '', style = {}], index) => {
    const number = index + 1;
    const id = 'rId' + (index + 3);
    links.push([id, 'slide', 'slides/slide' + number + '.xml']);
    function shape(name, text, id, y, height, size, x = 900000, width = 10392000, center = false) {
      const alignment = ({Left:'l',Center:'ctr',Right:'r'})[style.align] ?? (center ? 'ctr' : 'l');
      const runStyle = '<a:rPr lang="en-US" sz="' + size + '"' + (style.bold ? ' b="1"' : '') + '>' +
        (style.font ? '<a:latin typeface="' + xml(style.font) + '"/>' : '') + '</a:rPr>';
      return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + width + '" cy="' + height + '"/></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>' +
        '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>' + text.split(/\r?\n/).map(line =>
          '<a:p><a:pPr algn="' + alignment + '"/><a:r>' + runStyle + '<a:t>' + xml(line) + '</a:t></a:r></a:p>').join('') + '</p:txBody></p:sp>';
    }
    const cover = layout === 'cover';
    const twoColumns = layout === 'columns';
    const titleBox = shape('Title', title, 2, cover ? 1800000 : 650000, 1300000, cover ? 4800 : 4000, 900000, 10392000, cover);
    const bodyBoxes = twoColumns
      ? shape('Left column', body, 3, 2100000, 4100000, 2400, 900000, 4996000) + shape('Right column', right, 4, 2100000, 4100000, 2400, 6296000, 4996000)
      : shape('Body', body, 3, cover ? 3200000 : 2100000, 3500000, 2400, 900000, 10392000, cover);
    parts['ppt/slides/slide' + number + '.xml'] = ['<p:sld' + namespaces + '><p:cSld><p:spTree>' + group +
      titleBox + bodyBoxes +
      '</p:spTree></p:cSld>' + inherit + '</p:sld>', 'presentationml.slide'];
    parts['ppt/slides/_rels/slide' + number + '.xml.rels'] = [relationships([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']])];
    return '<p:sldId id="' + (256 + index) + '" r:id="' + id + '"/>';
  }).join('');
  parts['ppt/presentation.xml'] = ['<p:presentation' + namespaces + '><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
    '<p:sldIdLst>' + slideIds + '</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>', 'presentationml.presentation.main'];
  parts['ppt/_rels/presentation.xml.rels'] = [relationships(links)];
  parts['ppt/presProps.xml'] = ['<p:presentationPr' + namespaces + '/>', 'presentationml.presProps'];
  parts['ppt/slideMasters/slideMaster1.xml'] = ['<p:sldMaster' + namespaces + '><p:cSld><p:spTree>' + group +
    '</p:spTree></p:cSld><p:clrMap' + colorMap + '/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>', 'presentationml.slideMaster'];
  parts['ppt/slideMasters/_rels/slideMaster1.xml.rels'] = [relationships([
    ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']
  ])];
  parts['ppt/slideLayouts/slideLayout1.xml'] = ['<p:sldLayout' + namespaces + ' type="blank"><p:cSld name="Blank"><p:spTree>' + group +
    '</p:spTree></p:cSld>' + inherit + '</p:sldLayout>', 'presentationml.slideLayout'];
  parts['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] = [relationships([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']])];
  const palette = { dk1: '101010', lt1: 'FFFFFF', dk2: '333333', lt2: 'EEEEEE', accent1: '555555', accent2: '666666', accent3: '777777', accent4: '888888', accent5: '999999', accent6: 'AAAAAA', hlink: '1A4DA0', folHlink: '65408A' };
  const font = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  parts['ppt/theme/theme1.xml'] = ['<a:theme xmlns:a="' + a + '" name="Synchronous"><a:themeElements><a:clrScheme name="Synchronous">' +
    Object.entries(palette).map(([name, color]) => '<a:' + name + '><a:srgbClr val="' + color + '"/></a:' + name + '>').join('') +
    '</a:clrScheme><a:fontScheme name="Arial"><a:majorFont>' + font + '</a:majorFont><a:minorFont>' + font + '</a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Synchronous"><a:fillStyleLst>' + fill.repeat(3) + '</a:fillStyleLst><a:lnStyleLst>' +
    [9525, 25400, 38100].map(width => '<a:ln w="' + width + '">' + fill + '</a:ln>').join('') +
    '</a:lnStyleLst><a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3) +
    '</a:effectStyleLst><a:bgFillStyleLst>' + fill.repeat(3) + '</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>', 'theme'];
  return officePackage('ppt/presentation.xml', parts);
}

function drawingPackage(file) {
  const ns = 'urn:oasis:names:tc:opendocument:xmlns:';
  const mime = 'application/vnd.oasis.opendocument.graphics';
  const namespaces = ' xmlns:office="' + ns + 'office:1.0" xmlns:draw="' + ns + 'drawing:1.0" xmlns:style="' + ns + 'style:1.0" xmlns:svg="' + ns + 'svg-compatible:1.0" xmlns:fo="' + ns + 'xsl-fo-compatible:1.0" office:version="1.3"';
  const cm = pixels => (pixels * 2.54 / 96).toFixed(5) + 'cm';
  const styles = [];
  const paths = [];
  for (const stroke of file.content || []) {
    const points = (Array.isArray(stroke) ? stroke : stroke.points).filter(p => p.length === 2 && p.every(Number.isFinite));
    if (points.length < 2) continue;
    let x = Infinity, y = Infinity, right = -Infinity, bottom = -Infinity;
    for (const [px, py] of points) {
      x = Math.min(x, px); right = Math.max(right, px);
      y = Math.min(y, py); bottom = Math.max(bottom, py);
    }
    const w = Math.max(0.01, right - x), h = Math.max(0.01, bottom - y);
    const id = 'line' + styles.length;
    styles.push('<style:style style:name="' + id + '" style:family="graphic"><style:graphic-properties draw:fill="none" draw:stroke="solid" svg:stroke-width="' + cm(stroke.width || 2) + '" svg:stroke-color="' + (/^#[0-9a-f]{6}$/i.test(stroke.color) ? stroke.color : '#ffffff') + '"/></style:style>');
    const polygon = points.map(([px, py]) => Math.round((px-x)*100) + ',' + Math.round((py-y)*100)).join(' ');
    paths.push('<draw:polyline draw:style-name="' + id + '" svg:x="' + cm(x) + '" svg:y="' + cm(y) + '" svg:width="' + cm(w) + '" svg:height="' + cm(h) + '" svg:viewBox="0 0 ' + Math.round(w*100) + ' ' + Math.round(h*100) + '" draw:points="' + polygon + '"/>');
  }
  const encoder = new TextEncoder();
  return zipOffice({
    mimetype: encoder.encode(mime),
    'META-INF/manifest.xml': '<manifest:manifest xmlns:manifest="' + ns + 'manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="' + mime + '"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>',
    'styles.xml': '<office:document-styles' + namespaces + '><office:styles/><office:automatic-styles><style:page-layout style:name="layout"><style:page-layout-properties fo:page-width="' + cm(720) + '" fo:page-height="' + cm(420) + '" style:print-orientation="landscape"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Canvas" style:page-layout-name="layout"/></office:master-styles></office:document-styles>',
    'content.xml': '<office:document-content' + namespaces + '><office:automatic-styles><style:style style:name="background" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#000000"/></style:style>' + styles.join('') + '</office:automatic-styles><office:body><office:drawing><draw:page draw:name="Page 1" draw:master-page-name="Canvas" draw:style-name="background">' + paths.join('') + '</draw:page></office:drawing></office:body></office:document-content>'
  });
}

const nativeExport = {
  Doc: ['Word (.docx)', 'docx', 'wordprocessingml.document', wordPackage],
  Sheet: ['Excel (.xlsx)', 'xlsx', 'spreadsheetml.sheet', excelPackage],
  Slide: ['PowerPoint (.pptx)', 'pptx', 'presentationml.presentation', powerpointPackage],
  Drawing: ['Drawing (.odg)', 'odg', 'application/vnd.oasis.opendocument.graphics', drawingPackage]
};
