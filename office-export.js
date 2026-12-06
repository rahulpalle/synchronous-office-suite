const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageBase = 'http://schemas.openxmlformats.org/package/2006';
const officeMime = 'application/vnd.openxmlformats-officedocument.';
const xmlHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const xml = value => String(value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
  .replace(/[&<>"']/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[character]));

function zipOffice(parts) {
  return writeStoredZip(Object.fromEntries(Object.entries(parts).map(([name, data]) => [
    name, data instanceof Uint8Array ? data : xmlHeader + data
  ])));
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
    (Object.keys(parts).some(path=>path.endsWith('.png'))?'<Default Extension="png" ContentType="image/png"/>':'') +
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
    const rows = sheet.rows.map((row, r) => '<row r="' + (r + 1) + '">' + row.map((raw, c) => {
      const value=String(raw ?? '');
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
    const tabColor=/^#[a-f0-9]{6}$/i.test(sheet.tabColor || '')?'<sheetPr><tabColor rgb="FF'+sheet.tabColor.slice(1).toUpperCase()+'"/></sheetPr>':'';
    const protection=sheet.protected?'<sheetProtection sheet="1" objects="1" scenarios="1"/>':'';
    parts['xl/' + path] = ['<worksheet xmlns="' + ns + '">' + tabColor + '<sheetData>' + rows +
      '</sheetData>' + protection + '</worksheet>', 'spreadsheetml.worksheet'];
    links.push(['rId' + id, 'worksheet', path]);
    return '<sheet name="' + xml(sheet.name) + '" sheetId="' + id + '"' +
      (sheet.hidden ? ' state="hidden"' : '') + ' r:id="rId' + id + '"/>';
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
  const firstVisible=sheets.findIndex(sheet=>!sheet.hidden);
  const views=firstVisible>0?'<bookViews><workbookView firstSheet="'+firstVisible+'" activeTab="'+firstVisible+'"/></bookViews>':'';
  parts['xl/workbook.xml'] = ['<workbook xmlns="' + ns + '" xmlns:r="' + officeRelationships + '">' + views +
    '<sheets>' + entries.join('') + '</sheets></workbook>', 'spreadsheetml.sheet.main'];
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
  const solid=color=>'<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
  const logo=slideBrandLogo(file.slideBrand?.logo);
  if(logo)parts['ppt/media/brand.png']=[Uint8Array.from(atob(logo.split(',')[1]),character=>character.charCodeAt(0))];
  const logoShape=logo?'<p:pic><p:nvPicPr><p:cNvPr id="6" name="Brand logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'+
    '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'+
    '<p:spPr><a:xfrm><a:off x="9950000" y="5940000"/><a:ext cx="1600000" cy="600000"/></a:xfrm>'+
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>':'';
  const slideIds = file.content.map(([title, body, layout, right = '', style = {}], index) => {
    const number = index + 1;
    const id = 'rId' + (index + 3);
    links.push([id, 'slide', 'slides/slide' + number + '.xml']);
    function shape(name, text, id, y, height, size, x = 900000, width = 10392000, center = false) {
      const alignment = ({Left:'l',Center:'ctr',Right:'r'})[style.align] ?? (center ? 'ctr' : 'l');
      const runStyle = '<a:rPr lang="en-US" sz="' + size + '"' + (style.bold ? ' b="1"' : '') + '>' +
        (slideColor(style.color)?solid(slideColor(style.color)):'') +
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
    const backdrop=slideColor(style.background)?'<p:bg><p:bgPr>'+solid(slideColor(style.background))+'<a:effectLst/></p:bgPr></p:bg>':'';
    const accent=slideColor(style.accent)?'<p:sp><p:nvSpPr><p:cNvPr id="5" name="Brand accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'+
      '<p:spPr><a:xfrm><a:off x="900000" y="455000"/><a:ext cx="1150000" cy="85000"/></a:xfrm>'+
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'+solid(slideColor(style.accent))+'<a:ln><a:noFill/></a:ln></p:spPr></p:sp>':'';
    parts['ppt/slides/slide' + number + '.xml'] = ['<p:sld' + namespaces + '><p:cSld>'+backdrop+'<p:spTree>' + group +
      accent + titleBox + bodyBoxes + logoShape +
      '</p:spTree></p:cSld>' + inherit + '</p:sld>', 'presentationml.slide'];
    parts['ppt/slides/_rels/slide' + number + '.xml.rels'] = [relationships([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
      ...(logo?[['rId2','image','../media/brand.png']]:[])])];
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
  palette.accent1=slideColor(file.slideBrand?.colors?.[2]) || palette.accent1;
  const brandFont=xml(file.slideBrand?.font || 'Arial');
  const font = '<a:latin typeface="'+brandFont+'"/><a:ea typeface=""/><a:cs typeface=""/>';
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  parts['ppt/theme/theme1.xml'] = ['<a:theme xmlns:a="' + a + '" name="Synchronous"><a:themeElements><a:clrScheme name="Synchronous">' +
    Object.entries(palette).map(([name, color]) => '<a:' + name + '><a:srgbClr val="' + color + '"/></a:' + name + '>').join('') +
    '</a:clrScheme><a:fontScheme name="'+brandFont+'"><a:majorFont>' + font + '</a:majorFont><a:minorFont>' + font + '</a:minorFont></a:fontScheme>' +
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

// A report visual travels with its filtered values. Office can edit both the chart
// and its embedded workbook without access to the originating workspace.
function reportOfficeVisual(visual, points) {
  const categories = [...new Set(points.map(point => point.x))];
  const names = [...new Set(points.map(point => point.series))];
  if (!points.length) throw Error('The selected visual has no data to insert.');
  if(visual.kind==='boxplot')return {title:chartTitle(visual),kind:'table',sourceKind:visual.kind,format:visual.format || 'Number',
    matrix:[[visual.x || 'Category','Minimum','Lower quartile','Median','Upper quartile','Maximum'],
      ...points.map(point=>[point.x,...point.box])]};
  if(reportSecondary(visual.kind))return {title:chartTitle(visual),kind:'table',sourceKind:visual.kind,format:visual.format || 'Number',
    matrix:[[visual.x || 'Category',...(visual.series?['Series']:[]),visual.y || 'Value',visual.secondary || 'Secondary value'],
      ...points.map(point=>[point.x,...(visual.series?[point.series]:[]),point.value,point.secondary])]};
  if (names.length > 128 || categories.length * names.length > 100000) throw Error('Filter this visual before inserting it into Office.');
  const byCategory = new Map(categories.map(name => [name,new Map()]));
  for (const point of points) byCategory.get(point.x).set(point.series,point.value);
  const rows = categories.map(name => [name,...names.map(series => byCategory.get(name).get(series) ?? null)]);
  const kind=['column','bar','line','area','stack','pie','scatter','table','kpi','stackBar',
    'percentStack','stackArea','solidPie','histogram'].includes(visual.kind)?visual.kind:'table';
  const format=kind==='histogram'?'Integer':visual.format || 'Number';
  return {title:chartTitle(visual),kind,...(kind!==visual.kind?{sourceKind:visual.kind}:{}),format,
    matrix:[[visual.kind==='histogram'?'Range':visual.x || 'Category',
      ...names.map(name => name || (visual.kind==='histogram'?'Frequency':visual.y || 'Count'))],...rows]};
}

async function insertOfficeVisuals(target, visuals, base) {
  const lib = await chartLibrary('workbook');
  const {CFB} = lib;
  const archive = CFB.read(new Uint8Array(await base.arrayBuffer()),{type:'array'});
  const encode = new TextEncoder(), decode = new TextDecoder();
  const find = path => CFB.find(archive,'/'+path);
  function put(path,data) {
    const bytes=typeof data==='string'?encode.encode(data):new Uint8Array(data);
    const entry=find(path);
    if(entry){entry.content=bytes;entry.size=bytes.length;}
    else CFB.utils.cfb_add(archive,'/'+path,bytes);
  }
  function parse(source) {
    const doc = new DOMParser().parseFromString(source,'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw Error('Unable to read this Office file.');
    return doc;
  }
  function read(path, fallback) {
    const member = find(path);
    if (!member && !fallback) throw Error('The Office file is missing ' + path + '.');
    return parse(member ? decode.decode(member.content) : fallback);
  }
  const write = (path,doc) => put(path,new XMLSerializer().serializeToString(doc));
  const ns = 'http://schemas.openxmlformats.org/';
  const drawing = ns+'drawingml/2006/main', c = ns+'drawingml/2006/chart';
  const p = ns+'presentationml/2006/main', w = ns+'wordprocessingml/2006/main';
  const wp = ns+'drawingml/2006/wordprocessingDrawing';
  const word = target.type === 'Doc', root = word ? 'word' : 'ppt';
  const main = word ? 'word/document.xml' : 'ppt/presentation.xml';
  const relpath = path => path.replace(/([^/]+)$/,'_rels/$1.rels');
  const types = read('[Content_Types].xml'), content = read(main);
  const mainRels = read(relpath(main),relationships([]));
  function override(path,mime) {
    const tag = types.createElementNS(types.documentElement.namespaceURI,'Override');
    tag.setAttribute('PartName','/'+path);tag.setAttribute('ContentType',officeMime+mime);
    types.documentElement.append(tag);
  }
  function link(rels,type,path) {
    const id = 'r'+crypto.randomUUID().replaceAll('-','');
    const tag = rels.createElementNS(rels.documentElement.namespaceURI,'Relationship');
    tag.setAttribute('Id',id);tag.setAttribute('Type',officeRelationships+'/'+type);tag.setAttribute('Target',path);
    rels.documentElement.append(tag);return id;
  }
  const first = (doc,namespace,local) => doc.getElementsByTagNameNS(namespace,local)[0];
  const fragment = source => parse(source).documentElement;
  const slideList = word ? null : first(content,p,'sldIdLst');
  const body = word ? first(content,w,'body') : null;
  const layout = !word && Array.from(mainRels.documentElement.children).find(node => node.getAttribute('Type').endsWith('/slide'));
  let layoutPath;
  if (!word) {
    if (!slideList || !layout) throw Error('The presentation needs a slide layout before inserting a chart.');
    const slidePath = new URL(layout.getAttribute('Target'),'https://office.invalid/'+main).pathname.slice(1);
    const slideLayout = Array.from(read(relpath(slidePath)).documentElement.children).find(node => node.getAttribute('Type').endsWith('/slideLayout'));
    if (!slideLayout) throw Error('This presentation has no slide layout.');
    layoutPath = new URL(slideLayout.getAttribute('Target'),'https://office.invalid/'+slidePath).pathname;
  }
  const drawingIds = word ? Array.from(content.getElementsByTagNameNS(wp,'docPr'),node => Number(node.getAttribute('id'))) : [];
  let slideNumber=archive.FullPaths.reduce((max,name)=>Math.max(max,Number(/\/ppt\/slides\/slide(\d+)\.xml$/.exec(name)?.[1] || 0)),0);
  let drawingId = drawingIds.reduce((max,id) => Math.max(max,id || 0),0);
  for (const item of visuals) {
    const uid = crypto.randomUUID().replaceAll('-',''), chart = 'chart'+uid+'.xml', workbook = 'data'+uid+'.xlsx';
    const slideRels = word ? mainRels : parse(relationships([]));
    const isTable = item.kind==='table' || item.kind==='kpi';
    const slideSize = !word && first(content,p,'sldSz');
    const frameWidth = Math.round(Number(slideSize?.getAttribute?.('cx') || 12192000)*0.88);
    let graphic;
    if (isTable) {
      graphic = reportTableXml(item,word,frameWidth);
    } else {
      const spreadsheet = lib.utils.book_new();
      lib.utils.book_append_sheet(spreadsheet,lib.utils.aoa_to_sheet(item.matrix),'Data');
      put(root+'/embeddings/'+workbook,lib.write(spreadsheet,{type:'array',bookType:'xlsx'}));
      override(root+'/embeddings/'+workbook,'spreadsheetml.sheet');
      put(root+'/charts/'+chart,reportChartXml(item,c,drawing,lib));
      override(root+'/charts/'+chart,'drawingml.chart+xml');
      put(relpath(root+'/charts/'+chart),xmlHeader+relationships([['rData','package','../embeddings/'+workbook]]));
      const id = link(slideRels,'chart',(word?'':'../')+'charts/'+chart);
      graphic = '<a:graphic xmlns:a="'+drawing+'"><a:graphicData uri="'+c+'"><c:chart xmlns:c="'+c+'" xmlns:r="'+officeRelationships+'" r:id="'+id+'"/></a:graphicData></a:graphic>';
    }
    if (word) {
      const sect = Array.from(body.children).find(node => node.localName==='sectPr');
      const section=sect || content.getElementsByTagNameNS(w,'sectPr')[0];
      const page=section && first(section,w,'pgSz'), margins=section && first(section,w,'pgMar');
      const twips=Number(page?.getAttributeNS(w,'w') || 12240)-Number(margins?.getAttributeNS(w,'left') || 1440)-Number(margins?.getAttributeNS(w,'right') || 1440);
      const width=Math.min(5943600,Math.max(914400,twips*635));
      const paragraph = fragment(isTable ? graphic : '<w:p xmlns:w="'+w+'" xmlns:wp="'+wp+'"><w:r><w:drawing><wp:inline><wp:extent cx="'+width+'" cy="'+Math.round(width*0.56)+'"/><wp:docPr id="'+(++drawingId)+'" name="'+xml(item.title)+'"/><wp:cNvGraphicFramePr/>'+graphic+'</wp:inline></w:drawing></w:r></w:p>');
      body.insertBefore(content.importNode(paragraph,true),sect || null);
    } else {
      const path = 'ppt/slides/slide'+(++slideNumber)+'.xml';
      link(slideRels,'slideLayout',layoutPath);
      const size=first(content,p,'sldSz'), width=Number(size?.getAttribute('cx') || 12192000), height=Number(size?.getAttribute('cy') || 6858000);
      const box='<p:xfrm><a:off x="'+Math.round(width*.06)+'" y="'+Math.round(height*.08)+'"/><a:ext cx="'+Math.round(width*.88)+'" cy="'+Math.round(height*.84)+'"/></p:xfrm>';
      put(path,xmlHeader+'<p:sld xmlns:p="'+p+'" xmlns:a="'+drawing+'"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="'+xml(item.title)+'"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'+box+graphic+'</p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>');
      override(path,'presentationml.slide+xml');write(relpath(path),slideRels);
      const slide=content.createElementNS(p,'p:sldId');
      const largest=Array.from(slideList.children).reduce((max,node)=>Math.max(max,Number(node.getAttribute('id')) || 0),255);
      slide.setAttribute('id',String(largest+1));slide.setAttributeNS(officeRelationships,'r:id',link(mainRels,'slide',path.slice(4)));slideList.append(slide);
    }
  }
  write('[Content_Types].xml',types);write(main,content);write(relpath(main),mainRels);
  return new Blob([CFB.write(archive,{type:'array',fileType:'zip',compression:true})],{type:officeMime+nativeExport[target.type][2]});
}

function reportChartXml(item,ns,drawing,lib) {
  const [headers,...rows]=item.matrix, end=rows.length+1;
  const scatter=item.kind==='scatter', donut=item.kind==='pie', circular=donut || item.kind==='solidPie';
  const horizontal=['bar','stackBar'].includes(item.kind);
  const grouping=item.kind==='percentStack'?'percentStacked':
    ['stack','stackBar','stackArea'].includes(item.kind)?'stacked':'standard';
  const numberFormat=({Percent:'0.00%',USD:'"$"#,##0.00',EUR:'"€"#,##0.00',Integer:'#,##0'})[item.format] || 'General';
  const axisFormat=item.kind==='percentStack'?'0%':numberFormat;
  function reference(col,numeric) {
    const letter=lib.utils.encode_col(col), tag=numeric?'num':'str';
    const points=rows.map((row,i)=>{
      const value=numeric && col===0 ? chartNumber(row[col]) : row[col];
      return value===null || value===undefined ? '' : '<c:pt idx="'+i+'"><c:v>'+xml(value)+'</c:v></c:pt>';
    }).join('');
    return '<c:'+tag+'Ref><c:f>Data!$'+letter+'$2:$'+letter+'$'+end+'</c:f><c:'+tag+'Cache>'+(numeric?'<c:formatCode>'+xml(col===0?'General':numberFormat)+'</c:formatCode>':'')+'<c:ptCount val="'+rows.length+'"/>'+points+'</c:'+tag+'Cache></c:'+tag+'Ref>';
  }
  const series=headers.slice(1).map((name,index)=>{
    const col=lib.utils.encode_col(index+1);
    return '<c:ser><c:idx val="'+index+'"/><c:order val="'+index+'"/><c:tx><c:strRef><c:f>Data!$'+col+'$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>'+xml(name)+'</c:v></c:pt></c:strCache></c:strRef></c:tx>'+
      (scatter?'<c:xVal>'+reference(0,true)+'</c:xVal><c:yVal>'+reference(index+1,true)+'</c:yVal>':'<c:cat>'+reference(0,false)+'</c:cat><c:val>'+reference(index+1,true)+'</c:val>')+'</c:ser>';
  }).join('');
  const type=({pie:'doughnut',solidPie:'pie',scatter:'scatter',area:'area',stackArea:'area',line:'line'})[item.kind] || 'bar';
  const options=type==='bar'?'<c:barDir val="'+(horizontal?'bar':'col')+'"/><c:grouping val="'+(grouping==='standard'?'clustered':grouping)+'"/>':
    type==='scatter'?'<c:scatterStyle val="marker"/>':circular?'<c:varyColors val="1"/>':'<c:grouping val="'+grouping+'"/>';
  const afterSeries=type==='bar'
    ? (item.kind==='histogram'?'<c:gapWidth val="0"/>':'')+(grouping!=='standard'?'<c:overlap val="100"/>':'')
    : donut?'<c:holeSize val="55"/>':'';
  function axis(id,cross,tag,position) {
    return '<c:'+tag+'><c:axId val="'+id+'"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="'+position+'"/><c:numFmt formatCode="'+xml(tag==='valAx' && id===2?axisFormat:'General')+'" sourceLinked="0"/><c:crossAx val="'+cross+'"/><c:crosses val="autoZero"/></c:'+tag+'>';
  }
  const title='<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>'+xml(item.title)+'</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>';
  const axes=circular?'':axis(1,2,scatter?'valAx':'catAx',horizontal?'l':'b')+axis(2,1,'valAx',horizontal?'b':'l');
  return xmlHeader+'<c:chartSpace xmlns:c="'+ns+'" xmlns:a="'+drawing+'" xmlns:r="'+officeRelationships+'"><c:chart>'+title+'<c:plotArea><c:layout/><c:'+type+'Chart>'+options+series+afterSeries+(circular?'':'<c:axId val="1"/><c:axId val="2"/>')+'</c:'+type+'Chart>'+axes+'</c:plotArea>'+(headers.length>2 || circular?'<c:legend><c:legendPos val="b"/><c:layout/></c:legend>':'')+'<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:externalData r:id="rData"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>';
}

function reportTableXml(item,word,width) {
  const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main', a='http://schemas.openxmlformats.org/drawingml/2006/main';
  const rows=item.matrix.map((row,index)=>row.map((value,col)=>index && col && typeof value==='number' ? chartFormat(value,item.format) : String(value ?? '')));
  if (item.kind==='kpi') rows[1][0]=item.title;
  const columns=rows[0].length;
  if (word) {
    const grid='<w:tblGrid>'+'<w:gridCol/>'.repeat(columns)+'</w:tblGrid>';
    return '<w:tbl xmlns:w="'+w+'"><w:tblPr><w:tblW w:type="pct" w:w="5000"/><w:tblBorders>'+
      ['top','left','bottom','right','insideH','insideV'].map(side=>'<w:'+side+' w:val="single" w:sz="4" w:color="808080"/>').join('')+'</w:tblBorders></w:tblPr>'+grid+
      rows.map(row=>'<w:tr>'+row.map(v=>'<w:tc><w:p><w:r><w:t xml:space="preserve">'+xml(v)+'</w:t></w:r></w:p></w:tc>').join('')+'</w:tr>').join('')+'</w:tbl>';
  }
  return '<a:graphic xmlns:a="'+a+'"><a:graphicData uri="'+a+'/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>'+
    ('<a:gridCol w="'+Math.floor(width/columns)+'"/>').repeat(columns)+'</a:tblGrid>'+
    rows.map(row=>'<a:tr h="330000">'+row.map(v=>'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>'+xml(v)+'</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>').join('')+'</a:tr>').join('')+'</a:tbl></a:graphicData></a:graphic>';
}
