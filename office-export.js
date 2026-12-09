const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageBase = 'http://schemas.openxmlformats.org/package/2006';
const officeMime = 'application/vnd.openxmlformats-officedocument.';
const xmlHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const xml = value => String(value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
  .replace(/[&<>"']/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[character]));

function zipOffice(parts, asBytes = false) {
  return writeStoredZip(Object.fromEntries(Object.entries(parts).map(([name, data]) => [
    name, data instanceof Uint8Array ? data : xmlHeader + data
  ])), undefined, asBytes);
}

function relationships(links) {
  return '<Relationships xmlns="' + packageBase + '/relationships">' + links.map(([id, type, target, external]) =>
    '<Relationship Id="' + id + '" Type="' + officeRelationships + '/' + type + '" Target="' + xml(target) + '"' + (external ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>';
}

function officePackage(main, parts, asBytes = false) {
  const payload = Object.fromEntries(Object.entries(parts).map(([name, [data]]) => [name, data]));
  payload['_rels/.rels'] = relationships([['rId1', 'officeDocument', main]]);
  payload['[Content_Types].xml'] = '<Types xmlns="' + packageBase + '/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    (Object.keys(parts).some(path=>path.endsWith('.png'))?'<Default Extension="png" ContentType="image/png"/>':'') +
    (Object.keys(parts).some(path=>path.endsWith('.xlsx'))?'<Default Extension="xlsx" ContentType="'+officeMime+'spreadsheetml.sheet"/>':'') +
    '<Default Extension="xml" ContentType="application/xml"/>' + Object.entries(parts).filter(([, [, kind]]) => kind).map(([name, [, kind]]) =>
      '<Override PartName="/' + name + '" ContentType="' + officeMime + kind + '+xml"/>').join('') + '</Types>';
  return zipOffice(payload, asBytes);
}

function wordPackage(file) {
  const brand=file.documentBrand && normalizeBrand(file.documentBrand);
  const pageColor = slideColor(file.documentPageColor);
  const paragraphs = [];
  const links = [];
  let runs=[],heading=false,hasHeadings=false,chapterStart=false;
  let paragraphFormat='',numbering='';
  const lists=[];
  function flush(){
    const style=heading?'<w:pStyle w:val="Heading'+heading.slice(1)+'"/>':'';
    const properties=style+(chapterStart?'<w:pageBreakBefore/>':'')+numbering+paragraphFormat;
    paragraphs.push('<w:p>'+(properties?'<w:pPr>'+properties+'</w:pPr>':'')+runs.join('')+'</w:p>');
    chapterStart=false;numbering='';runs=[];
  }
  function wordColor(cssColor){
    // The browser normalizes the sanitized colors to rgb() or rgba().
    const match=/^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/.exec(cssColor);
    return match?match.slice(1).map(n=>Number(n).toString(16).padStart(2,'0')).join('').toUpperCase():'';
  }
  function visit(node, inherited={},list,depth=0){
    const tag=node.tagName;
    if(node.nodeType===3){
      const properties=Object.values(inherited).join('');
      runs.push('<w:r>'+(properties?'<w:rPr>'+properties+'</w:rPr>':'')+'<w:t xml:space="preserve">'+xml(node.textContent)+'</w:t></w:r>');
      return;
    }
    const style=node.style || {};
    const format={...inherited};
    if(style.fontFamily){
      const face=xml(style.fontFamily.replace(/["']/g,''));
      format.font='<w:rFonts w:ascii="'+face+'" w:hAnsi="'+face+'" w:cs="'+face+'"/>';
    }
    if(style.fontSize){
      const points=parseFloat(style.fontSize)*(style.fontSize.endsWith('px')?.75:1);
      format.size='<w:sz w:val="'+Math.max(2,Math.round(2*points))+'"/>';
    }
    const color=wordColor(style.color),fill=wordColor(style.backgroundColor);
    if(color)format.color='<w:color w:val="'+color+'"/>';
    if(fill)format.fill='<w:shd w:val="clear" w:fill="'+fill+'"/>';
    if(tag==='A' && documentLink(node.getAttribute('href'))){
      const id='rId'+(links.length+1),start=runs.length;
      links.push([id,'hyperlink',node.getAttribute('href'),true]);
      for(const child of node.childNodes)visit(child,{...format,underline:'<w:u w:val="single"/>'},list,depth);
      runs.push('<w:hyperlink r:id="'+id+'">'+runs.splice(start).join('')+'</w:hyperlink>');
      return;
    }
    if(tag==='OL' || tag==='UL'){
      if(runs.length)flush();
      const id=lists.push({ordered:tag==='OL',start:Math.max(1,Number(node.getAttribute('start')) || 1)});
      for(const child of node.children)visit(child,format,id,list?Math.min(depth+1,8):0);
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
    const isHeading=/^H[1-6]$/.test(tag);
    const block = isHeading || ['DIV','P','LI','BLOCKQUOTE'].includes(tag);
    if (block && runs.length) flush();
    const previousFormat=paragraphFormat;
    if(block){
      const alignment=style.textAlign==='justify'?'both':style.textAlign;
      paragraphFormat=(style.lineHeight?'<w:spacing w:line="'+Math.round(Number(style.lineHeight)*240)+'" w:lineRule="auto"/>':'')+
        (style.marginInlineStart?'<w:ind w:left="'+Math.round(parseFloat(style.marginInlineStart)*15)+'"/>':'')+
        (alignment?'<w:jc w:val="'+alignment+'"/>':'');
    }
    if (isHeading) {
      hasHeadings=true;
      heading=tag;
      chapterStart=tag==='H1' && file.content?.chapterPages && paragraphs.length>0;
    }
    if(tag==='LI' && list)numbering='<w:numPr><w:ilvl w:val="'+depth+'"/><w:numId w:val="'+list+'"/></w:numPr>';
    const emphasis={B:'<w:b/>',STRONG:'<w:b/>',I:'<w:i/>',EM:'<w:i/>',U:'<w:u w:val="single"/>',S:'<w:strike/>',STRIKE:'<w:strike/>',SUP:'<w:vertAlign w:val="superscript"/>',SUB:'<w:vertAlign w:val="subscript"/>'}[tag];
    if(emphasis)format[tag]=emphasis;
    for (const child of node.childNodes) visit(child,format,list,depth);
    if (block && (runs.length || !node.childNodes.length)) flush();
    if(block)paragraphFormat=previousFormat;
    if (isHeading) heading = false;
  }
  for (const node of documentContent(file).childNodes) visit(node);
  if (runs.length) flush();
  if(brand?.logo){
    links.push(['brandLogo','image','media/brand.png']);
    paragraphs.unshift('<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'+
      '<wp:extent cx="1524000" cy="571500"/><wp:docPr id="1" name="Brand logo"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'+
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'+
      '<pic:nvPicPr><pic:cNvPr id="0" name="Brand logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="brandLogo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'+
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'+
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>');
  }
  const parts = {
    'word/document.xml': ['<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="' + officeRelationships + '">' +
      (pageColor ? '<w:background w:color="'+pageColor+'"/>' : '') + '<w:body>' +
      (paragraphs.join('') || '<w:p/>') + '</w:body></w:document>', 'wordprocessingml.document.main']
  };
  if(lists.length){
    const numbering=lists.map(({ordered,start},i)=>{
      const levels=Array.from({length:9},(_,level)=>'<w:lvl w:ilvl="'+level+'"><w:start w:val="'+start+'"/><w:numFmt w:val="'+(ordered?'decimal':'bullet')+'"/><w:lvlText w:val="'+(ordered?'%'+(level+1)+'.':'•')+'"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="'+(level+1)*720+'" w:hanging="360"/></w:pPr></w:lvl>').join('');
      return '<w:abstractNum w:abstractNumId="'+(i+1)+'"><w:multiLevelType w:val="multilevel"/>'+levels+'</w:abstractNum>';
    }).join('')+lists.map((_,i)=>'<w:num w:numId="'+(i+1)+'"><w:abstractNumId w:val="'+(i+1)+'"/></w:num>').join('');
    parts['word/numbering.xml']=['<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'+numbering+'</w:numbering>','wordprocessingml.numbering'];
    links.push(['listDefinitions','numbering','numbering.xml']);
  }
  if (pageColor) {
    parts['word/settings.xml']=['<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:displayBackgroundShape/></w:settings>','wordprocessingml.settings'];
    links.push(['pageSettings','settings','settings.xml']);
  }
  if(brand || hasHeadings){
    const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const brightness=hex=>{
      const [r,g,b]=hex.match(/../g).map(c=>parseInt(c,16));return 0.2126*r+0.7152*g+0.0722*b;
    };
    const ink=brand?.colors.slice(0,2).sort((a,b)=>brightness(a)-brightness(b))[0];
    const font=name=>'<w:rFonts w:ascii="'+xml(name)+'" w:hAnsi="'+xml(name)+'" w:cs="'+xml(name)+'"/>';
    const normal=brand?'<w:rPr>'+font(brand.font)+'<w:color w:val="'+(brightness(ink)>145?'242424':ink)+'"/><w:sz w:val="22"/></w:rPr>':'';
    parts['word/styles.xml']=['<w:styles xmlns:w="'+ns+'"><w:docDefaults><w:rPrDefault>'+normal+'</w:rPrDefault></w:docDefaults>'+
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'+normal+'</w:style>'+
      [1,2,3,4,5,6].map(level=>'<w:style w:type="paragraph" w:styleId="Heading'+level+'"><w:name w:val="heading '+level+'"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'+
        '<w:pPr><w:keepNext/>'+(brand && level===1?'<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="5" w:color="'+brand.colors[2]+'"/></w:pBdr>':'')+
        '<w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="'+(level-1)+'"/></w:pPr><w:rPr>'+(brand?font(brand.headingFont):'')+'<w:b/><w:sz w:val="'+[40,30,26,24,23,22][level-1]+'"/></w:rPr></w:style>').join('')+
      '</w:styles>','wordprocessingml.styles'];
    if(brand?.logo)parts['word/media/brand.png']=[Uint8Array.from(atob(brand.logo.split(',')[1]),c=>c.charCodeAt(0))];
    links.push(['brandStyles','styles','styles.xml']);
  }
  if (links.length) parts['word/_rels/document.xml.rels'] = [relationships(links)];
  return officePackage('word/document.xml', parts);
}

function excelPackage(file, {asBytes = false} = {}) {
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
    const rows = computed.map((row, r) => '<row r="' + (r + 1) + '"' +
      (Number.isFinite(sheet.rowHeights?.[r])?' ht="'+Math.max(1,Math.min(409,sheet.rowHeights[r]))+'" customHeight="1"':'')+'>' + row.map((result, c) => {
      const raw=sheet.rows[r]?.[c];
      const value=String(raw ?? '');
      const address = columnName(c) + (r + 1);
      const style = styleIndex(sheet.styles?.[address]);
      const cell = '<c r="' + address + '"' + (style ? ' s="' + style + '"' : '');
      if(typeof raw==='string' && sheet.literalCells?.[address]===raw){
        return cell+' t="inlineStr"><is><t xml:space="preserve">'+xml(raw)+'</t></is></c>';
      }
      if (!value && !result) return style ? cell + '/>' : '';
      if (value.startsWith('=') || !value) {
        const error = spreadsheetError(result);
        const type = error ? ' t="e"' : result!=='' && Number.isFinite(Number(result)) ? '' : ' t="str"';
        const cached = ['#CYCLE!','#ERROR!'].includes(result) ? '#VALUE!' : result;
        const spill=lookupSpillShape(value);
        const range=spill && !error?' t="array" ref="'+address+':'+columnName(c+spill.cols-1)+(r+spill.rows)+'"':'';
        const formula=value?'<f'+range+'>'+xml(excelLookupNames(value.slice(1)))+'</f>':'';
        return cell+type+'>'+formula+'<v>'+xml(cached)+'</v></c>';
      }
      if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value) && Number.isFinite(Number(value))) {
        return cell + '><v>' + xml(value) + '</v></c>';
      }
      return cell + ' t="inlineStr"><is><t xml:space="preserve">' + xml(value) + '</t></is></c>';
    }).join('') + '</row>').join('');
    const tabColor=/^#[a-f0-9]{6}$/i.test(sheet.tabColor || '')?'<sheetPr><tabColor rgb="FF'+sheet.tabColor.slice(1).toUpperCase()+'"/></sheetPr>':'';
    const protection=sheet.protected?'<sheetProtection sheet="1" objects="1" scenarios="1"/>':'';
    const canvasStyle = file.content?.defaultCellStyle;
    const columnWidths = Array.isArray(sheet.widths) ? sheet.widths.slice(0,16384) : [];
    const columns = columnWidths.map((width,i)=>{
      const sized = Number.isFinite(width) && width>0 && width<=255;
      if (!sized && !canvasStyle) return '';
      const format = sheet.columnFormats?.[i];
      const style = format && format!=='General' ? {...canvasStyle,format} : canvasStyle;
      return '<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+(sized?width:8.43)+'"'+(sized?' customWidth="1"':'')+
        (style?' style="'+styleIndex(style)+'"':'')+'/>';
    });
    if (canvasStyle && columnWidths.length<16384)
      columns.push('<col min="'+(columnWidths.length+1)+'" max="16384" width="8.43" style="'+styleIndex(canvasStyle)+'"/>');
    const widths = columns.join('');
    const drawing = addWorksheetCharts(parts, sheet, sheets, id);
    const frozen=Number.isInteger(sheet.freezeRows) && sheet.freezeRows>0 && sheet.freezeRows<=sheet.rows.length ? sheet.freezeRows : 0;
    const gridSetting = typeof sheet.hideGridlines==='boolean' ? ' showGridLines="'+(sheet.hideGridlines?'0':'1')+'"' : '';
    const view = gridSetting || frozen ? '<sheetViews><sheetView workbookViewId="0"'+gridSetting+'>'+
      (frozen?'<pane ySplit="'+frozen+'" topLeftCell="A'+(frozen+1)+'" activePane="bottomLeft" state="frozen"/>':'')+'</sheetView></sheetViews>' : '';
    parts['xl/' + path] = ['<worksheet xmlns="' + ns + '" xmlns:r="'+officeRelationships+'">' + tabColor + view + (widths?'<cols>'+widths+'</cols>':'') + '<sheetData>' + rows +
      '</sheetData>' + protection + drawing + '</worksheet>', 'spreadsheetml.worksheet'];
    links.push(['rId' + id, 'worksheet', path]);
    return '<sheet name="' + xml(sheet.name) + '" sheetId="' + id + '"' +
      (sheet.hidden ? ' state="hidden"' : '') + ' r:id="rId' + id + '"/>';
  });
  if (formats.length > 1) {
    const rgb = color => /^#[a-f0-9]{6}$/i.test(color) ? 'FF' + color.slice(1).toUpperCase() : null;
    const fonts = formats.map(f => '<font>' + (f.bold ? '<b/>' : '') + (f.italic ? '<i/>' : '') +
      (f.underline ? '<u/>' : '') + '<sz val="' + xml(f.size || 9) + '"/>' +
      (rgb(f.color) ? '<color rgb="' + rgb(f.color) + '"/>' : '') + '<name val="' + xml(f.font || 'Arial') + '"/>' +
      (file.workbookBrand && f.font?'<scheme val="'+(f.bold?'major':'minor')+'"/>':'')+'</font>');
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    const xfs = formats.map((f, i) => {
      const fillId = rgb(f.fill) ? fills.push('<fill><patternFill patternType="solid"><fgColor rgb="' + rgb(f.fill) +
        '"/><bgColor indexed="64"/></patternFill></fill>') - 1 : 0;
      return '<xf xfId="0" fontId="' + i + '" fillId="' + fillId + '" borderId="' + (f.border==='grid' ? 2 : f.border ? 1 : 0) +
        '" numFmtId="' + ({Currency:164, Number:4, Integer:3, Percentage:10, Date:14, Text:49}[f.format] || 0) +
        '" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1">' +
        (f.align ? '<alignment horizontal="' + xml(f.align) + '"/>' : '') + '</xf>';
    });
    const borders = color => ['left','right','top','bottom'].map(side => '<' + side + ' style="thin"><color rgb="' + color + '"/></' + side + '>').join('');
    parts['xl/styles.xml'] = ['<styleSheet xmlns="' + ns + '"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/></numFmts><fonts count="' +
      fonts.length + '">' + fonts.join('') + '</fonts><fills count="' + fills.length + '">' + fills.join('') +
      '</fills><borders count="3"><border/><border>' + borders('FF888888') + '</border><border>' + borders('FF363636') + '</border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="' +
      xfs.length + '">' + xfs.join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>', 'spreadsheetml.styles'];
    links.push(['rIdStyles','styles','styles.xml']);
  }
  if(file.workbookBrand){
    parts['xl/theme/theme1.xml']=[officeBrandTheme(file.workbookBrand),'theme'];
    links.push(['rIdTheme','theme','theme/theme1.xml']);
  }
  const firstVisible=sheets.findIndex(sheet=>!sheet.hidden);
  const views=firstVisible>0 || sheets.some(s=>typeof s.hideGridlines==='boolean' || s.freezeRows)?'<bookViews><workbookView firstSheet="'+Math.max(firstVisible,0)+'" activeTab="'+Math.max(firstVisible,0)+'"/></bookViews>':'';
  const caches=worksheetPivotParts(sheets,parts,links,ns);
  parts['xl/workbook.xml'] = ['<workbook xmlns="' + ns + '" xmlns:r="' + officeRelationships + '">' + views +
    '<sheets>' + entries.join('') + '</sheets>'+caches+'</workbook>', 'spreadsheetml.sheet.main'];
  parts['xl/_rels/workbook.xml.rels'] = [relationships(links)];
  return officePackage('xl/workbook.xml', parts, asBytes);
}

function officeBrandTheme(brand){
  const a='http://schemas.openxmlformats.org/drawingml/2006/main';
  const palette = { dk1: '101010', lt1: 'FFFFFF', dk2: '333333', lt2: 'EEEEEE', accent1: '555555', accent2: '666666', accent3: '777777', accent4: '888888', accent5: '999999', accent6: 'AAAAAA', hlink: '1A4DA0', folHlink: '65408A' };
  palette.accent1=slideColor(brand?.colors?.[2]) || palette.accent1;
  if(Array.isArray(brand?.accents))brand.accents.slice(0,6).forEach((value,i)=>{
    if(slideColor(value))palette['accent'+(i+1)]=slideColor(value);
  });
  const brandFont=xml(brand?.font || 'Arial');
  const font = name=>'<a:latin typeface="'+name+'"/><a:ea typeface=""/><a:cs typeface=""/>';
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  return '<a:theme xmlns:a="' + a + '" name="Synchronous"><a:themeElements><a:clrScheme name="Synchronous">' +
    Object.entries(palette).map(([name, color]) => '<a:' + name + '><a:srgbClr val="' + color + '"/></a:' + name + '>').join('') +
    '</a:clrScheme><a:fontScheme name="'+brandFont+'"><a:majorFont>' + font(xml(brand?.headingFont || brand?.font || 'Arial')) + '</a:majorFont><a:minorFont>' + font(brandFont) + '</a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Synchronous"><a:fillStyleLst>' + fill.repeat(3) + '</a:fillStyleLst><a:lnStyleLst>' +
    [9525, 25400, 38100].map(width => '<a:ln w="' + width + '">' + fill + '</a:ln>').join('') +
    '</a:lnStyleLst><a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3) +
    '</a:effectStyleLst><a:bgFillStyleLst>' + fill.repeat(3) + '</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>';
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
      const face=name==='Title' ? style.headingFont || style.font : style.font;
      const alignment = ({Left:'l',Center:'ctr',Right:'r'})[style.align] ?? (center ? 'ctr' : 'l');
      const runStyle = '<a:rPr lang="en-US" sz="' + size + '"' + (style.bold ? ' b="1"' : '') + '>' +
        (slideColor(style.color)?solid(slideColor(style.color)):'') +
        (face ? '<a:latin typeface="' + xml(face) + '"/>' : '') + '</a:rPr>';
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
    const slideLinks = [['rId1','slideLayout','../slideLayouts/slideLayout1.xml']];
    if (logo) slideLinks.push(['rId2','image','../media/brand.png']);
    if (style.speakerNotes) {
      const notePart='notesSlide'+number+'.xml';
      slideLinks.push(['rNotes','notesSlide','../notesSlides/'+notePart]);
      const noteText=String(style.speakerNotes).split('\n').map(line=>'<a:p><a:r><a:t>'+xml(line)+'</a:t></a:r></a:p>').join('');
      const noteShape='<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'+noteText+'</p:txBody></p:sp>';
      parts['ppt/notesSlides/'+notePart]=['<p:notes'+namespaces+'><p:cSld><p:spTree>'+group+noteShape+'</p:spTree></p:cSld>'+inherit+'</p:notes>','presentationml.notesSlide'];
      parts['ppt/notesSlides/_rels/'+notePart+'.rels']=[relationships([['rSlide','slide','../slides/slide'+number+'.xml'],['rMaster','notesMaster','../notesMasters/notesMaster1.xml']])];
    }
    const scene = style.composition ? composedOfficeSlide(style.composition, number, parts, slideLinks, style.font || file.slideBrand?.font || 'Arial') : accent + titleBox + bodyBoxes;
    parts['ppt/slides/slide' + number + '.xml'] = ['<p:sld' + namespaces + '><p:cSld>'+backdrop+'<p:spTree>' + group +
      scene + logoShape +
      '</p:spTree></p:cSld>' + inherit + '</p:sld>', 'presentationml.slide'];
    parts['ppt/slides/_rels/slide' + number + '.xml.rels'] = [relationships(slideLinks)];
    return '<p:sldId id="' + (256 + index) + '" r:id="' + id + '"/>';
  }).join('');
  const hasNotes=file.content.some(slide=>slide[4]?.speakerNotes);
  if(hasNotes){
    links.push(['rNotesMaster','notesMaster','notesMasters/notesMaster1.xml']);
    parts['ppt/notesMasters/notesMaster1.xml']=['<p:notesMaster'+namespaces+'><p:cSld><p:spTree>'+group+'</p:spTree></p:cSld><p:clrMap'+colorMap+'/></p:notesMaster>','presentationml.notesMaster'];
    parts['ppt/notesMasters/_rels/notesMaster1.xml.rels']=[relationships([['rTheme','theme','../theme/theme1.xml']])];
  }
  parts['ppt/presentation.xml'] = ['<p:presentation' + namespaces + '><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
    (hasNotes?'<p:notesMasterIdLst><p:notesMasterId r:id="rNotesMaster"/></p:notesMasterIdLst>':'')+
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
  parts['ppt/theme/theme1.xml'] = [officeBrandTheme(file.slideBrand),'theme'];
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
const reportEditableChartKinds=['column','bar','line','area','stack','pie','scatter','stackBar','candlestick',
  'percentStack','percentBar','percentArea','stackArea','solidPie','histogram','radar','bubble','combo','waterfall'];
function reportOfficeVisual(visual, points) {
  const categories = [...new Set(points.map(point => point.x))];
  const names = [...new Set(points.map(point => point.series))];
  if (!points.length) throw Error('The selected visual has no data to insert.');
  if(visual.kind==='candlestick'){
    const issue=reportPlotIssue(visual,points);if(issue)throw Error(issue);
    return {title:chartTitle(visual),kind:'candlestick',format:visual.format || 'Number',background:visual.appearance?.background,
      colors:[visual.appearance?.color || reportPaletteColors(visual)[0],reportPaletteColors(visual)[1]],
      matrix:[[visual.x || 'Period','Open','High','Low','Close'],...points.map(({x,ohlc:[open,close,low,high]})=>[x,open,high,low,close])]};
  }
  if(visual.kind==='boxplot')return {title:chartTitle(visual),kind:'table',sourceKind:visual.kind,format:visual.format || 'Number',
    matrix:[[visual.x || 'Category','Minimum','Lower quartile','Median','Upper quartile','Maximum'],
      ...points.map(point=>[point.x,...point.box])]};
  if(visual.kind==='waterfall'){
    let balance=0;
    const matrix=[[visual.x || 'Period','Positive offset','Negative offset','Increase above zero','Increase below zero','Decrease above zero','Decrease below zero']];
    for(const p of points){
      const start=balance,delta=p.value ?? 0;balance+=delta;
      const low=Math.min(start,balance),high=Math.max(start,balance);
      const positive=Math.max(0,high)-Math.max(0,low),negative=Math.min(0,low)-Math.min(0,high);
      matrix.push([p.x,Math.max(0,low),Math.min(0,high),delta>=0?positive:null,delta>=0?negative:null,delta<0?positive:null,delta<0?negative:null]);
    }
    return {title:chartTitle(visual),kind:visual.kind,format:visual.format,background:visual.appearance?.background,colors:reportPaletteColors(visual),matrix};
  }
  if(visual.kind==='combo')return {title:chartTitle(visual),kind:'combo',format:visual.format,sharedAxis:visual.appearance?.sharedValueAxis===true,
    colors:reportPaletteColors(visual),background:visual.appearance?.background,matrix:[[visual.x || 'Category',visual.y || 'Record count',visual.secondary],...points.map(p=>[p.x,p.value,p.secondary])]};
  if(visual.kind==='bubble'){
    if(names.length>128 || categories.length*names.length>100000)throw Error('Filter this visual before inserting it into Office.');
    const byX=new Map();
    for(const p of points){
      const x=chartNumber(p.x);
      if(x===null || p.value==null || !(p.secondary>0))continue;
      if(!byX.has(x))byX.set(x,new Map());
      byX.get(x).set(p.series,p);
    }
    if(!byX.size)throw Error('Choose numeric X and Y values and positive bubble sizes.');
    return {title:chartTitle(visual),kind:'bubble',format:visual.format,background:visual.appearance?.background,colors:reportPaletteColors(visual),
      matrix:[[visual.x,...names.flatMap(name=>[name || visual.y,visual.secondary])],...[...byX].map(([x,values])=>[x,...names.flatMap(n=>[values.get(n)?.value ?? null,values.get(n)?.secondary ?? null])])]};
  }
  if (names.length > 128 || categories.length * names.length > 100000) throw Error('Filter this visual before inserting it into Office.');
  const byCategory = new Map(categories.map(name => [name,new Map()]));
  for (const point of points) byCategory.get(point.x).set(point.series,point.value);
  const rows = categories.map(name => [name,...names.map(series => byCategory.get(name).get(series) ?? null)]);
  const kind=reportEditableChartKinds.includes(visual.kind) || visual.kind==='kpi'?visual.kind:'table';
  const format=kind==='histogram'?'Integer':visual.format || 'Number';
  const palette=reportPaletteColors(visual) || [];
  return {title:chartTitle(visual),kind,...(kind!==visual.kind?{sourceKind:visual.kind}:{}),format,
    colors:visual.appearance?.color?[visual.appearance.color,...palette.slice(1)]:palette,background:visual.appearance?.background,
    matrix:[[visual.kind==='histogram'?'Range':visual.x || 'Category',
      ...names.map(name => name || (visual.kind==='histogram'?'Frequency':visual.y || 'Count'))],...rows]};
}

// Keep the worksheet's actual chart types, series roles, axes and colors when
// moving charts into Slides. Embed just the referenced values for Edit Data.
async function workbookSlideCharts(blob, worksheet) {
  const pkg=await editableOfficePackage(blob), main='xl/workbook.xml';
  const tabs=pkg.nodes(pkg.doc(main),'sheet');
  const selected=worksheet?tabs.filter(s=>s.getAttribute('name').toLowerCase()===worksheet.toLowerCase()):tabs;
  if(!selected.length)throw Error('The requested worksheet could not be found.');
  const lib=await chartLibrary('workbook'), result=[];
  let sourceBook;
  for(const sheet of selected){
    const sheetPath=pkg.linked(main,sheet);
    for(const drawing of pkg.nodes(pkg.doc(sheetPath),'drawing')){
      const drawPath=pkg.linked(sheetPath,drawing);
      for(const node of pkg.doc(drawPath).getElementsByTagNameNS(officeChartNs,'chart')){
        const chart=pkg.doc(pkg.linked(drawPath,node)),space=chart.documentElement;
        for(const name of ['pivotSource','pivotFmts','externalData'])
          for(const tag of pkg.nodes(chart,name))tag.remove();
        for(const mark of Array.from(chart.getElementsByTagNameNS('urn:synchronous:spreadsheet:pivot-chart:1','pivot')))mark.parentElement.remove();
        for(const ext of pkg.nodes(chart,'extLst'))if(!ext.children.length)ext.remove();
        if(Array.from(space.getElementsByTagName('*')).some(el=>Array.from(el.attributes).some(a=>a.namespaceURI===officeRelationships)))
          throw Error('This chart uses linked artwork or another resource that cannot be embedded in Slides.');
        const title=pkg.nodes(pkg.nodes(chart,'title')[0] || chart,'t').map(t=>t.textContent).join('').trim() || 'Chart '+(result.length+1);
        const data=lib.utils.book_new();
        sourceBook??=lib.read(await blob.arrayBuffer(),{type:'array',cellNF:true});
        for(const formula of chart.getElementsByTagNameNS(officeChartNs,'f')){
          const ref=/^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(formula.textContent);
          if(!ref)throw Error('The chart “'+title+'” needs a worksheet cell range to export editable data.');
          const name=(ref[1] || ref[2]).replaceAll("''","'"), source=sourceBook.Sheets[name];
          if(!source)throw Error('The source worksheet for “'+title+'” is unavailable.');
          const range=lib.utils.decode_range(ref[3].replaceAll('$',''));
          if((range.e.r-range.s.r+1)*(range.e.c-range.s.c+1)>1000000)throw Error('The chart source range is too large to embed.');
          if(!data.SheetNames.includes(name))lib.utils.book_append_sheet(data,lib.utils.aoa_to_sheet([]),name);
          const target=data.Sheets[name], bounds=target['!ref']?lib.utils.decode_range(target['!ref']):range;
          for(let r=range.s.r;r<=range.e.r;r++)for(let c=range.s.c;c<=range.e.c;c++){
            const key=lib.utils.encode_cell({r,c}), cell=source[key];
            if(cell?.v!=null)target[key]={t:cell.t,v:cell.v,z:cell.z};
          }
          target['!ref']=lib.utils.encode_range({s:{r:Math.min(bounds.s.r,range.s.r),c:Math.min(bounds.s.c,range.s.c)},e:{r:Math.max(bounds.e.r,range.e.r),c:Math.max(bounds.e.c,range.e.c)}});
        }
        if(!data.SheetNames.length)throw Error('The chart “'+title+'” has no editable worksheet references.');
        const external=chart.createElementNS(officeChartNs,'c:externalData');
        external.setAttributeNS(officeRelationships,'r:id','rData');
        const update=chart.createElementNS(officeChartNs,'c:autoUpdate');update.setAttribute('val','0');external.append(update);
        space.insertBefore(external,Array.from(space.children).find(el=>['printSettings','userShapes','extLst'].includes(el.localName)) || null);
        const fill=Array.from(space.children).find(el=>el.localName==='spPr');
        const background=fill && pkg.nodes(fill,'srgbClr')[0]?.getAttribute('val');
        result.push({title,background:/^[0-9a-f]{6}$/i.test(background)?background:null,
          chartXml:new XMLSerializer().serializeToString(chart),chartData:lib.write(data,{type:'array',bookType:'xlsx'})});
      }
    }
  }
  return result;
}

function reportPictureXml(word,rel,title,cx,cy,x=0,y=0){
  const ns='http://schemas.openxmlformats.org/',picture=ns+'drawingml/2006/picture';
  const prefix=word?'pic':'p';
  const shape='<'+prefix+':pic xmlns:'+prefix+'="'+(word?picture:ns+'presentationml/2006/main')+'" xmlns:a="'+officeDrawingNs+'" xmlns:r="'+officeRelationships+'">'+
    '<'+prefix+':nvPicPr><'+prefix+':cNvPr id="2" name="'+xml(title)+'"/><'+prefix+':cNvPicPr><a:picLocks noChangeAspect="1"/></'+prefix+':cNvPicPr>'+
    (word?'':'<p:nvPr/>')+'</'+prefix+':nvPicPr><'+prefix+':blipFill><a:blip r:embed="'+rel+'"/><a:stretch><a:fillRect/></a:stretch></'+prefix+':blipFill>'+
    '<'+prefix+':spPr><a:xfrm><a:off x="'+x+'" y="'+y+'"/><a:ext cx="'+cx+'" cy="'+cy+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></'+prefix+':spPr></'+prefix+':pic>';
  return word?'<a:graphic xmlns:a="'+officeDrawingNs+'"><a:graphicData uri="'+picture+'">'+shape+'</a:graphicData></a:graphic>':shape;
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
    const image=item.chartImage?await renderOfficeChartImage(item.chartImage):null;
    const isTable = !image && (item.kind==='table' || item.kind==='kpi');
    const slideSize = !word && first(content,p,'sldSz');
    const frameWidth = Math.round(Number(slideSize?.getAttribute?.('cx') || 12192000)*0.88);
    let graphic,imageRel;
    if(image){
      const path=root+'/media/chart'+uid+'.png';
      put(path,image.bytes);
      const tag=types.createElementNS(types.documentElement.namespaceURI,'Override');
      tag.setAttribute('PartName','/'+path);tag.setAttribute('ContentType','image/png');types.documentElement.append(tag);
      imageRel=link(slideRels,'image',(word?'':'../')+path.slice(root.length+1));
    }else if (isTable) {
      graphic = reportTableXml(item,word,frameWidth);
    } else {
      let chartData=item.chartData;
      if(!chartData){
        const spreadsheet=lib.utils.book_new();
        lib.utils.book_append_sheet(spreadsheet,lib.utils.aoa_to_sheet(item.matrix),'Data');
        chartData=lib.write(spreadsheet,{type:'array',bookType:'xlsx'});
      }
      put(root+'/embeddings/'+workbook,chartData);
      override(root+'/embeddings/'+workbook,'spreadsheetml.sheet');
      put(root+'/charts/'+chart,item.chartXml || reportChartXml(item,c,drawing,lib));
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
      const height=Math.round(image?width/image.aspect:width*.56);
      if(image)graphic=reportPictureXml(true,imageRel,item.title,width,height);
      const paragraph = fragment(isTable ? graphic : '<w:p xmlns:w="'+w+'" xmlns:wp="'+wp+'"><w:r><w:drawing><wp:inline><wp:extent cx="'+width+'" cy="'+height+'"/><wp:docPr id="'+(++drawingId)+'" name="'+xml(item.title)+'"/><wp:cNvGraphicFramePr/>'+graphic+'</wp:inline></w:drawing></w:r></w:p>');
      body.insertBefore(content.importNode(paragraph,true),sect || null);
    } else {
      const path = 'ppt/slides/slide'+(++slideNumber)+'.xml';
      link(slideRels,'slideLayout',layoutPath);
      const size=first(content,p,'sldSz'), width=Number(size?.getAttribute('cx') || 12192000), height=Number(size?.getAttribute('cy') || 6858000);
      const box='<p:xfrm><a:off x="'+Math.round(width*.06)+'" y="'+Math.round(height*.08)+'"/><a:ext cx="'+Math.round(width*.88)+'" cy="'+Math.round(height*.84)+'"/></p:xfrm>';
      const bg=item.chartXml && item.background?'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="'+item.background+'"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>':'';
      const pictureWidth=image?Math.min(Math.round(width*.88),Math.round(height*.84*image.aspect)):0;
      const pictureHeight=image?Math.round(pictureWidth/image.aspect):0;
      const shape=image?reportPictureXml(false,imageRel,item.title,pictureWidth,pictureHeight,Math.round((width-pictureWidth)/2),Math.round((height-pictureHeight)/2))
        :'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="'+xml(item.title)+'"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'+box+graphic+'</p:graphicFrame>';
      put(path,xmlHeader+'<p:sld xmlns:p="'+p+'" xmlns:a="'+drawing+'"><p:cSld>'+bg+'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'+shape+'</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>');
      override(path,'presentationml.slide+xml');write(relpath(path),slideRels);
      const slide=content.createElementNS(p,'p:sldId');
      const largest=Array.from(slideList.children).reduce((max,node)=>Math.max(max,Number(node.getAttribute('id')) || 0),255);
      slide.setAttribute('id',String(largest+1));slide.setAttributeNS(officeRelationships,'r:id',link(mainRels,'slide',path.slice(4)));slideList.append(slide);
    }
  }
  write('[Content_Types].xml',types);write(main,content);write(relpath(main),mainRels);
  return new Blob([CFB.write(archive,{type:'array',fileType:'zip',compression:true})],{type:officeMime+nativeExport[target.type][2]});
}

function reportChartXml(item,ns,drawing,lib,binding) {
  const [headers,...rows]=item.matrix, end=rows.length+1;
  const scatter=item.kind==='scatter', donut=item.kind==='pie', circular=donut || item.kind==='solidPie';
  const horizontal=['bar','stackBar','percentBar'].includes(item.kind);
  const stock=item.kind==='candlestick',bubble=item.kind==='bubble',combo=item.kind==='combo',waterfall=item.kind==='waterfall';
  const grouping=reportPercentStack(item.kind)?'percentStacked':
    ['stack','stackBar','stackArea','waterfall'].includes(item.kind)?'stacked':'standard';
  const numberFormat=({Percent:'0.00%',USD:'"$"#,##0.00',EUR:'"€"#,##0.00',Integer:'#,##0'})[item.format] || 'General';
  const axisFormat=reportPercentStack(item.kind)?'0%':numberFormat;
  const source = binding ? "'"+binding.sheet.replaceAll("'","''")+"'" : 'Data';
  const letterAt = i => lib.utils.encode_col(binding?.columns?.[i] ?? i);
  function reference(col,numeric) {
    const letter=letterAt(col), tag=numeric?'num':'str';
    const points=rows.map((row,i)=>{
      const value=numeric && col===0 ? chartNumber(row[col]) : row[col];
      return value===null || value===undefined ? '' : '<c:pt idx="'+i+'"><c:v>'+xml(value)+'</c:v></c:pt>';
    }).join('');
    return '<c:'+tag+'Ref><c:f>'+xml(source)+'!$'+letter+'$2:$'+letter+'$'+end+'</c:f><c:'+tag+'Cache>'+(numeric?'<c:formatCode>'+xml(col===0?'General':numberFormat)+'</c:formatCode>':'')+'<c:ptCount val="'+rows.length+'"/>'+points+'</c:'+tag+'Cache></c:'+tag+'Ref>';
  }
  const series=headers.slice(1).map((name,index)=>{
    if(bubble && index%2===1)return '';
    const col=letterAt(index+1);
    let style='';
    if(item.colors?.length && item.colors.every(reportHexColor)){
      const fill=i=>'<a:solidFill><a:srgbClr val="'+item.colors[i%item.colors.length].slice(1)+'"/></a:solidFill>';
      if(waterfall)style=index<2?'<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>':'<c:spPr>'+fill(index<4?0:1)+'</c:spPr>';
      else if(stock)style='<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
      else if(circular)style=rows.map((_,i)=>'<c:dPt><c:idx val="'+i+'"/><c:spPr>'+fill(i)+'</c:spPr></c:dPt>').join('');
      else if(item.kind==='line' || item.kind==='radar' || combo && index===1)style='<c:spPr><a:ln>'+fill(index)+'</a:ln></c:spPr>';
      else if(scatter)style='<c:marker><c:symbol val="circle"/><c:spPr>'+fill(index)+'</c:spPr></c:marker>';
      else style='<c:spPr>'+fill(index)+'</c:spPr>';
    }
    return '<c:ser><c:idx val="'+index+'"/><c:order val="'+index+'"/><c:tx><c:strRef><c:f>'+xml(source)+'!$'+col+'$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>'+xml(name)+'</c:v></c:pt></c:strCache></c:strRef></c:tx>'+
      style+(scatter || bubble?'<c:xVal>'+reference(0,true)+'</c:xVal><c:yVal>'+reference(index+1,true)+'</c:yVal>'+(bubble?'<c:bubbleSize>'+reference(index+2,true)+'</c:bubbleSize>':''):'<c:cat>'+reference(0,false)+'</c:cat><c:val>'+reference(index+1,true)+'</c:val>')+'</c:ser>';
  });
  const type=({radar:'radar',bubble:'bubble',pie:'doughnut',solidPie:'pie',scatter:'scatter',area:'area',stackArea:'area',percentArea:'area',line:'line',candlestick:'stock'})[item.kind] || 'bar';
  const options=type==='bar'?'<c:barDir val="'+(horizontal?'bar':'col')+'"/><c:grouping val="'+(grouping==='standard'?'clustered':grouping)+'"/>':
    stock || bubble?'':type==='radar'?'<c:radarStyle val="marker"/>':type==='scatter'?'<c:scatterStyle val="marker"/>':circular?'<c:varyColors val="1"/>':'<c:grouping val="'+grouping+'"/>';
  const stockBar=(tag,color)=>'<c:'+tag+'><c:spPr><a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill></c:spPr></c:'+tag+'>';
  const stockColors=(item.colors || []).filter(reportHexColor).map(color=>color.slice(1));
  const afterSeries=stock?'<c:hiLowLines><c:spPr><a:ln><a:solidFill><a:srgbClr val="888888"/></a:solidFill></a:ln></c:spPr></c:hiLowLines><c:upDownBars><c:gapWidth val="80"/>'+
    stockBar('upBars',stockColors[0] || '8AB4FF')+stockBar('downBars',stockColors[1] || '6AD6B4')+'</c:upDownBars>':type==='bar'
    ? (item.kind==='histogram'?'<c:gapWidth val="0"/>':'')+(grouping!=='standard'?'<c:overlap val="100"/>':'')
    : donut?'<c:holeSize val="55"/>':'';
  const background=reportHexColor(item.background)?item.background.slice(1).toUpperCase():'111111';
  const [r,g,b]=background.match(/../g).map(hex=>parseInt(hex,16));
  const light=r*.299+g*.587+b*.114>150;
  const ink=light?'202020':'F2F2F2', muted=light?'454545':'CECECE', rule=light?'CDCDCD':'363636';
  const solid=color=>'<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
  const letters=(tag,size,color)=>'<a:'+tag+' sz="'+size+'">'+solid(color)+'<a:latin typeface="Arial"/></a:'+tag+'>';
  const textProperties=(size,color)=>'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'+letters('defRPr',size,color)+'</a:pPr><a:endParaRPr/></a:p></c:txPr>';
  const surface='<c:spPr>'+solid(background)+'<a:ln><a:noFill/></a:ln></c:spPr>';
  function axis(id,cross,tag,position) {
    const grid=id===2?'<c:majorGridlines><c:spPr><a:ln w="9525">'+solid(rule)+'</a:ln></c:spPr></c:majorGridlines>':'';
    return '<c:'+tag+'><c:axId val="'+id+'"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="'+position+'"/>'+grid+'<c:numFmt formatCode="'+xml(tag==='valAx' && id===2?axisFormat:'General')+'" sourceLinked="0"/>'+textProperties(1000,muted)+'<c:crossAx val="'+cross+'"/><c:crosses val="autoZero"/></c:'+tag+'>';
  }
  const title='<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'+letters('defRPr',1500,ink)+'</a:pPr><a:r>'+letters('rPr',1500,ink)+'<a:t>'+xml(item.title)+'</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/>'+textProperties(1500,ink)+'</c:title>';
  const axes=circular?'':axis(1,2,scatter || bubble?'valAx':'catAx',horizontal?'l':'b')+axis(2,1,'valAx',horizontal?'b':'l')+
    (combo && !item.sharedAxis?axis(3,4,'catAx','b').replace('<c:axPos','<c:delete val="1"/><c:axPos')+axis(4,3,'valAx','r'):'');
  const axisIds=(x,y)=>'<c:axId val="'+x+'"/><c:axId val="'+y+'"/>';
  const plot='<c:'+type+'Chart>'+options+(combo?series[0]:series.join(''))+afterSeries+(circular?'':axisIds(1,2))+'</c:'+type+'Chart>'+
    (combo?'<c:lineChart><c:grouping val="standard"/>'+series[1]+(item.sharedAxis?axisIds(1,2):axisIds(3,4))+'</c:lineChart>':'');
  const chartStyle=surface+textProperties(1100,muted);
  const external=binding?.internal?'':'<c:externalData r:id="rData"><c:autoUpdate val="0"/></c:externalData>';
  return xmlHeader+'<c:chartSpace xmlns:c="'+ns+'" xmlns:a="'+drawing+'" xmlns:r="'+officeRelationships+'"><c:chart>'+title+'<c:plotArea><c:layout/>'+plot+axes+surface+'</c:plotArea>'+(!stock && !waterfall && (bubble?headers.length>3:headers.length>2 || circular)?'<c:legend><c:legendPos val="b"/><c:layout/>'+textProperties(1000,muted)+'</c:legend>':'')+'<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>'+chartStyle+external+'</c:chartSpace>';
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
  return '<a:graphic xmlns:a="'+a+'"><a:graphicData uri="'+officeTableNs+'"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>'+
    ('<a:gridCol w="'+Math.floor(width/columns)+'"/>').repeat(columns)+'</a:tblGrid>'+
    rows.map(row=>'<a:tr h="330000">'+row.map(v=>'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>'+xml(v)+'</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>').join('')+'</a:tr>').join('')+'</a:tbl></a:graphicData></a:graphic>';
}

const officeDrawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const officeTableNs = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const officeChartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const officeSheetDrawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

function packageChartXml(chart, binding) {
  // officePackage supplies the XML declaration for each part.
  return reportChartXml(chart, officeChartNs, officeDrawingNs, {utils:{encode_col:columnName}}, binding).slice(xmlHeader.length);
}
function chartGraphic(rel) {
  return '<a:graphic xmlns:a="'+officeDrawingNs+'"><a:graphicData uri="'+officeChartNs+'"><c:chart xmlns:c="'+officeChartNs+'" xmlns:r="'+officeRelationships+'" r:id="'+rel+'"/></a:graphicData></a:graphic>';
}
function addWorksheetCharts(parts, sheet, sheets, sheetId) {
  if (!Array.isArray(sheet.charts) || !sheet.charts.length) return '';
  const charts = [], links = [], data = new Map();
  for (const spec of sheet.charts) {
    const source = sheets.find(s => s.name === spec.source);
    if (!source || !Array.isArray(spec.columns) || !spec.columns.length ||
        !spec.columns.every(c => Number.isInteger(c) && c >= 0 && c < source.rows[0].length)) continue;
    if (!data.has(source)) data.set(source, evaluateSheet(source.rows, sheets, source.name));
    const matrix = data.get(source).map((row, i) => spec.columns.map((c, n) =>
      i && n ? chartNumber(row[c]) : row[c]));
    const id = charts.length+1, name = 'sheet'+sheetId+'chart'+id+'.xml';
    parts['xl/charts/'+name] = [packageChartXml({...spec, matrix}, {sheet:source.name, columns:spec.columns, internal:true, dark:true}), 'drawingml.chart'];
    links.push(['rId'+id, 'chart', '../charts/'+name]);
    const [col,row,width,height] = spec.anchor.map(Number);
    if (![col,row,width,height].every(Number.isFinite)) throw Error('Invalid worksheet chart position.');
    charts.push('<xdr:oneCellAnchor><xdr:from><xdr:col>'+col+'</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>'+row+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'+
      '<xdr:ext cx="'+Math.round(width*9525)+'" cy="'+Math.round(height*9525)+'"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="'+(id+1)+'" name="'+xml(spec.title)+'"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'+
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'+chartGraphic('rId'+id)+'</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>');
  }
  if (!charts.length) return '';
  const drawing='drawing'+sheetId+'.xml';
  parts['xl/drawings/'+drawing]=['<xdr:wsDr xmlns:xdr="'+officeSheetDrawingNs+'" xmlns:a="'+officeDrawingNs+'">'+charts.join('')+'</xdr:wsDr>', 'drawing'];
  parts['xl/drawings/_rels/'+drawing+'.rels']=[relationships(links)];
  parts['xl/worksheets/_rels/sheet'+sheetId+'.xml.rels']=[relationships([['rDrawing','drawing','../drawings/'+drawing]])];
  return '<drawing r:id="rDrawing"/>';
}

// Positions use a 960 × 540 slide canvas. Text, shapes and charts remain native Office objects.
function composedOfficeSlide(items, slide, parts, links, font) {
  const emu = n => Math.round(Number(n) * 12700);
  const color = c => slideColor(c) || 'FFFFFF';
  return items.map((item,index) => {
    const id=index+10, {x,y,w,h}=item;
    if (![x,y,w,h].every(Number.isFinite)) throw Error('Invalid slide object position.');
    const geometry='<a:off x="'+emu(x)+'" y="'+emu(y)+'"/><a:ext cx="'+emu(w)+'" cy="'+emu(h)+'"/>';
    const name=xml(item.name || item.text?.slice(0,100) || item.kind);
    if(item.kind==='table'){
      const widths=item.widths.map(w=>'<a:gridCol w="'+emu(w)+'"/>').join('');
      const rows=item.matrix.map((row,i)=>'<a:tr h="'+emu(i?item.rowHeight:32)+'">'+row.map((v,j)=>{
        const fill=i===0?'262626':i%2?'161616':'101010';
        return '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="'+(i?1450:1300)+'"'+(!i || !j?' b="1"':'')+'><a:solidFill><a:srgbClr val="'+(i?'F4F6F5':'73DBC4')+'"/></a:solidFill><a:latin typeface="'+xml(item.font || font)+'"/></a:rPr><a:t>'+xml(v)+'</a:t></a:r></a:p></a:txBody><a:tcPr marL="90000" marR="65000" anchor="ctr"><a:solidFill><a:srgbClr val="'+fill+'"/></a:solidFill></a:tcPr></a:tc>';
      }).join('')+'</a:tr>').join('');
      return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="'+id+'" name="'+name+'"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>'+geometry+'</p:xfrm>'+
        '<a:graphic><a:graphicData uri="'+officeTableNs+'"><a:tbl><a:tblPr/><a:tblGrid>'+widths+'</a:tblGrid>'+rows+'</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
    }
    if (item.kind==='chart') {
      const basename='slide'+slide+'plot'+id, path='ppt/charts/'+basename+'.xml', rel='rPlot'+id;
      parts[path]=[packageChartXml(item.chart, {sheet:'Data',dark:true}),'drawingml.chart'];
      parts['ppt/embeddings/'+basename+'.xlsx']=[excelPackage({content:{worksheets:[{name:'Data',rows:item.chart.matrix}]}},{asBytes:true})];
      parts['ppt/charts/_rels/'+basename+'.xml.rels']=[relationships([['rData','package','../embeddings/'+basename+'.xlsx']])];
      links.push([rel,'chart','../charts/'+basename+'.xml']);
      return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="'+id+'" name="'+name+'"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>'+geometry+'</p:xfrm>'+chartGraphic(rel)+'</p:graphicFrame>';
    }
    const shape='<p:sp><p:nvSpPr><p:cNvPr id="'+id+'" name="'+name+'"/><p:cNvSpPr'+(item.kind==='text'?' txBox="1"':'')+'/><p:nvPr/></p:nvSpPr>'+
      '<p:spPr><a:xfrm>'+geometry+'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'+
      (item.fill?'<a:solidFill><a:srgbClr val="'+color(item.fill)+'"/></a:solidFill>':'<a:noFill/>')+'<a:ln><a:noFill/></a:ln></p:spPr>';
    if(item.kind!=='text') return shape+'</p:sp>';
    const size=Math.round(Math.max(6,Math.min(Number(item.size)||18,90))*100);
    const run='<a:rPr lang="en-US" sz="'+size+'"'+(item.bold?' b="1"':'')+'><a:solidFill><a:srgbClr val="'+color(item.color)+'"/></a:solidFill><a:latin typeface="'+xml(item.font || font)+'"/></a:rPr>';
    const paragraphs=String(item.text).split('\n').map(line=>'<a:p><a:r>'+run+'<a:t xml:space="preserve">'+xml(line)+'</a:t></a:r></a:p>').join('');
    return shape+'<p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>'+paragraphs+'</p:txBody></p:sp>';
  }).join('');
}

// Flat PivotTables built from a worksheet, with a shared-value cache so native editors can refresh them.
function worksheetPivotParts(sheets,parts,links,ns) {
  const caches=[];
  for(const [i,sheet] of sheets.entries()){
    const spec=sheet.pivot;
    if(!spec)continue;
    const source=sheets.find(s=>s.name===spec.source);
    const matrix=evaluateSheet(source.rows,sheets,source.name);
    const [headers,...rows]=matrix,id=caches.length+1;
    const values=headers.map((_,c)=>[...new Set(rows.map(row=>row[c]))]);
    const fields=values.map((items,c)=>{
      const numeric=items.every(v=>v!=='' && Number.isFinite(Number(v)));
      const attrs=numeric?' containsNumber="1" containsString="0" containsSemiMixedTypes="0"':'';
      return '<cacheField name="'+xml(headers[c])+'"><sharedItems count="'+items.length+'"'+attrs+'>'+items.map(v=>'<'+(numeric?'n':'s')+' v="'+xml(v)+'"/>').join('')+'</sharedItems></cacheField>';
    });
    const def='pivotCacheDefinition'+id+'.xml',records='pivotCacheRecords'+id+'.xml',table='pivotTable'+id+'.xml';
    const body=(name,inner,attrs='')=>'<'+name+' xmlns="'+ns+'" xmlns:r="'+officeRelationships+'" '+attrs+'>'+inner+'</'+name+'>';
    parts['xl/pivotCache/'+def]=[body('pivotCacheDefinition','<cacheSource type="worksheet"><worksheetSource ref="A1:'+columnName(headers.length-1)+matrix.length+'" sheet="'+xml(source.name)+'"/></cacheSource><cacheFields count="'+headers.length+'">'+fields.join('')+'</cacheFields>','r:id="records" recordCount="'+rows.length+'" createdVersion="3"'),'spreadsheetml.pivotCacheDefinition'];
    parts['xl/pivotCache/'+records]=[body('pivotCacheRecords',rows.map(row=>'<r>'+row.map((v,c)=>'<x v="'+values[c].indexOf(v)+'"/>').join('')+'</r>').join(''),'count="'+rows.length+'"'),'spreadsheetml.pivotCacheRecords'];
    parts['xl/pivotCache/_rels/'+def+'.rels']=[relationships([['records','pivotCacheRecords',records]])];
    const axis=values[spec.group];
    const pivotFields=headers.map((_,c)=>c===spec.group?'<pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="'+axis.length+'">'+axis.map((v,j)=>'<item x="'+j+'"/>').join('')+'</items></pivotField>':'<pivotField '+(spec.values.includes(c)?'dataField="1" ':'')+'showAll="0"/>');
    const inner='<location ref="A1:'+columnName(spec.values.length)+(axis.length+1)+'" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><pivotFields count="'+headers.length+'">'+pivotFields.join('')+'</pivotFields><rowFields count="1"><field x="'+spec.group+'"/></rowFields><colFields count="1"><field x="-2"/></colFields><dataFields count="'+spec.values.length+'">'+spec.values.map(c=>'<dataField name="'+xml('Sum of '+headers[c])+'" fld="'+c+'" subtotal="sum" numFmtId="4"/>').join('')+'</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1"/>';
    parts['xl/pivotTables/'+table]=[body('pivotTableDefinition',inner,'name="'+xml(spec.name)+'" cacheId="'+id+'" dataCaption="Values" rowGrandTotals="0" colGrandTotals="0" compact="0" compactData="0" outline="0"'),'spreadsheetml.pivotTable'];
    parts['xl/pivotTables/_rels/'+table+'.rels']=[relationships([['cache','pivotCacheDefinition','../pivotCache/'+def]])];
    const relPath='xl/worksheets/_rels/sheet'+(i+1)+'.xml.rels';
    const tableRel=relationships([['pivot','pivotTable','../pivotTables/'+table]]);
    if(parts[relPath])parts[relPath][0]=parts[relPath][0].replace('</Relationships>',tableRel.slice(tableRel.indexOf('>')+1));
    else parts[relPath]=[tableRel];
    links.push(['pivotCache'+id,'pivotCacheDefinition','pivotCache/'+def]);
    caches.push('<pivotCache cacheId="'+id+'" r:id="pivotCache'+id+'"/>');
  }
  return caches.length?'<pivotCaches>'+caches.join('')+'</pivotCaches>':'';
}
