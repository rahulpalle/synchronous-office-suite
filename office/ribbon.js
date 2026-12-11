// The catalog comes from this engine's own notebookbars, command descriptions and icon theme.
let officeCommandCatalog;
function loadOfficeCommandCatalog() {
  if (!officeCommandCatalog) officeCommandCatalog=fetch('runtime/ribbon.json').then(response=>{
    if (!response.ok) throw Error('Office command catalog unavailable.');
    return response.json();
  }).catch(error=>{officeCommandCatalog=undefined;throw error;});
  return officeCommandCatalog;
}
async function mountOfficeRibbon(moduleName, port, insertImage,installedFonts=[],onFirstReady,floatingForms=true) {
  const { modules, commands, palettes } = await loadOfficeCommandCatalog();
  const commandGroups = palettes[moduleName];
  // Window font enumeration is optional in the browser runtime. Keep the packaged
  // families available even when the window returns no font descriptors.
  const fonts = [...new Set([...officeFontFamilies, ...installedFonts])].sort((a,b) => a.localeCompare(b));
  const fontSizes=[8,9,10,11,12,14,16,18,20,24,28,32,36,48,60,72,96];
  const panes = modules[moduleName];
  const tabs = document.getElementById('tabs');
  const controls = document.getElementById('commands');
  function enableToolbarScroll(viewport,label) {
    const row=document.createElement('div');
    row.className='ribbon-scroll-row';
    viewport.before(row);
    function arrow(direction,icon,description) {
      const control=document.createElement('button');
      control.type='button';control.className='ribbon-scroll';control.hidden=true;
      control.title=description+' '+label;control.setAttribute('aria-label',control.title);
      control.setAttribute('aria-controls',viewport.id);control.append(parent.outlineIcon(icon));
      control.onclick=()=>viewport.scrollBy({left:direction*Math.max(90,viewport.clientWidth*.75)});
      return control;
    }
    const previous=arrow(-1,'previous','Scroll back through'),next=arrow(1,'next','Scroll forward through');
    row.append(previous,viewport,next);
    function refresh() {
      const overflow=viewport.scrollWidth>row.clientWidth+1;
      previous.hidden=next.hidden=!overflow;
      previous.disabled=viewport.scrollLeft<1;
      next.disabled=viewport.scrollLeft+viewport.clientWidth>=viewport.scrollWidth-1;
    }
    viewport.addEventListener('scroll',refresh,{passive:true});
    new ResizeObserver(refresh).observe(row);
    return refresh;
  }
  const refreshTabs=enableToolbarScroll(tabs,'tool groups');
  const refreshCommands=enableToolbarScroll(controls,'commands');
  const buttons = new Map();
  const browserCommands=new Set(['.uno:Print','.uno:NewWindow','.uno:RehearseTimings','.uno:FullScreen','.uno:Paste']);
  if(['swriter','scalc'].includes(moduleName)){
    browserCommands.add('.uno:PrintPreview');
  }
  const workspacePanels={
    scalc:['.uno:InputLineVisible','formula-strip'],
    simpress:['.uno:LeftPaneImpress','page-strip'],
    sdraw:['.uno:LeftPaneDraw','page-strip']
  };
  const [panelCommand,panelId]=workspacePanels[moduleName] || [];
  if(panelCommand)browserCommands.add(panelCommand);
  document.addEventListener('fullscreenchange',()=>{
    buttons.get('.uno:FullScreen')?.setAttribute('aria-pressed',String(Boolean(document.fullscreenElement)));
  });
  const drawingTools=new Set(['SelectObject','Rect','Ellipse','Line','LineArrowEnd','Text','DrawText','Polygon','Polygon_Unfilled','Bezier_Unfilled','Freeline','Freeline_Unfilled','Connector','BasicShapes.rectangle','BasicShapes.ellipse']);
  const formTools=new Set(['Label','Edit','CheckBox','RadioButton','ListBox','ComboBox','NumericField','CurrencyField',
    'PatternField','FormattedField','DateField','TimeField','Pushbutton','Imagebutton','ImageControl','FileControl','NavigationBar','Grid','GroupBox']);
  const nativeChoices = {
    '.uno:FontworkAlignment': [[0,'Left'],[1,'Center'],[2,'Right'],[4,'Stretch']],
    '.uno:FontworkCharacterSpacing': [[80,'Very tight'],[90,'Tight'],[100,'Normal'],[120,'Loose'],[150,'Very loose']],
    '.uno:ExtrusionDirection': [[135,'Top left'],[90,'Top'],[45,'Top right'],[180,'Left'],[0,'Center'],
      [-360,'Right'],[-135,'Bottom left'],[-90,'Bottom'],[-45,'Bottom right']],
    '.uno:ExtrusionDepth': [[0,'0 mm'],[1000,'10 mm'],[2500,'25 mm'],[5000,'50 mm'],[10000,'100 mm'],[338666.6,'Infinity']]
  };
  const drawingPalettes = new Set(['BasicShapes','SymbolShapes','ArrowShapes','StarShapes','CalloutShapes',
    'FlowChartShapes','ArrowsToolbox','LineToolbox','Objects3DToolbox','ConnectorToolbox'].map(name=>'.uno:'+name));
  const primary = ['Home', 'Insert', 'Text format', 'Table', 'Layout', 'Page', 'Draw', 'Arrange', 'Formulas', 'Data', 'References', 'Transitions', 'Animations', 'Slide Show', 'Review', 'View'];
  const secondary = Object.keys(panes).filter(name => !primary.includes(name));
  const more = document.createElement('select');
  const workspaceIcons={Cut:'cut',Copy:'copy',Paste:'paste',Undo:'undo',Redo:'redo',Bold:'bold',Italic:'italic',Underline:'underline',Strikeout:'strike',
    LeftPara:'left',CenterPara:'center',RightPara:'right',JustifyPara:'justify',AlignLeft:'left',AlignHorizontalCenter:'center',AlignRight:'right',AlignBlock:'justify',
    DefaultBullet:'bullets',DefaultNumbering:'numbered',IncrementIndent:'indent',DecrementIndent:'outdent',ResetAttributes:'clear',FormatPaintbrush:'paint',
    InsertSlide:'slidePlus',DuplicateSlide:'copy',DeleteSlide:'trash',InsertGraphic:'picture',InsertTable:'grid',InsertAnnotation:'chat',SearchDialog:'find',
    InsertHyperlink:'link',HyperlinkDialog:'link',Rect:'rectangle',Ellipse:'ellipse',Line:'line',Text:'type',DrawText:'type',AutoSum:'sum',
    DataSort:'sort',DataFilterAutoFilter:'filter',NumberFormatPercent:'percent',Sidebar:'panel',SlideChangeWindow:'slide',Presentation:'play',
    PresentationCurrentSlide:'play',BringToFront:'up',SendToBack:'down',ObjectAlignLeft:'left',ObjectAlignRight:'right',ShowAnnotations:'chat',
    InsertRowsBefore:'row',InsertColumnsBefore:'column',FormatGroup:'group',SubScript:'subscript',SuperScript:'superscript',
    WrapText:'wrapText',ToggleMergeCells:'mergeCells',SelectObject:'pointer',ConnectorToolbox:'connector',Connector:'connector',
    Freeline_Unfilled:'drawing',TextWrap:'wrapText',JumpToSpecificPage:'jumpToPage',OriginalSize:'originalSize',CalculateHard:'refresh',
    InsertContentControl:'richTextField',InsertPlainTextContentControl:'type',InsertCheckboxContentControl:'checkboxField',
    InsertDropdownContentControl:'dropdownField',InsertComboBoxContentControl:'comboField',InsertDateContentControl:'calendar',
    InsertPictureContentControl:'picture',ContentControlProperties:'sliders',
    LeftPaneDraw:'panel',LeftPaneImpress:'panel',DrawingLayout:'layout',InsertLayer:'addLayer',ModifyLayer:'editLayer',
    'BasicShapes.rectangle':'rectangle','BasicShapes.ellipse':'ellipse',AssignLayout:'layout',FormatArea:'fillColor',
    UnderlineDouble:'doubleUnderline',Overline:'overline',ChangeCaseToLower:'lowerCase',ChangeCaseToUpper:'upperCase',SmallCaps:'smallCaps',SelectAll:'selectAll',
    Grow:'textLarger',Shrink:'textSmaller',Shadowed:'textShadow',OutlineFont:'textOutline',CellVertTop:'verticalTop',CellVertCenter:'verticalMiddle',CellVertBottom:'verticalBottom',
    ParagraphDialog:'lineSpacing',ParaspaceIncrease:'verticalBottom',ParaspaceDecrease:'verticalTop',TextdirectionTopToBottom:'verticalType',
    TextdirectionLeftToRight:'type',ParaLeftToRight:'indent',ParaRightToLeft:'outdent',FontDialog:'type',SetDefault:'clear',
    DataDataPilotRun:'pivot',Insert:'sheet',InsertCell:'grid',InsertObjectChart:'chart',FunctionBox:'functionFx',Gallery:'picture',
    AddName:'tag',DefineName:'namedRange',VerticalText:'verticalType',Polygon_Unfilled:'polygon',Bezier_Unfilled:'curve',ArrowsToolbox:'arrowLine',
    DrawCaption:'message',LineToolbox:'drawing',BasicShapes:'shapes',SymbolShapes:'smile',ArrowShapes:'arrowLine',StarShapes:'star',
    CalloutShapes:'message',FlowChartShapes:'connector',InsertDraw:'shapes'};
  const homeOrder={
    swriter:['Bold','Italic','Underline','Strikeout','LeftPara','CenterPara','RightPara','JustifyPara','DefaultBullet','DefaultNumbering','IncrementIndent','DecrementIndent','InsertGraphic','InsertAnnotation'],
    scalc:['Bold','Italic','Underline','AlignLeft','AlignHorizontalCenter','AlignRight','WrapText','ToggleMergeCells','NumberFormatPercent','NumberFormatIncDecimals','NumberFormatDecDecimals','AutoSum','DataSort','DataFilterAutoFilter','InsertRowsBefore','InsertColumnsBefore'],
    simpress:['Cut','Copy','Paste','InsertSlide','DuplicateSlide','DeleteSlide','AssignLayout','Text','InsertGraphic','BasicShapes.rectangle','Bold','Italic','Underline','LeftPara','CenterPara','DefaultBullet','PresentationCurrentSlide'],
    sdraw:['SelectObject','Freeline_Unfilled','Line','BasicShapes.rectangle','BasicShapes.ellipse','Text','Cut','Copy','Paste','ConnectorToolbox','Polygon_Unfilled','Bezier_Unfilled','FormatArea','FormatLine','InsertGraphic','DistributeSelection']
  };
  let generation = 0;
  let paletteButtons;
  function watch(ids) {
    // Each command enables itself when the engine confirms its state. A slow
    // query for another button must not block a command that's already ready.
    controls.setAttribute('aria-busy','true');
    port.postMessage({kind:'watch',ids,generation:++generation});
  }
  let ribbonIds = [];
  let tableHint;
  let tableRequest;
  let pointerRequest=0;
  let insertingSheetShape=false;
  if(moduleName==='scalc'){
    canvas.addEventListener('dblclick',()=>{insertingSheetShape=false;},true);
    canvas.addEventListener('keydown',event=>{
      if(event.key==='F2' || (event.key.length===1 && !event.ctrlKey && !event.metaKey && !event.altKey))insertingSheetShape=false;
    },true);
  }
  function activateTool(id,pointerTool) {
    if(moduleName==='scalc')insertingSheetShape=pointerTool && !['.uno:Text','.uno:DrawText','.uno:SelectObject'].includes(id);
    if(pointerTool)canvas.setAttribute('aria-busy','true');
    port.postMessage({kind:'command',id,generation,pointerTool,request:pointerTool ? ++pointerRequest : undefined});
  }
  function openCommandPalette(command) {
    const dialog = document.createElement('dialog');
    dialog.className = 'workspace-dialog command-palette';
    const title = commands[command][0].split(' (')[0];
    dialog.setAttribute('aria-label',title);
    const heading = document.createElement('h2');
    heading.textContent = title;
    const choices = document.createElement('div');
    choices.className = 'palette-choices';
    const close = document.createElement('button');
    close.textContent = 'Cancel';
    function closePalette() {
      if (!dialog.isConnected) return;
      if (dialog.open) dialog.close();
      dialog.remove();
      paletteButtons = null;
      watch(ribbonIds);
      canvas.focus();
    }
    close.onclick = closePalette;
    paletteButtons = new Map();
    for (const choice of commandGroups[command]) {
      const [label, png, id] = commands[choice];
      const option = document.createElement('button');
      option.type = 'button';
      option.disabled = true;
      option.dataset.command = id;
      option.title = label;
      if (png) {
        const icon = new Image();
        icon.src = 'data:image/png;base64,' + png;
        icon.alt = '';
        option.append(icon);
      }
      option.append(label.split(' (')[0]);
      option.onclick = () => {
        const pointerTool = drawingPalettes.has(command);
        activateTool(id,pointerTool);
        closePalette();
      };
      choices.append(option);
      paletteButtons.set(id,option);
    }
    dialog.append(heading, choices, close);
    document.body.append(dialog);
    dialog.oncancel = event => {event.preventDefault();closePalette();};
    dialog.onclose = closePalette;
    dialog.showModal();
    watch([...new Set([...ribbonIds,...paletteButtons.keys()])]);
  }
  function formatPicker(label,values,send) {
    const picker=document.createElement('select');picker.setAttribute('aria-label',label);picker.title=label;
    picker.className=label==='Font family' ? 'font-picker' : 'size-picker';
    picker.add(new Option(label==='Font family'?'Font':'Size',''));
    for (const value of values) picker.add(new Option(String(value),value));
    picker.onchange=()=>{canvas.focus();send(picker.value);};
    return picker;
  }
  function separator() {const line=document.createElement('span');line.className='command-separator';line.setAttribute('aria-hidden','true');return line;}
  function appendFontPickers(){
    controls.append(formatPicker('Font family',fonts,font=>port.postMessage({kind:'font-format',font})),
      formatPicker('Font size',fontSizes,size=>port.postMessage({kind:'font-format',size:Number(size)})),separator());
  }
  const colorOptions=document.createElement('div');
  colorOptions.className='ribbon-color-options';colorOptions.popover='auto';
  document.body.append(colorOptions);
  function colorPicker(label,glyph,initial,change,resetLabel='No fill') {
    const group=document.createElement('span');group.className='ribbon-color';
    const control=document.createElement('label');
    control.className='color-picker';control.title=label;
    const input=document.createElement('input');
    input.type='color';input.value=initial;input.setAttribute('aria-label',label);
    control.style.setProperty('--swatch',initial);
    const apply=value=>{
      if(value)input.value=value;
      control.style.setProperty('--swatch',value || 'transparent');
      canvas.focus();
      change(value);
    };
    input.onchange=()=>apply(input.value);
    control.append(parent.outlineIcon(glyph),input);
    const moreColors=document.createElement('button');moreColors.type='button';moreColors.className='color-options-trigger';
    moreColors.setAttribute('aria-label',label+' options');moreColors.title=label+' options';
    moreColors.setAttribute('aria-haspopup','dialog');moreColors.append(parent.outlineIcon('down'));
    moreColors.onclick=()=>{
      colorOptions.replaceChildren();colorOptions.setAttribute('role','dialog');colorOptions.setAttribute('aria-label',label+' options');
      const choose=(name,value)=>{
        const option=document.createElement('button');option.type='button';option.title=name;
        option.setAttribute('aria-label',name);
        if(value){option.className='color-sample';option.style.backgroundColor=value;}else option.textContent=name;
        option.onclick=()=>{colorOptions.hidePopover();apply(value);};return option;
      };
      const samples=document.createElement('div');samples.className='ribbon-color-samples';
      for(const [name,value] of [['Black','#000000'],['Gray','#808080'],['White','#ffffff'],['Red','#d44b48'],['Orange','#ee913f'],['Yellow','#ffdc62'],['Green','#41a66b'],['Blue','#4584db'],['Purple','#9a69ca'],['Pink','#de76a0']])samples.append(choose(name,value));
      colorOptions.append(samples,choose(resetLabel,null));colorOptions.showPopover();
      const rect=group.getBoundingClientRect();
      colorOptions.style.left=Math.max(4,Math.min(rect.left,innerWidth-colorOptions.offsetWidth-4))+'px';
      colorOptions.style.top=Math.max(4,Math.min(rect.bottom+4,innerHeight-colorOptions.offsetHeight-4))+'px';
      samples.firstElementChild.focus();
    };
    group.append(control,moreColors);return group;
  }
  function showFormulaReport(data) {
    const dialog = document.getElementById('formula-report');
    const summary = document.getElementById('formula-summary');
    const list = document.getElementById('formula-errors');
    list.replaceChildren();
    if (!data) summary.textContent = 'Recalculating workbook…';
    else if (data.failed) summary.textContent = 'The workbook could not be checked.';
    else {
      summary.textContent = data.total === 0 ? 'No formula errors found.' : data.total + ' formula error' + (data.total === 1 ? '' : 's') + (data.total > data.errors.length ? ' · first ' + data.errors.length + ' shown' : '');
      for (const error of data.errors) {
        let column = '';
        for (let i = error.col + 1; i; i = Math.floor((i - 1) / 26)) column = String.fromCharCode(65 + (i - 1) % 26) + column;
        const item = document.createElement('button');
        item.type = 'button';
        item.textContent = error.name + '!' + column + (error.row + 1) + ' · ' + error.message;
        const formula = document.createElement('code');
        formula.textContent = error.formula;
        item.append(formula);
        item.onclick = () => { dialog.close(); port.postMessage({ ...error, kind: 'show-cell' }); canvas.focus(); };
        list.append(item);
      }
    }
    if (!data && !dialog.open) dialog.showModal();
  }
  const insertDialog = document.getElementById('insert-content');
  const insertValue = document.getElementById('insert-value');
  const insertStatus = document.getElementById('insert-status');
  const insertCommit = document.getElementById('insert-commit');
  let insertMode;
  const notation = document.getElementById('equation-notation');
  const latexTemplates = {
    Fraction:'\\frac{a}{b}', 'Square root':'\\sqrt{x}', Power:'x^{n}',
    Sum:'\\sum_{i=1}^{n} i', Integral:'\\int_{a}^{b} f(x)\\,dx',
    Matrix:'\\begin{pmatrix}a & b \\\\ c & d\\end{pmatrix}', 'Nth root':'\\sqrt[n]{x}',
    Limit:'\\lim_{x\\to 0} f(x)', Product:'\\prod_{i=1}^{n} a_i',
    Derivative:'\\frac{df}{dx}', 'Partial derivative':'\\frac{\\partial f}{\\partial x}',
    'Binomial coefficient':'\\binom{n}{k}', Vector:'\\vec{v}',
    'Quadratic formula':'x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}'
  };
  notation.onchange = () => {
    const latex = notation.value === 'latex';
    document.getElementById('insert-label').textContent = latex ? 'LaTeX equation' : 'Equation in StarMath notation';
    insertValue.placeholder = latex ? latexTemplates.Fraction : 'x = {a} over {b}';
    insertStatus.textContent = '';
    insertValue.focus();
  };
  function browseCharacters(choices) {
    const ranges = [
      ['Math operators',0x2200,0x22ff],['Arrows',0x2190,0x21ff],['Greek',0x370,0x3ff],
      ['Latin supplement',0xa1,0xff],['Extended Latin',0x100,0x24f],['Cyrillic',0x400,0x4ff],
      ['Currency',0x20a0,0x20c0],['Letterlike symbols',0x2100,0x214f],['Superscripts and subscripts',0x2070,0x209f],
      ['Number forms',0x2150,0x218f],['Technical symbols',0x2300,0x23ff],['Miscellaneous symbols',0x2600,0x26ff],
      ['Math letters and digits',0x1d400,0x1d7ff]
    ];
    const block = document.createElement('select');
    block.setAttribute('aria-label','Character group');
    ranges.forEach(([label],index)=>block.add(new Option(label,index)));
    const grid = document.createElement('div');
    grid.className = 'character-grid';
    let offset = 0;
    function change(label, delta) {
      const control = document.createElement('button');
      control.type = 'button';
      control.textContent = label;
      control.onclick = () => {offset += delta; paint();};
      return control;
    }
    const previous = change('Previous',-48), next = change('Next',48);
    function paint() {
      const [,start,end] = ranges[block.selectedIndex];
      grid.replaceChildren();
      previous.disabled = offset === 0;
      next.disabled = start + offset + 48 > end;
      for (let code = start+offset; code <= Math.min(start+offset+47,end); code++) {
        const glyph = document.createElement('button');
        const value = String.fromCodePoint(code);
        glyph.type = 'button';
        glyph.textContent = value;
        glyph.title = 'U+' + code.toString(16).toUpperCase().padStart(4,'0');
        glyph.setAttribute('aria-label',value+' '+glyph.title);
        glyph.onclick = () => {insertValue.value=value; insertValue.focus();};
        grid.append(glyph);
      }
    }
    block.onchange = () => {offset=0;paint();};
    choices.replaceChildren(block,grid,previous,next);
    paint();block.focus();
  }
  function openInsertion(mode) {
    insertMode = mode;
    const math = mode === 'equation';
    notation.hidden = !math;
    notation.value = 'starmath';
    const comment = mode === 'comment';
    const commentValue = document.getElementById('comment-value');
    commentValue.value = '';
    commentValue.hidden = !comment;
    commentValue.required = comment;
    insertValue.hidden = comment;
    insertValue.required = !comment;
    const label = document.getElementById('insert-label');
    label.hidden = comment;
    insertCommit.textContent = comment ? 'Add comment' : 'Insert';
    document.getElementById('insert-title').textContent = comment ? 'Add comment' : math ? 'Insert equation' : 'Insert symbol';
    document.getElementById('insert-label').textContent = math ? 'Equation in StarMath notation' : 'Symbol or special character';
    insertValue.value = '';
    insertValue.maxLength = math ? 2048 : 32;
    insertValue.placeholder = math ? 'x = {a} over {b}' : 'Type or choose a symbol';
    insertStatus.textContent = '';
    insertCommit.disabled = false;
    const choices = document.getElementById('insert-choices');
    choices.replaceChildren();
    choices.hidden = comment;
    choices.className = math ? 'equations' : 'symbols';
    choices.setAttribute('aria-label', math ? 'Equation templates' : 'Common symbols');
    const options = math ? [
      ['Fraction','{a} over {b}'], ['Square root','sqrt {x}'], ['Power','x^{n}'],
      ['Sum','sum from {i=1} to {n} i'], ['Integral','int from {a} to {b} f(x) dx'],
      ['Matrix','left ( matrix {a # b ## c # d} right )'], ['Nth root','nroot {n} {x}'],
      ['Limit','lim from {x toward 0} f(x)'], ['Product','prod from {i=1} to {n} a_i'],
      ['Derivative','{d f} over {d x}'], ['Partial derivative','{partial f} over {partial x}'],
      ['Binomial coefficient','left ( binom {n} {k} right )'], ['Vector','vec v'],
      ['Quadratic formula','x = {-b +- sqrt {b^2 - 4 a c}} over {2 a}']
    ] : [
      ['Plus or minus','±'],['Multiply','×'],['Divide','÷'],['Not equal','≠'],['Approximately equal','≈'],
      ['Less than or equal','≤'],['Greater than or equal','≥'],['Infinity','∞'],['Pi','π'],['Alpha','α'],
      ['Beta','β'],['Delta','Δ'],['Omega','Ω'],['Degree','°'],['Right arrow','→'],['Copyright','©']
    ];
    for (const [label, value] of comment ? [] : options) {
      const option = document.createElement('button');
      option.type = 'button';
      option.textContent = math ? label : value;
      option.title = label;
      option.setAttribute('aria-label', label);
      option.onclick = () => { insertValue.value = math && notation.value === 'latex' ? latexTemplates[label] : value; insertValue.focus(); };
      choices.append(option);
    }
    if (mode === 'symbol') {
      const browse = document.createElement('button');
      browse.type = 'button';
      browse.className = 'browse-symbols';
      browse.textContent = 'More symbols…';
      browse.onclick = () => browseCharacters(choices);
      choices.append(browse);
    }
    if (math && moduleName !== 'swriter') port.postMessage({kind:'equation-selection'});
    insertDialog.showModal();
    (comment ? commentValue : insertValue).focus();
  }
  document.getElementById('insert-cancel').onclick = () => insertDialog.close();
  insertDialog.oncancel = event => { if (insertCommit.disabled) event.preventDefault(); };
  insertDialog.onclose = () => canvas.focus();
  document.getElementById('insert-form').onsubmit = async event => {
    event.preventDefault();
    const value = insertMode === 'comment' ? document.getElementById('comment-value').value : insertValue.value;
    if (!value.trim() || insertCommit.disabled) return;
    insertCommit.disabled = true;
    document.getElementById('insert-cancel').disabled = true;
    try {
      let mathML;
      if (insertMode === 'equation' && notation.value === 'latex') {
        await loadEquationRenderer();
        mathML = MathJax.tex2mml(value, {display:true});
        const parsed = new DOMParser().parseFromString(mathML,'application/xml');
        if (parsed.querySelector('parsererror,merror')) throw Error('Check the LaTeX equation.');
        if (mathML.length > 128000) throw Error('This equation is too large to insert.');
      }
      if (insertDialog.open) port.postMessage({kind:'insert-content', mode:insertMode, value, mathML});
    } catch (error) {
      insertStatus.textContent = error.message || 'Could not read the equation.';
      document.getElementById('insert-cancel').disabled = false;
      insertCommit.disabled = false;
    }
  };
  let activeTitle,previousTextTab,selectedTextShape=false;
  function select(title) {
    activeTitle=title;
    if(title!=='Text format'){previousTextTab=undefined;selectedTextShape=false;}
    buttons.clear();
    tableHint = null;
    controls.replaceChildren();
    for (const tab of tabs.querySelectorAll('[role="tab"]')) {
      const active=tab.textContent===title;
      tab.setAttribute('aria-selected',String(active));
      tab.tabIndex=active || (secondary.includes(title) && tab.textContent==='Home') ? 0 : -1;
    }
    more.value = secondary.includes(title) ? title : '';
    let ids = panes[title] || [];
    if(title==='Text format'){
      appendFontPickers();
      const frequent=['Bold','Italic','Underline','Strikeout','Color','CharBackColor','FormatArea','AlignLeft','AlignHorizontalCenter','AlignRight','AlignBlock','LeftPara','CenterPara','RightPara','JustifyPara','ParagraphDialog'];
      ids=[...new Set([...frequent.map(name=>'.uno:'+name).filter(id=>ids.includes(id)),...ids])].filter(id=>id!=='.uno:CharFontName' && id!=='.uno:FontHeight');
    }
    if(title==='Form' && !floatingForms){
      // Without the forms service the native designer draws empty boxes that disappear on save.
      ids=ids.filter(id=>id.includes('ContentControl') || id==='.uno:Validation');
    }
    if (title === 'Table') ids = [...new Set(['.uno:InsertTable', '.uno:TableDialog', ...ids])];
    if (moduleName === 'sdraw' && title === 'Draw') {
      ids = [...new Set(['.uno:SelectObject','.uno:Freeline_Unfilled',...ids])];
    }
    if (title === 'Insert') {
      for (const [mode,label] of [['symbol','Symbol'],['equation','Equation']]) {
        const tool = document.createElement('button');
        tool.type = 'button';
        tool.textContent = label;
        tool.setAttribute('aria-haspopup','dialog');
        tool.onclick = () => openInsertion(mode);
        controls.append(tool);
      }
      controls.append(separator());
      ids = [...new Set([...(panes.Table ? ['.uno:InsertTable'] : []), '.uno:InsertAnnotation', ...ids])];
      ids = ids.filter(id => !['.uno:CharmapControl','.uno:InsertObjectStarMath','.uno:InsertMath'].includes(id));
    }
    if(title==='Home') {
      const ordered=['Undo','Redo',...(homeOrder[moduleName] || [])].map(name=>'.uno:'+name).filter(id=>commands[id]);
      ids=[...new Set([...ordered,...ids])];
    }
    if (!parent.betaAccount && ((moduleName==='scalc' && title==='Data') || (moduleName==='simpress' && title==='Animations'))) {
      const timeline=moduleName==='simpress',tool=document.createElement('button');
      tool.type='button';tool.textContent=timeline?'Animation timeline':'Power Query M editor';tool.setAttribute('aria-haspopup','dialog');
      tool.onclick=()=>notify({kind:'file-action',action:timeline?'timeline':'power-query'});controls.append(tool,separator());
    }
    if (moduleName === 'simpress' && title === 'Transitions') {
      const effects = document.createElement('select');
      effects.setAttribute('aria-label', 'Apply transition to current slide');
      effects.add(new Option('Apply transition…', ''));
      for (const effect of ['None', 'Fade', 'Wipe', 'Push', 'Dissolve']) effects.add(new Option(effect, effect));
      effects.onchange = () => {
        if (effects.value) port.postMessage({ kind: 'transition', effect: effects.value });
        effects.value = '';
        canvas.focus();
      };
      controls.append(effects);
    }
    if(moduleName==='scalc' && title==='Data'){
      const goal=document.createElement('button');goal.type='button';goal.textContent='Goal Seek';
      goal.setAttribute('aria-haspopup','dialog');goal.onclick=()=>updateNavigation?.({kind:'open-goal-seek'});controls.append(goal);
    }
    if (moduleName === 'scalc' && title === 'Formulas') {
      const library = document.createElement('button');
      library.type = 'button';
      library.append(parent.outlineIcon('find'),'Function library');
      library.setAttribute('aria-haspopup','dialog');
      library.onclick = () => updateNavigation?.({kind:'browse-functions'});
      const check = document.createElement('button');
      check.type = 'button';
      check.textContent = 'Check formulas';
      check.onclick = () => { showFormulaReport(); port.postMessage({ kind: 'check-formulas' }); };
      controls.append(library,check);
    }
    if (title==='View') {
      if(moduleName==='swriter'){
        const outline=document.createElement('button');
        outline.type='button';outline.textContent='Document outline';
        outline.setAttribute('aria-controls','document-outline');
        outline.setAttribute('aria-expanded',String(!document.getElementById('document-outline').hidden));
        outline.onclick=()=>updateNavigation?.({kind:'toggle-outline'});controls.append(outline);
      }
      const zoom=document.createElement('select');
      zoom.title='Zoom';zoom.setAttribute('aria-label','Zoom');
      zoom.add(new Option('Zoom…',''));
      if (moduleName==='swriter') {zoom.add(new Option('Fit page width','width'));zoom.add(new Option('Fit page','page'));}
      for (const percent of [50,75,100,125,150,200]) zoom.add(new Option(percent+'%',String(percent)));
      zoom.onchange=()=>{if(zoom.value)port.postMessage({kind:'zoom',value:zoom.value});zoom.value='';canvas.focus();};
      controls.append(zoom);
    }
    if (moduleName === 'simpress' && title === 'Slide Show') {
      const animated = document.createElement('button');
      animated.type = 'button';
      animated.textContent = 'Play with animations';
      animated.onclick = startAnimatedShow;
      const notes = document.createElement('button');
      notes.type = 'button';
      notes.textContent = 'Present with notes';
      notes.onclick = () => startSlideShow(false, false);
      controls.append(animated,notes);
      if(canRecordSlides){
        const record=document.createElement('button');
        record.type='button';record.textContent='Record slide show';
        record.onclick=()=>startSlideShow(false,false,false,true);
        controls.append(record);
      }
    }
    ids.forEach((command, index) => {
      const [nativeLabel, png, id] = commands[command];
      const pencil = moduleName === 'sdraw' && id === '.uno:Freeline_Unfilled';
      const label = pencil ? 'Pencil' : nativeLabel;
      if (buttons.has(id)) return;
      if (nativeChoices[id]) {
        const picker = document.createElement('select');
        picker.title = label;
        picker.setAttribute('aria-label',label);
        picker.dataset.command = id;
        picker.disabled = true;
        picker.add(new Option(label,''));
        for (const [value, name] of nativeChoices[id]) picker.add(new Option(name,String(value)));
        picker.onchange = () => {
          if (picker.value !== '') port.postMessage({kind:'command', id, generation, value:Number(picker.value)});
          canvas.focus();
        };
        buttons.set(id,picker);
        controls.append(picker);
        return;
      }
      if (['.uno:BackgroundColor','.uno:Color','.uno:CharBackColor'].includes(id)) {
        const foreground=id==='.uno:Color',highlight=id==='.uno:CharBackColor';
        const picker = colorPicker(foreground?'Text color':highlight?'Highlight color':label,foreground?'textColor':highlight?'paint':'fillColor',foreground?'#ffffff':'#333333',
          color=>port.postMessage({kind:'command',id,generation,color}),foreground?'Automatic text color':highlight?'No highlight':'No fill');
        const input = picker.querySelector('input');
        input.disabled = true;
        buttons.set(id,input);
        controls.append(picker);
        return;
      }
      if (id === '.uno:AssignLayout' && moduleName === 'simpress') {
        const layouts = [[20,'Blank'],[0,'Title slide'],[1,'Title and content'],[3,'Title and two content areas'],
          [19,'Title only'],[32,'Centered text'],[15,'Two content areas beside one'],[12,'One content area beside two'],
          [16,'Two content areas above one'],[14,'Stacked content'],[18,'Four content areas'],[34,'Six content areas'],
          [27,'Vertical title and stacked content'],[28,'Vertical title and content'],[29,'Title and vertical content'],
          [30,'Title and two vertical content areas']];
        const picker = document.createElement('select');
        picker.setAttribute('aria-label','Slide layout');
        picker.title = 'Slide layout';
        picker.disabled = true;
        picker.add(new Option('Slide layout…',''));
        for (const [value, text] of layouts) picker.add(new Option(text,String(value)));
        picker.onchange = () => {
          if (picker.value) port.postMessage({kind:'command',id,generation,layout:Number(picker.value)});
          canvas.focus();
        };
        buttons.set(id,picker);
        controls.append(picker);
        return;
      }
      const button = document.createElement('button');
      button.type = 'button';
      button.disabled = !browserCommands.has(id);
      if(id===panelCommand) {
        button.setAttribute('aria-controls',panelId);
        button.setAttribute('aria-pressed',String(!document.getElementById(panelId).hidden));
      }
      if (id === '.uno:FullScreen') {
        button.disabled = !document.fullscreenEnabled;
        button.setAttribute('aria-pressed',String(Boolean(document.fullscreenElement)));
      }
      button.dataset.command = id;
      button.title = id === '.uno:TableDialog' ? 'Table properties, borders, and shading' : label;
      button.setAttribute('aria-label', label);
      if(title==='Home' && (moduleName==='sdraw' ? id==='.uno:Text' : index===2)){controls.append(separator());appendFontPickers();}
      const glyph=workspaceIcons[command.slice(5)];
      if(glyph) button.append(parent.outlineIcon(glyph));
      else if (png) {
        const icon = new Image();
        icon.src = 'data:image/png;base64,' + png;
        icon.alt = '';
        button.append(icon);
      }
      if (pencil || (!glyph && !png) || (ids.length < 5 && title!=='Home')) button.append(label);
      if (commandGroups[command] || id === '.uno:InsertTable') button.setAttribute('aria-haspopup','dialog');
      button.addEventListener('mousedown',event=>{if(event.button===0)event.preventDefault();});
      button.addEventListener('click', async () => {
        if(moduleName==='sdraw' && (id==='.uno:InsertLayer' || id==='.uno:ModifyLayer')){
          return port.postMessage({kind:'read-layer',create:id==='.uno:InsertLayer'});
        }
        if(id==='.uno:Paste' && browserCommands.has(id))return pasteFromBrowser();
        if(id==='.uno:RenameTable' && moduleName==='scalc')return updateNavigation?.({kind:'rename-sheet-prompt'});
        if(id===panelCommand) {
          const strip=document.getElementById(panelId);
          strip.hidden=!strip.hidden;
          button.setAttribute('aria-pressed',String(!strip.hidden));
          window.dispatchEvent(new Event('resize'));
          canvas.focus();
          return;
        }
        if(['.uno:CompareDocuments','.uno:MergeDocuments'].includes(id) && ['swriter','scalc'].includes(moduleName))
          return chooseReviewFile(moduleName,id,generation);
        if (id === '.uno:FullScreen') {
          try {
            if (document.fullscreenElement) await document.exitFullscreen();
            else await document.documentElement.requestFullscreen();
          } catch { document.getElementById('editor-feedback').textContent='The browser could not switch full screen.'; }
          return;
        }
        if (id === '.uno:Print' || (id==='.uno:PrintPreview' && browserCommands.has(id))) return notify({kind:'file-action',action:'print'});
        if (id === '.uno:NewWindow') return notify({kind:'file-action',action:'new-window'});
        if (id === '.uno:Presentation' || id === '.uno:PresentationCurrentSlide') return startSlideShow(id.endsWith('CurrentSlide'));
        if (id === '.uno:RehearseTimings') return startSlideShow(false,false,true);
        if (id === '.uno:Validation') return port.postMessage({kind:'read-validation'});
        if (id === '.uno:InsertGraphic') return insertImage();
        if (id === '.uno:InsertAnnotation') return openInsertion('comment');
        if (id === '.uno:CharmapControl') return openInsertion('symbol');
        if (id === '.uno:InsertObjectStarMath' || id === '.uno:InsertMath') return openInsertion('equation');
        if (commandGroups[command]) return openCommandPalette(command);
        if (id === '.uno:InsertTable') {
          const size = await chooseTableSize({advanced:true,insert:dimensions=>new Promise((resolve,reject)=>{
            tableRequest = {resolve,reject};
            port.postMessage({kind:'command', id, generation, dimensions});
          })});
          canvas.focus();
          if (size?.advanced) port.postMessage({kind:'command', id, generation});
          return;
        }
        canvas.focus();
        const pointerTool=drawingTools.has(id.slice(5)) || (title==='Form' && formTools.has(id.slice(5)));
        activateTool(id,pointerTool);
      });
      buttons.set(id, button);
      controls.append(button);
      if (title === 'Table' && id === '.uno:InsertTable') {
        tableHint = document.createElement('span');
        tableHint.className = 'table-selection-hint';
        tableHint.textContent = 'Select an editable table cell to change rows and columns.';
        tableHint.hidden = true;
        controls.append(tableHint);
      }
      if(title==='Home' && id==='.uno:Underline' && ['swriter','scalc'].includes(moduleName)) {
        const applyColor = property => value => port.postMessage({kind:'selection-color',property,value});
        controls.append(colorPicker('Text color','textColor','#ffffff',applyColor('CharColor'),'Automatic text color'),
          moduleName==='scalc' ? colorPicker('Cell fill','fillColor','#333333',applyColor('CellBackColor')) : colorPicker('Highlight color','paint','#454545',applyColor('CharBackColor'),'No highlight'),separator());
      }
    });
    ribbonIds = [...buttons.keys()].filter(id=>!browserCommands.has(id));
    // Draw exposes the individual distribution actions even when its desktop popup has no dispatch.
    if (buttons.has('.uno:DistributeSelection') && commandGroups['.uno:DistributeSelection']) {
      ribbonIds=ribbonIds.filter(id=>id!=='.uno:DistributeSelection');
      ribbonIds.push('.uno:DistributeHorzLeft');
    }
    if(title==='Home' || title==='Text format') ribbonIds.push('.uno:CharFontName','.uno:FontHeight');
    watch(ribbonIds);
    controls.scrollLeft=0;
    requestAnimationFrame(()=>{refreshTabs();refreshCommands();});
    window.dispatchEvent(new Event('resize'));
  }
  for (const title of primary.filter(title => title === 'Home' || panes[title]?.length)) {
    const tab = document.createElement('button');
    tab.type = 'button';
    tab.setAttribute('role','tab');
    tab.setAttribute('aria-controls','commands');
    tab.textContent = title;
    tab.onclick = () => select(title);
    tab.onkeydown = event => {
      const primaryTabs=Array.from(tabs.querySelectorAll('[role="tab"]'));
      const index=primaryTabs.indexOf(tab),count=primaryTabs.length;
      const positions={Home:0,End:count-1,ArrowRight:(index+1)%count,ArrowLeft:(index+count-1)%count};
      if(!Object.hasOwn(positions,event.key))return;
      event.preventDefault();
      const next=primaryTabs[positions[event.key]];
      next.focus();
      next.click();
    };
    tabs.append(tab);
  }
  {
    more.setAttribute('aria-label', 'More tool groups');
    more.add(new Option('More tools', ''));
    for (const title of secondary) more.add(new Option(title, title));
    let desktop=false;
    const advanced=new Option('Show desktop menus','desktop');more.add(advanced);
    more.onchange=()=>{
      if (more.value!=='desktop') return select(more.value || 'Home');
      desktop=!desktop;advanced.textContent=desktop?'Hide desktop menus':'Show desktop menus';
      port.postMessage({kind:'desktop-controls',show:desktop});more.value='';
    };
    tabs.append(more);
  }
  document.getElementById('ribbon').hidden = false;
  select('Home');
  return data => {
    if(data.kind==='text-format-context'){
      // Calc also shows its text toolbar when a newly drawn shape is selected.
      if(!insertingSheetShape && panes['Text format'] && activeTitle!=='Text format'){
        previousTextTab=activeTitle;
        select('Text format');
      }
      return;
    }
    if (data.kind === 'navigation-state') {
      if(moduleName==='scalc' && previousTextTab && activeTitle==='Text format'){
        if(data.address==='')selectedTextShape=true;
        else if(selectedTextShape && data.address)select(previousTextTab);
      }
      const picker = buttons.get('.uno:AssignLayout');
      if (picker && data.layout !== undefined) picker.value = String(data.layout);
      return;
    }
    if (data.kind === 'table-result') {
      if (data.error) tableRequest?.reject(Error(data.error));
      else tableRequest?.resolve();
      tableRequest = null;
      return;
    }
    if (data.kind === 'watch-ready') {
      if (data.generation === generation) {
        controls.setAttribute('aria-busy','false');
        refreshCommands();
        onFirstReady?.();
        onFirstReady=undefined;
      }
      return;
    }
    if (data.kind === 'equation-selection') {
      if (data.source && insertDialog.open && insertMode === 'equation' && notation.value === 'starmath' && !insertValue.value) {
        insertValue.value = data.source;
        document.getElementById('insert-title').textContent = 'Edit equation';
        insertCommit.textContent = 'Update';
      }
      return;
    }
    if (data.kind === 'insertion-result') {
      document.getElementById('insert-cancel').disabled = false;
      insertCommit.disabled = false;
      if (data.error) insertStatus.textContent = data.error;
      else { insertDialog.close(); canvas.focus(); }
      return;
    }
    if (data.kind === 'formula-report') return showFormulaReport(data);
    if (data.kind === 'pointer-tool') {
      if(data.request===pointerRequest)canvas.setAttribute('aria-busy','false');
      return;
    }
    if (data.generation !== generation) return;
    if (data.id==='.uno:CharFontName' || data.id==='.uno:FontHeight') {
      const picker=controls.querySelector(data.id==='.uno:CharFontName'?'.font-picker':'.size-picker');
      if (picker) {
        picker.disabled=!data.enabled;
        const value=String(data.display ?? '');
        if (value && !Array.from(picker.options).some(option=>option.value===value)) picker.add(new Option(value,value));
        picker.value=value;
      }
      return;
    }
    const button = !paletteButtons && data.id==='.uno:DistributeHorzLeft' && buttons.has('.uno:DistributeSelection')
      ? buttons.get('.uno:DistributeSelection') : (paletteButtons || buttons).get(data.id);
    if (!button) return;
    if(button.type==='color'){
      const group=button.closest('.ribbon-color');
      group.hidden=data.supported===false;
      group.querySelector('.color-options-trigger').disabled=!data.enabled;
      button.disabled=!data.enabled;
      if(Number.isInteger(data.display)){
        const value=data.display>=0 && data.display<=0xffffff?'#'+data.display.toString(16).padStart(6,'0'):'transparent';
        if(value!=='transparent')button.value=value;
        button.parentElement.style.setProperty('--swatch',value);
      }
      return;
    }
    button.hidden = data.supported === false;
    button.disabled = !data.enabled;
    if (nativeChoices[data.id] && button.tagName === 'SELECT') {
      button.value = nativeChoices[data.id].some(([value])=>value === data.display) ? String(data.display) : '';
    }
    if (tableHint && data.id === '.uno:InsertRowsAfter') tableHint.hidden = data.enabled;
    if (data.id === '.uno:AssignLayout' && button.tagName === 'SELECT') button.value = String(data.display ?? '');
    if (typeof data.checked === 'boolean') button.setAttribute('aria-pressed', String(data.checked));
  };
}
