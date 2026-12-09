// Runs on the engine's UNO thread. No user-supplied commands are dispatched.
Module.zetajs.then(bridge => {
  const css = bridge.uno.com.sun.star;
  const desktop = css.frame.Desktop.create(bridge.getUnoComponentContext());
  const port = bridge.mainPort;
  const prop = (Name, Value) => new css.beans.PropertyValue({ Name, Value });
  let sheetCharts;
  const formats = {
    docx: ['swriter', 'Office Open XML Text'],
    xlsx: ['scalc', 'Calc MS Excel 2007 XML'],
    pptx: ['simpress', 'Impress MS PowerPoint 2007 XML'],
    odg: ['sdraw', 'draw8'], odt: ['swriter', 'writer8'],
    ods: ['scalc', 'calc8'], odp: ['simpress', 'impress8'],
    doc: ['swriter','MS Word 97'], rtf: ['swriter','Rich Text Format'], xls: ['scalc','MS Excel 97'], ppt: ['simpress','MS PowerPoint 97']
  };
  let model;
  let copiedSlide;
  let functionDescriptions;
  let hasLookupFallbacks=false, checkedLookupRevision=-1;
  function compatibleFormula(formula) {
    const compiled=standaloneLookup(formula);
    if(compiled!==formula)hasLookupFallbacks=true;
    return compiled;
  }
  function setLookupArray(sheet,target,raw,compiled){
    const shape=lookupSpillShape(raw);
    if(!shape || raw===compiled)return false;
    const {Row:r,Column:c}=target.getCellAddress();
    if(c+shape.cols>sheet.getColumns().getCount() || r+shape.rows>sheet.getRows().getCount())
      throw Error('The lookup result extends beyond the worksheet.');
    const range=sheet.getCellRangeByPosition(c,r,c+shape.cols-1,r+shape.rows-1);
    if(sheet.isProtected())throw Error('Unprotect the sheet before inserting an array formula.');
    // A merged cell consumes neighboring addresses even when they contain no text.
    const merged=sheet.createCursorByRange(range);
    merged.collapseToMergedArea();
    const extent=merged.getRangeAddress();
    if(range.getIsMerged() || extent.StartRow!==r || extent.StartColumn!==c ||
      extent.EndRow!==r+shape.rows-1 || extent.EndColumn!==c+shape.cols-1)
      throw Error('Unmerge the cells where the lookup result would appear.');
    const contents=range.getFormulaArray();
    if(contents.some((row,y)=>row.some((formula,x)=>(x || y) && formula!=='')))
      throw Error('Clear the cells where the lookup result would appear.');
    // Convert the visible Excel syntax to Calc API syntax before creating the array.
    const original=target.getFormula();
    try{
      target.setPropertyValue('FormulaLocal',compiled);
      range.setArrayFormula(target.getFormula());
    }catch(error){target.setFormula(original);throw error;}
    return true;
  }
  function repairUnsupportedLookups(){
    if(!model || formats[extension][0]!=='scalc' || checkedLookupRevision===revision || model.isReadonly())return;
    const sheets=model.getSheets(),undo=model.getUndoManager();
    // Grid edits, imports and multi-cell pastes bypass the workspace formula
    // bar. Only read formula errors, and bound the size of each UNO transfer.
    undo.lock();
    try{
      for(const name of sheets.getElementNames()){
        const sheet=sheets.getByName(name);
        const errors=sheet.queryFormulaCells(css.sheet.FormulaResult.ERROR).getRangeAddresses();
        for(const range of errors){
          const width=range.EndColumn-range.StartColumn+1;
          const rowsPerBlock=Math.max(1,Math.floor(4096/width));
          for(let first=range.StartRow;first<=range.EndRow;first+=rowsPerBlock){
            const last=Math.min(range.EndRow,first+rowsPerBlock-1);
            const block=sheet.getCellRangeByPosition(range.StartColumn,first,range.EndColumn,last);
            for(const [r,row] of block.getFormulaArray().entries())for(const [c,formula] of row.entries()){
              if(!/\bxlookup\s*\(/i.test(formula) || formula.includes(lookupMarker))continue;
              const target=block.getCellByPosition(c,r);
              if(sheet.isProtected() && target.getPropertyValue('CellProtection').IsLocked)continue;
              const local=target.getPropertyValue('FormulaLocal');
              const compiled=compatibleFormula(local.replace(/^=com\.microsoft\.xlookup\(/i,'=XLOOKUP('));
              if(compiled!==local && compiled.includes(lookupMarker)){
                try{
                  if(!setLookupArray(sheet,target,local,compiled))target.setPropertyValue('FormulaLocal',compiled);
                }catch(error){port.postMessage({kind:'view-feedback',message:error.message || 'Could not expand the lookup result.'});}
              }
            }
          }
        }
      }
      checkedLookupRevision=revision;
    }finally{undo.unlock();}
  }
  let preserveStructureLock=false;
  function canChangeWorksheets(){
    return !preserveStructureLock && !model.isReadonly() && !model.isProtected();
  }
  function visibleWorksheets(sheets){
    return sheets.getElementNames().filter(name=>sheets.getByName(name).getPropertyValue('IsVisible'));
  }
  function changeWorksheet({kind,sheet,direction}){
    const sheets=model.getSheets();
    if(!canChangeWorksheets() || !sheets.hasByName(sheet))throw Error('This workbook does not allow changing this worksheet.');
    const visible=visibleWorksheets(sheets),index=visible.indexOf(sheet);
    if(index<0)throw Error('Choose a visible worksheet.');
    const controller=model.getCurrentController();
    const active=controller.getActiveSheet().getName();
    if(kind==='delete-sheet' || kind==='hide-sheet'){
      if(visible.length<2)throw Error('Keep at least one visible worksheet.');
      const remaining=active===sheet?visible[index+1] || visible[index-1]:active;
      if(kind==='delete-sheet')sheets.removeByName(sheet);
      else{
        if(active===sheet)controller.setActiveSheet(sheets.getByName(remaining));
        sheets.getByName(sheet).setPropertyValue('IsVisible',false);
      }
      if(controller.getActiveSheet().getName()!==remaining)controller.setActiveSheet(sheets.getByName(remaining));
      return;
    }
    const names=sheets.getElementNames();
    if(kind==='move-sheet'){
      if(direction!==-1 && direction!==1)throw Error('Choose a worksheet move direction.');
      const neighbor=visible[index+direction];
      if(neighbor){
        sheets.moveByName(sheet,names.indexOf(neighbor)+(direction===1?1:0));
        if(controller.getActiveSheet().getName()!==active)controller.setActiveSheet(sheets.getByName(active));
      }
      return;
    }
    const used=new Set(names.map(name=>name.toLowerCase()));
    let copy,number=1;
    do{
      const suffix=number===1?' (copy)':' (copy '+number+')';
      copy=sheet.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
      number++;
    }while(used.has(copy.toLowerCase()));
    sheets.copyByName(sheet,copy,names.indexOf(sheet)+1);
    controller.setActiveSheet(sheets.getByName(copy));
  }
  function reorderWorksheet({sheet,target,after}){
    const sheets=model.getSheets(),visible=visibleWorksheets(sheets);
    if(!canChangeWorksheets() || !visible.includes(sheet) || !visible.includes(target) || typeof after!=='boolean')
      throw Error('Choose two visible worksheets in an unlocked workbook.');
    const names=sheets.getElementNames(),from=names.indexOf(sheet),to=names.indexOf(target)+Number(after);
    if(sheet===target || to===from || to===from+1)return;
    const controller=model.getCurrentController(),active=controller.getActiveSheet().getName();
    sheets.moveByName(sheet,to);
    if(controller.getActiveSheet().getName()!==active)controller.setActiveSheet(sheets.getByName(active));
  }
  function unhideWorksheets(names){
    const sheets=model.getSheets();
    if(!canChangeWorksheets() || !Array.isArray(names) || !names.length ||
      !names.every(name=>sheets.hasByName(name) && !sheets.getByName(name).getPropertyValue('IsVisible')))
      throw Error('Choose hidden worksheets in an unlocked workbook.');
    for(const name of new Set(names))sheets.getByName(name).setPropertyValue('IsVisible',true);
  }
  function setWorksheetAppearance(data){
    const sheets=model.getSheets();
    if(model.isReadonly() || !visibleWorksheets(sheets).includes(data.sheet))throw Error('Choose an editable worksheet.');
    const sheet=sheets.getByName(data.sheet);
    if(data.kind==='sheet-color'){
      if(!canChangeWorksheets() || data.color!==null && !/^#[a-f0-9]{6}$/i.test(data.color))throw Error('Choose a tab color in an unlocked workbook.');
      const value=data.color===null?-1:parseInt(data.color.slice(1),16);
      sheet.setPropertyValue('TabColor',new bridge.Any(bridge.type.long,value));
    }else if(data.kind==='protect-sheet'){
      if(!sheet.isProtected())sheet.protect(data.password);
    }else if(sheet.isProtected()){
      try {sheet.unprotect(data.password);}catch {throw Error('The worksheet password is incorrect.');}
    }
  }
  function worksheetDetails(sheets,names){
    return Object.fromEntries(names.map(name=>{
      const sheet=sheets.getByName(name),color=sheet.getPropertyValue('TabColor');
      return [name,{color:Number.isInteger(color) && color>=0 && color<=0xffffff?'#'+color.toString(16).padStart(6,'0'):null,
        protected:sheet.isProtected()}];
    }));
  }
  function transferWorksheet({id,sheet,existing}){
    if(typeof id!=='string' || !/^[a-f0-9-]{36}$/.test(id) || !visibleWorksheets(model.getSheets()).includes(sheet))
      throw Error('Choose a worksheet in the current workbook.');
    const input=existing?'file:///tmp/sheet-'+id+'.xlsx':'private:factory/scalc';
    const security=[prop('Hidden',true),prop('MacroExecutionMode',new bridge.Any(bridge.type.short,css.document.MacroExecMode.NEVER_EXECUTE)),
      prop('UpdateDocMode',new bridge.Any(bridge.type.short,css.document.UpdateDocMode.NO_UPDATE))];
    const target=desktop.loadComponentFromURL(input,'_blank',0,security);
    if(!target)throw Error('The destination workbook could not be opened.');
    try{
      if(target.isReadonly() || target.isProtected())throw Error('Unlock the destination workbook before transferring a worksheet.');
      const sheets=target.getSheets(),count=sheets.getCount();
      const blank=existing?null:sheets.getElementNames()[0];
      const source=model.getSheets().getByName(sheet);
      const index=sheets.importSheet(model,sheet,count);
      if(index<0 || sheets.getCount()!==count+1)throw Error('The worksheet could not be copied.');
      const imported=sheets.getByName(sheets.getElementNames()[index]);
      imported.setPropertyValue('TabColor',new bridge.Any(bridge.type.long,source.getPropertyValue('TabColor')));
      if(source.isProtected() && !imported.isProtected())throw Error('Unprotect the worksheet before transferring it to this workbook.');
      if(blank)sheets.removeByName(blank);
      const output='transferred-'+id+'.xlsx';
      target.storeToURL('file:///tmp/'+output,[prop('FilterName',formats.xlsx[1]),prop('Overwrite',true)]);
      port.postMessage({kind:'worksheet-transfer-result',id,output,revision});
    }finally{target.dispose();}
  }
  let validationRange;
  const ruleTypes=['ANY','WHOLE','DECIMAL','LIST','DATE','TIME','TEXT_LEN','CUSTOM'];
  const ruleOperators=['BETWEEN','NOT_BETWEEN','EQUAL','NOT_EQUAL','LESS','GREATER','LESS_EQUAL','GREATER_EQUAL'];
  const ruleAlerts=['STOP','WARNING','INFO','MACRO'];
  const ruleMessages={inputTitle:'InputTitle',inputMessage:'InputMessage',errorTitle:'ErrorTitle',errorMessage:'ErrorMessage',
    allowBlank:'IgnoreBlankCells',showError:'ShowErrorMessage',showInput:'ShowInputMessage'};
  function readValidation(){
    const selection=model.getCurrentController().getSelection();
    if(!selection?.getRangeAddress?.()) throw Error('Select a cell or a single range to edit its rule.');
    const value=selection.getPropertyValue('Validation');
    const sheet=css.sheet;
    const match=(names,values,current)=>names.find(name=>values[name]===current);
    const rule={
      type:match(ruleTypes,sheet.ValidationType,value.getPropertyValue('Type')),
      operator:match(ruleOperators,sheet.ConditionOperator,value.getOperator())||'BETWEEN',
      formula1:value.getFormula1(),formula2:value.getFormula2(),
      alert:match(ruleAlerts,sheet.ValidationAlertStyle,value.getPropertyValue('ErrorAlertStyle'))
    };
    if(!rule.type || !rule.alert)throw Error('This rule cannot be edited in this view.');
    for(const [key,property] of Object.entries(ruleMessages))rule[key]=value.getPropertyValue(property);
    validationRange=selection;
    port.postMessage({kind:'validation-result',rule});
  }
  function applyValidation(rule){
    if(!validationRange || !ruleTypes.includes(rule.type) || !ruleOperators.includes(rule.operator) || !ruleAlerts.includes(rule.alert)) throw Error('Choose a valid rule.');
    const range=validationRange, value=range.getPropertyValue('Validation');
    if(model.isReadonly() || (range.getSpreadsheet().isProtected() && range.getPropertyValue('CellProtection').IsLocked))throw Error('This range is protected.');
    if(rule.type==='ANY'){
      range.setPropertyToDefault('Validation');
      model.setModified(true);validationRange=undefined;
      port.postMessage({kind:'validation-result',saved:true});
      return;
    }
    const bounds=range.getRangeAddress();
    value.setSourcePosition(range.getSpreadsheet().getCellByPosition(bounds.StartColumn,bounds.StartRow).getCellAddress());
    value.setPropertyValue('Type',css.sheet.ValidationType[rule.type]);
    const compare=rule.type!=='CUSTOM' && rule.type!=='LIST';
    value.setOperator(compare?css.sheet.ConditionOperator[rule.operator]:css.sheet.ConditionOperator.NONE);
    value.setFormula1(rule.formula1.trim());
    value.setFormula2(compare && ['BETWEEN','NOT_BETWEEN'].includes(rule.operator)?rule.formula2.trim():'');
    for(const [key,property] of Object.entries(ruleMessages)) value.setPropertyValue(property,rule[key]);
    const existingMacro=value.getPropertyValue('ErrorAlertStyle')===css.sheet.ValidationAlertStyle.MACRO;
    if(rule.alert==='MACRO' && !existingMacro)throw Error('Select an error style.');
    value.setPropertyValue('ErrorAlertStyle',css.sheet.ValidationAlertStyle[rule.alert]);
    range.setPropertyValue('Validation',value);
    model.setModified(true);
    validationRange=undefined;
    port.postMessage({kind:'validation-result',saved:true});
  }
  let desktopControls;
  let choiceDialogs;
  let pageScrollbars;
  let workbookView;
  let printLayout;
  let extension;
  let revision = 0;
  let scoutSelection;
  function readScoutSelection(id) {
    const controller=model.getCurrentController();
    const module=formats[extension][0];
    let target, value;
    scoutSelection=undefined;
    if(module==='scalc'){
      target=controller.getSelection();
      const area=target?.getRangeAddress?.();
      if(!area || (area.EndRow-area.StartRow+1)*(area.EndColumn-area.StartColumn+1)>200)
        throw Error('Select one range of up to 200 cells.');
      value={kind:'cells',rows:target.getFormulaArray()};
    }else if(module==='swriter' || module==='simpress'){
      const selection=module==='swriter' ? controller.getViewCursor() : controller.getSelection();
      if(selection?.getStart?.() && selection?.getText?.() && selection.getString?.()){
        target=selection.getText().createTextCursorByRange(selection.getStart());
        target.gotoRange(selection.getEnd(),true);
      }else if(module==='simpress' && selection?.getCount?.()===1){
        const shape=selection.getByIndex(0);
        target=shape.createTextCursor?.();
        if(target){target.gotoStart(false);target.gotoEnd(true);}
      }
      if(!target)throw Error(module==='swriter'?'Highlight the text you want Scout to edit.':'Select one text box or highlight its text.');
      value={kind:'text',text:target.getString()};
    }else throw Error('This editor does not support Scout selection edits.');
    if(JSON.stringify(value).length>12000)throw Error('Select a smaller section to edit.');
    scoutSelection={id,target,value,revision};
    return value;
  }
  function applyScoutSelection(id,replacement) {
    const selection=scoutSelection;
    if(!selection || selection.id!==id || selection.revision!==revision || model.isReadonly())
      throw Error('The file or selection changed. Select it again and retry.');
    const {target,value}=selection;
    if(value.kind==='cells'){
      if(!Array.isArray(replacement) || replacement.length!==value.rows.length ||
          replacement.some((row,i)=>!Array.isArray(row) || row.length!==value.rows[i].length ||
            row.some(cell=>typeof cell!=='string' || cell.length>2000)))
        throw Error('The replacement must match the selected rows and columns.');
    }else if(typeof replacement!=='string' || !replacement.length || replacement.length>12000)
      throw Error('Scout did not supply valid replacement text.');
    scoutSelection=undefined;
    const undo=model.getUndoManager();
    undo.enterUndoContext('Scout selection edit');
    try{
      if(value.kind==='cells')target.setFormulaArray(replacement);
      else target.setString(replacement);
    }finally{undo.leaveUndoContext();}
  }
  let changeListener;
  let saveListener;
  let writing = false;
  let generation = 0;
  let sheetPreview;
  let nativeDispatchProvider;
  const observed = new Map();
  const shapeSettings = new Map([['.uno:ExtrusionDepth',bridge.type.double],['.uno:ExtrusionDirection',bridge.type.long],
    ['.uno:FontworkAlignment',bridge.type.long],['.uno:FontworkCharacterSpacing',bridge.type.long]]);
  // Complete these edits in order even if the user immediately changes ribbon tabs.
  const orderedEdits = new Set(['.uno:Undo','.uno:Redo','.uno:Cut','.uno:Copy','.uno:InsertRowsBefore','.uno:InsertRowsAfter',
    '.uno:InsertColumnsBefore','.uno:InsertColumnsAfter','.uno:DeleteRows','.uno:DeleteColumns',
    '.uno:SelectAll','.uno:Bold','.uno:Italic','.uno:Underline','.uno:SelectTable','.uno:EntireRow','.uno:EntireColumn',
    '.uno:NextTrackedChange','.uno:PreviousTrackedChange','.uno:AcceptTrackedChange','.uno:RejectTrackedChange',
    '.uno:AcceptTrackedChangeToNext','.uno:RejectTrackedChangeToNext','.uno:AcceptAllTrackedChanges','.uno:RejectAllTrackedChanges',
    '.uno:InsertContentControl','.uno:InsertPlainTextContentControl','.uno:InsertCheckboxContentControl',
    '.uno:InsertDropdownContentControl','.uno:InsertComboBoxContentControl','.uno:InsertDateContentControl','.uno:InsertPictureContentControl',
    '.uno:InsertPage','.uno:DuplicatePage',
    '.uno:FormatGroup','.uno:FormatUngroup','.uno:BringToFront','.uno:SendToBack','.uno:Forward','.uno:Backward','.uno:ReverseOrder',
    '.uno:ObjectAlignLeft','.uno:ObjectAlignRight','.uno:AlignCenter','.uno:AlignUp','.uno:AlignMiddle','.uno:AlignDown']);
  const transform = css.util.URLTransformer.create(bridge.getUnoComponentContext());
  function writeOffice(operation, save = false) {
    const controller=model.getCurrentController();
    const current=workbookView?.map(([key])=>[key,controller.getPropertyValue(key)]);
    const writerSettings=printLayout && controller.getViewSettings();
    const before = model.isModified();
    let saved = false;
    writing=true;
    try {
      for (const [key,value] of workbookView || []) controller.setPropertyValue(key,value);
      if (writerSettings)writerSettings.setPropertyValue('ShowOnlineLayout',printLayout.online);
      const result = operation();
      saved = save;
      return result;
    } finally {
      try {
        const modified=saved ? false : before;
        if (writerSettings)writerSettings.setPropertyValue('ShowOnlineLayout',true);
        for (const [key,value] of current || []) controller.setPropertyValue(key,value);
        if(model.isModified()!==modified) model.setModified(modified);
      } finally {writing=false;}
    }
  }
  function connectFileMenu(frame) {
    const actions = {
      '.uno:Open': 'open', '.uno:Save': 'save', '.uno:SaveAs': 'save-as', '.uno:SaveACopy': 'save-as',
      '.uno:Print':'print', '.uno:PrintDefault':'print', '.uno:NewWindow':'new-window',
      '.uno:ExportTo': 'save-as', '.uno:ExportDirectToPDF': 'pdf', '.uno:ExportToPDF': 'pdf',
      '.uno:Presentation': 'present-first', '.uno:PresentationCurrentSlide': 'present-current',
      '.uno:CloseDoc': 'close', '.uno:CloseWin': 'close', '.uno:InsertGraphic': 'picture'
    };
    if (formats[extension][0]==='simpress') actions['.uno:RehearseTimings']='rehearse';
    if (formats[extension][0]==='scalc') actions['.uno:Validation']='validation';
    let slave, master;
    const handler = bridge.unoObject([css.frame.XDispatch], {
      dispatch(url) { port.postMessage({ kind: 'file-action', action: actions[url.Complete] }); },
      addStatusListener(listener, url) {
        listener.statusChanged(new css.frame.FeatureStateEvent({ FeatureURL: url, IsEnabled: true }));
      },
      removeStatusListener() {}
    });
    function lookup(url, target, flags) {
      return Object.hasOwn(actions, url.Complete) ? handler : slave?.queryDispatch(url, target, flags) || null;
    }
    const interceptor = bridge.unoObject([css.frame.XDispatchProviderInterceptor, css.frame.XInterceptorInfo], {
      getInterceptedURLs: () => Object.keys(actions),
      getMasterDispatchProvider: () => master || null,
      setMasterDispatchProvider(value) { master = value; },
      getSlaveDispatchProvider: () => slave || null,
      setSlaveDispatchProvider(value) { slave = nativeDispatchProvider = value; },
      queryDispatch: lookup,
      queryDispatches: requests => requests.map(r => lookup(r.FeatureURL, r.FrameName, r.SearchFlags))
    });
    frame.registerDispatchProviderInterceptor(interceptor);
  }
  function showScrollbars(visible) {
    const controller=model.getCurrentController();
    const moduleName=formats[extension][0];
    if (moduleName==='scalc') {
      controller.setPropertyValue('HasHorizontalScrollBar',visible);
      controller.setPropertyValue('HasVerticalScrollBar',visible);
    }
    if (moduleName==='swriter') {
      const settings=controller.getViewSettings();
      settings.setPropertyValue('ShowVertScrollBar',visible);
      settings.setPropertyValue('ShowHoriScrollBar',visible);
    }
    if (moduleName==='simpress' || moduleName==='sdraw') {
      pageScrollbars ??= drawingViewControls(controller.getFrame(),moduleName==='sdraw');
      for (const scrollbar of pageScrollbars) scrollbar.setVisible(visible);
    }
  }
  function setCompactView() {
    const controller=model.getCurrentController();
    const layout=controller.getFrame().getPropertyValue('LayoutManager');
    // Docked panels and range pickers need a live layout manager. Hide the
    // desktop bars individually so commands can still open their windows.
    const workbook=formats[extension][0]==='scalc';
    layout.setVisible(true);
    desktopControls?.(false);
    const sidebar=controller.getSidebar?.();
    sidebar?.setVisible(false);
    for (const id of ['.uno:Sidebar','.uno:InputLineVisible','.uno:Ruler','.uno:ShowRuler','.uno:LeftPaneImpress','.uno:LeftPaneDraw']) {
      if(id==='.uno:Sidebar' && sidebar)continue;
      const parsed={val:new css.util.URL({Complete:id})};
      transform.parseStrict(parsed);
      const url=parsed.val, dispatch=controller.queryDispatch(url,'_self',0);
      if (!dispatch) continue;
      let active=false;
      const listener=bridge.unoObject([css.frame.XStatusListener],{disposing(){},statusChanged(event){active=event.IsEnabled && bridge.fromAny(event.State)===true;}});
      dispatch.addStatusListener(listener,url);dispatch.removeStatusListener(listener,url);
      if (active) dispatch.dispatch(url,[]);
    }
    if (workbook) controller.setPropertyValue('HasSheetTabs',false);
    showScrollbars(false);
    styleEditorWindows(controller.getFrame());
  }
  function watchCommands(data) {
    generation = data.generation;
    const ids = new Set(data.ids);
    for (const [id, entry] of observed) {
      if (ids.has(id)) continue;
      observed.delete(id);
      try { entry.dispatch.removeStatusListener(entry.listener, entry.url); }
      catch { /* A closed dialog can dispose its dispatch before the ribbon switches. */ }
    }
    const controller = model.getCurrentController();
    for (const id of ids) try {
      if (observed.has(id)) {
        const state = observed.get(id).state;
        if (state && id === '.uno:AssignLayout') state.display = controller.getCurrentPage().getPropertyValue('Layout');
        if (state) port.postMessage({...state, generation});
        continue;
      }
      const parsed = { val: new css.util.URL({ Complete: id }) };
      transform.parseStrict(parsed);
      const url = parsed.val;
      const dispatch = controller.queryDispatch(url, '_self', 0);
      if (!dispatch) {
        port.postMessage({kind:'command-state', id, generation, supported:false, enabled:false});
        continue;
      }
      const entry = {dispatch, url};
      entry.listener = bridge.unoObject([css.frame.XStatusListener], {
        disposing() {},
        statusChanged(event) {
          if (observed.get(id) !== entry) return;
          const value = bridge.fromAny(event.State);
          entry.state = { kind: 'command-state', id, enabled: event.IsEnabled,
            display: id==='.uno:CharFontName' ? value?.Name : id==='.uno:FontHeight' ? value?.Height :
              ['.uno:Color','.uno:CharBackColor','.uno:BackgroundColor'].includes(id) && Number.isInteger(value) ? value :
              id==='.uno:AssignLayout' ? controller.getCurrentPage?.()?.getPropertyValue('Layout') :
              shapeSettings.has(id) ? value : undefined,
            checked: typeof value === 'boolean' ? value : undefined };
          port.postMessage({...entry.state, generation});
        }
      });
      observed.set(id, entry);
      dispatch.addStatusListener(entry.listener, url);
    } catch (error) {
      observed.delete(id);
      port.postMessage({kind:'command-state', id, generation, supported:false, enabled:false});
      console.warn('Unavailable office command', id, error?.message || error?.Message || String(error));
    }
  }
  function buildPivotCharts(plan){
    if(formats[extension][0]!=='scalc' || !canChangeWorksheets())throw Error('This workbook does not allow Scout to add worksheets.');
    const {headers,rows,dimension,measures,change,types}=plan;
    const sheets=model.getSheets(),controller=model.getCurrentController(),previous=controller.getActiveSheet();
    const added=[];
    function addSheet(base){
      let name=base;
      for(let i=2;sheets.hasByName(name);i++)name=base+' '+i;
      sheets.insertNewByName(name,sheets.getCount());added.push(name);return sheets.getByName(name);
    }
    const ctx=bridge.getUnoComponentContext(),services=ctx.getServiceManager();
    const createChartService=name=>services.createInstanceWithContext('com.sun.star.chart2.'+name,ctx);
    const anyCell=v=>typeof v==='number'?new bridge.Any(bridge.type.double,v):v;
    let destination,result;
    model.lockControllers();
    try{
      const source=addSheet('Source data'),output=addSheet('Pivot charts');
      const range=source.getCellRangeByPosition(0,0,headers.length-1,rows.length);
      range.setDataArray([headers,...rows.map(r=>r.map(anyCell))]);
      const tables=output.getDataPilotTables(),descriptor=tables.createDataPilotDescriptor();
      descriptor.setSourceRange(range.getRangeAddress());
      const fields=descriptor.getDataPilotFields();
      fields.getByIndex(dimension).setPropertyValue('Orientation',css.sheet.DataPilotFieldOrientation.ROW);
      for(const col of measures){
        const f=fields.getByIndex(col);
        f.setPropertyValue('Orientation',css.sheet.DataPilotFieldOrientation.DATA);
        f.setPropertyValue('Function',css.sheet.GeneralFunction.SUM);
      }
      descriptor.getDataLayoutField().setPropertyValue('Orientation',css.sheet.DataPilotFieldOrientation.COLUMN);
      descriptor.setPropertyValue('ShowFilterButton',false);
      const pivotName=output.getName().replaceAll(' ','')+'Summary';
      tables.insertNewByName(pivotName,output.getCellByPosition(0,0).getCellAddress(),descriptor);
      const pivot=tables.getByName(pivotName),bounds=pivot.getOutputRange();
      function total(){
        if(!change)return;
        return output.getCellByPosition(bounds.StartColumn+1+measures.indexOf(change.column),bounds.EndRow).getValue();
      }
      const before=total(),charts=output.getPivotCharts(),chartLeft=output.getCellByPosition(bounds.EndColumn+2,0).getPropertyValue('Position').X;
      for(const [i,[label,template]] of types.entries()){
        const rect=new css.awt.Rectangle({X:chartLeft,Y:i*8100,Width:14500,Height:7700});
        charts.addNewByName('',rect,pivotName);
        const page=output.getDrawPage(),doc=page.getByIndex(page.getCount()-1).getPropertyValue('Model');
        const manager=doc.getChartTypeManager();
        const chartTemplate=manager.createInstance('com.sun.star.chart2.template.'+template);
        if(!chartTemplate)throw Error('The chart engine could not create '+label+'.');
        const diagram=doc.getFirstDiagram();
        chartTemplate.changeDiagram(diagram);
        if(!diagram.getLegend())diagram.setLegend(createChartService('Legend'));
        diagram.getLegend().setPropertyValue('Show',true);
        const title=createChartService('Title'),text=createChartService('FormattedString');
        text.setString(label+' by '+headers[dimension]);title.setText([text]);doc.setTitleObject(title);
      }
      if(change)source.getCellByPosition(change.column,1).setValue(change.to);
      pivot.refresh();
      const after=total();
      if(change && Math.abs((after-before)-(change.to-change.from))>1e-8*Math.max(1,Math.abs(after),Math.abs(before)))
        throw Error('The pivot total did not reconcile after refreshing the source.');
      sheetCharts.sync();
      destination=output;
      result={count:charts.getCount(),before,after};
    }catch(error){
      controller.setActiveSheet(previous);
      for(const name of added.reverse())if(sheets.hasByName(name))sheets.removeByName(name);
      throw error;
    }finally{model.unlockControllers();}
    controller.setActiveSheet(destination);
    controller.select(destination.getCellByPosition(0,0));
    return result;
  }
  function chartSource(worksheet) {
    const sheets = model.getSheets();
    const name = worksheet && sheets.getElementNames().find(value => value.toLowerCase()===worksheet.toLowerCase());
    if (worksheet && !name) throw Error('Worksheet “'+worksheet+'” could not be found.');
    const sheet = name ? sheets.getByName(name) : model.getCurrentController().getActiveSheet();
    const cursor = sheet.createCursor();
    cursor.gotoEndOfUsedArea(true);
    const {EndRow,EndColumn} = cursor.getRangeAddress();
    if (EndRow > 10000 || EndColumn >= 128) throw Error('Use a worksheet with up to 10,000 data rows and 128 columns.');
    const matrix = [];
    const encoder = new TextEncoder();
    let size = 0;
    for (let start=0; start<=EndRow; start+=64) {
      const range = sheet.getCellRangeByPosition(0,start,EndColumn,Math.min(start+63,EndRow));
      const rows = range.getDataArray().map(row => row.map(value => String(bridge.fromAny(value) ?? '')));
      size += encoder.encode(JSON.stringify(rows)).byteLength;
      if (size > 2*1024*1024) throw Error('The worksheet exceeds the 2 MB chart limit. Choose a smaller worksheet.');
      matrix.push(...rows);
    }
    return {tab:sheet.getName(),matrix};
  }
  function contextText() {
    const limit = 30000;
    sheetPreview = undefined;
    if (formats[extension][0] === 'swriter') return model.getText().getString().slice(0, limit);
    const lines = [];
    if (formats[extension][0] === 'scalc') {
      const sheets = model.getSheets();
      for (const name of sheets.getElementNames().slice(0, 32)) {
        const sheet = sheets.getByName(name);
        const cursor = sheet.createCursor();
        cursor.gotoEndOfUsedArea(true);
        const end = cursor.getRangeAddress();
        const range = sheet.getCellRangeByPosition(0, 0, Math.min(end.EndColumn, 31), Math.min(end.EndRow, 159));
        const rows = range.getDataArray().map(row => row.map(v => String(bridge.fromAny(v) ?? '')));
        if (!sheetPreview) sheetPreview = rows.slice(0, 50).map(row => row.slice(0, 3).map(value => value.slice(0, 120)));
        lines.push(name, ...rows.map(row => row.join('\t')));
        if (lines.join('\n').length >= limit) break;
      }
    } else {
      const pages = model.getDrawPages();
      for (let i = 0; i < Math.min(pages.getCount(), 100); i++) {
        const page = pages.getByIndex(i);
        lines.push('Page ' + (i + 1));
        for (let j = 0; j < Math.min(page.getCount(), 100); j++) {
          const shape = page.getByIndex(j);
          if (typeof shape.getString === 'function') lines.push(shape.getString().slice(0, limit));
        }
        if (lines.join('\n').length >= limit) break;
      }
    }
    return lines.join('\n').slice(0, limit);
  }
  function exportSlideShow(output) {
    const ctx = bridge.getUnoComponentContext();
    const svg = ctx.getServiceManager().createInstanceWithContext('com.sun.star.comp.Draw.SVGFilter',ctx);
    const stream = css.ucb.SimpleFileAccess.create(ctx).openFileWrite('file:///tmp/' + output);
    try {
      svg.setSourceDocument(model);
      const ok = svg.filter([prop('OutputStream',stream),prop('PagePos',new bridge.Any(bridge.type.long,-1))]);
      if (!ok) throw Error('Presentation export failed.');
    } finally { stream.closeOutput(); }
  }
  function renderPageImage(page, output, mediaType, width, maxHeight = Infinity) {
    const ctx = bridge.getUnoComponentContext();
    const exporter = ctx.getServiceManager().createInstanceWithContext('com.sun.star.drawing.GraphicExportFilter',ctx);
    exporter.setSourceDocument(page);
    const ratio = page.getPropertyValue('Width') / page.getPropertyValue('Height');
    width = Math.max(1, Math.min(width, Math.round(maxHeight * ratio)));
    const height = Math.max(1, Math.round(width / ratio));
    const options = [prop('PixelWidth', new bridge.Any(bridge.type.long,width)), prop('PixelHeight',new bridge.Any(bridge.type.long,height))];
    const ok = exporter.filter([prop('URL','file:///tmp/' + output),prop('MediaType',mediaType),
      prop('FilterData',new bridge.Any(bridge.type.sequence(bridge.type.struct(css.beans.PropertyValue)),options))]);
    if (!ok) throw Error('Page rendering failed.');
  }
  function renderSlide(request) {
    const pages = model.getDrawPages();
    const count = pages.getCount();
    const current = model.getCurrentController().getCurrentPage();
    const visible = [];
    for (let i = 0; i < count; i++) {
      const page = pages.getByIndex(i);
      if (page.getPropertyValue('Visible') !== false) visible.push(i);
    }
    if (!visible.length) throw Error('This presentation has no visible slides.');
    const currentIndex = Math.max(0, visible.indexOf(current.getPropertyValue('Number') - 1));
    const index = Math.max(0, Math.min(visible.length - 1, request.current ? currentIndex : request.index || 0));
    if (request.detectAnimations) {
      const output = 'animated-' + request.sequence + '.svg';
      try {
        exportSlideShow(output);
        port.postMessage({kind:'animated-ready', output, sequence:request.sequence, index, automatic:true});
        return;
      } catch { /* Use the page renderer for decks that cannot export to SVG. */ }
    }
    const page = pages.getByIndex(visible[index]);
    const output = 'show-' + request.sequence + '.png';
    renderPageImage(page, output, 'image/png', Math.min(2560, Math.max(800, request.width || 1600)));
    const notes = [];
    const notesPage = page.getNotesPage();
    for (let n=0; n<notesPage.getCount(); n++) {
      const shape = notesPage.getByIndex(n);
      if (shape.getShapeType() === 'com.sun.star.presentation.NotesShape') notes.push(shape.getString());
    }
    const transition = page.getPropertyValue('TransitionType');
    const effect = Object.entries({fade:css.animations.TransitionType.FADE,wipe:css.animations.TransitionType.BARWIPE,
      push:css.animations.TransitionType.PUSHWIPE,dissolve:css.animations.TransitionType.DISSOLVE}).find(([,value]) => value === transition)?.[0];
    const advanceAfter=page.getPropertyValue('Change')===1 ? page.getPropertyValue('HighResDuration') : null;
    port.postMessage({kind:'show-slide',output,index,pageIndex:visible[index],count:visible.length,sequence:request.sequence,notes:notes.join('\n'),effect,advanceAfter});
  }
  let statistic='SUM',outlineRanges=[],outlineRevision=-1;
  function sendDocumentOutline(){
    const headings=[],ranges=[];
    const paragraphs=model.getText().createEnumeration();
    while(paragraphs.hasMoreElements()){
      const paragraph=paragraphs.nextElement();
      if(!paragraph.supportsService?.('com.sun.star.text.Paragraph'))continue;
      const level=paragraph.getPropertyValue('OutlineLevel');
      if(level<1 || level>10)continue;
      const title=paragraph.getString().trim();
      if(!title)continue;
      headings.push({title,level});ranges.push(paragraph.getStart());
    }
    outlineRanges=ranges;outlineRevision=revision;
    port.postMessage({kind:'document-outline',headings,revision});
  }
  function selectionState({pickId,addressRequest,editCell=false,focusSlide=false,goalSeek=false,browseFunctions=false}={}) {
    const controller=model.getCurrentController(),factory=formats[extension][0];
    if (factory==='scalc') {
      const sheet=controller.getActiveSheet(), selection=controller.getSelection();
      const range=selection?.getRangeAddress?.() || selection?.getRangeAddresses?.()[0];
      const sheets=model.getSheets();
      const visible=visibleWorksheets(sheets);
      const view={kind:'navigation-state',pickId,addressRequest,editCell,goalSeek,browseFunctions,sheet:sheet.getName(),canAddSheet:canChangeWorksheets(),
        sheets:visible,hiddenSheets:sheets.getElementNames().filter(name=>!visible.includes(name)),
        sheetDetails:worksheetDetails(sheets,visible),canProtectSheet:!model.isReadonly()};
      if (!range){port.postMessage({...view,address:'',value:''});return;}
      const cell=sheet.getCellByPosition(range.StartColumn,range.StartRow);
      function cellAddress(column,row) {
        let letters='',n=column+1;
        while(n) {n--;letters=String.fromCharCode(65+n%26)+letters;n=Math.floor(n/26);}
        return letters+(row+1);
      }
      const start=cellAddress(range.StartColumn,range.StartRow),end=cellAddress(range.EndColumn,range.EndRow);
      if(start!==end || (selection.getRangeAddresses?.()?.length || 0)>1){
        try{
          const result=selection.computeFunction(css.sheet.GeneralFunction[statistic]);
          view.statistic=Number.isFinite(result)?result:null;
        }catch{view.statistic=null;}
      }
      port.postMessage({...view,address:start,range:start===end?start:start+':'+end,value:displayedLookup(cell.getPropertyValue('FormulaLocal'))});
    } else if (['simpress','sdraw'].includes(factory)) {
      const page=controller.getCurrentPage();
      const view={kind:'navigation-state',count:model.getDrawPages().getCount(),index:page.getPropertyValue('Number')-1,canReorder:!model.isReadonly(),revision,
        pageRatio:page.getPropertyValue('Width')/page.getPropertyValue('Height'),focusSlide};
      if (factory === 'simpress') view.layout = page.getPropertyValue('Layout');
      if(factory==='sdraw'){
        view.layers=model.getLayerManager().getElementNames().filter(name=>!['background','backgroundobjects'].includes(name));
        view.layer=controller.getPropertyValue('ActiveLayer')?.getPropertyValue('Name');
      }
      port.postMessage(view);
    }
  }
  function insertComment(value) {
    if (typeof value !== 'string' || !value.trim() || value.length > 8192) throw Error('Enter a comment.');
    const controller = model.getCurrentController();
    const moduleName = formats[extension][0];
    if (moduleName === 'scalc') {
      const range = controller.getSelection()?.getRangeAddress?.();
      if (!range) throw Error('Select a cell to comment on.');
      const sheet = controller.getActiveSheet();
      const cell = sheet.getCellByPosition(range.StartColumn,range.StartRow);
      const existing = cell.getAnnotation();
      if (existing?.getString()) throw Error('Select a cell without a comment, or edit its existing comment.');
      sheet.getAnnotations().insertNew(cell.getCellAddress(),value);
      const note = cell.getAnnotation();
      const card = note.getAnnotationShape();
      card.setPropertyValue('LineColor',new bridge.Any(bridge.type.long,0xbdbdbd));
      const content = card.createTextCursor();
      content.gotoEnd(true);
      content.setPropertyValue('CharColor',new bridge.Any(bridge.type.long,0xf3f3f3));
      note.setIsVisible(true);
      return;
    }
    const today = new Date();
    const stamp = new css.util.DateTime({Year:today.getUTCFullYear(),Month:today.getUTCMonth()+1,
      Day:today.getUTCDate(),Hours:today.getUTCHours(),Minutes:today.getUTCMinutes(),Seconds:today.getUTCSeconds(),
      NanoSeconds:0,IsUTC:true});
    if (moduleName === 'swriter') {
      const note = model.createInstance('com.sun.star.text.TextField.Annotation');
      note.setPropertyValue('Content',value);
      note.setPropertyValue('Author','Workspace user');
      note.setPropertyValue('DateTimeValue',stamp);
      const cursor = controller.getViewCursor();
      cursor.getText().insertTextContent(cursor, note, false);
    } else {
      const page = controller.getCurrentPage();
      const note = page.createAndInsertAnnotation();
      try {
        note.Author = 'Workspace user';
        note.DateTime = stamp;
        note.TextRange.setString(value);
        const selection = controller.getSelection();
        const selected = selection?.getCount?.() ? selection.getByIndex(0) : null;
        const point = selected?.getPosition?.();
        note.Position = new css.geometry.RealPoint2D({X:point ? point.X/100 : 10,Y:point ? point.Y/100 : 10});
      } catch (error) {page.removeAnnotation(note);throw error;}
    }
  }
  // Calc's Excel writer omits embedded Math objects. A spreadsheet picture
  // retains both the typeset result and its editable source across XLSX saves.
  const equationPrefix = 'StarMath: ';
  const mathClass = '078B7ABA-54FC-457F-8551-6147E776A997';
  function selectedEquation() {
    const selection = model.getCurrentController().getSelection();
    if (!selection?.getCount || selection.getCount() !== 1) return;
    const shape = selection.getByIndex(0);
    if (shape.getShapeType?.() === 'com.sun.star.drawing.OLE2Shape' &&
        shape.getPropertyValue('CLSID')?.toUpperCase() === mathClass) {
      const formula = shape.getPropertyValue('Model');
      return {shape, formula, value:formula.getPropertyValue('Formula')};
    }
    if (formats[extension][0] !== 'scalc' || shape.getShapeType?.() !== 'com.sun.star.drawing.GraphicObjectShape') return;
    const source = shape.getPropertyValue('Description');
    if (source?.startsWith(equationPrefix)) return {shape, value:source.slice(equationPrefix.length)};
  }
  function equationPicture(page, object, formula, cell, previous, document = model) {
    const ctx = bridge.getUnoComponentContext();
    const url = 'file:///tmp/equation-preview.png';
    const svgUrl = 'file:///tmp/equation-preview.svg';
    const exporter = ctx.getServiceManager().createInstanceWithContext('com.sun.star.drawing.GraphicExportFilter',ctx);
    exporter.setSourceDocument(object);
    const size = object.getSize();
    const zoom = 4;
    const options = [prop('PixelWidth', new bridge.Any(bridge.type.long,Math.max(1,Math.min(3000,Math.ceil(size.Width*zoom/26))))),
      prop('PixelHeight',new bridge.Any(bridge.type.long,Math.max(1,Math.min(2000,Math.ceil(size.Height*zoom/26)))))];
    const files = css.ucb.SimpleFileAccess.create(ctx);
    try {
      if (!exporter.filter([prop('URL',url),prop('MediaType','image/png'),
        prop('FilterData',new bridge.Any(bridge.type.sequence(bridge.type.struct(css.beans.PropertyValue)),options))])) throw Error('Could not render equation.');
      // The engine renders auto-colored math in light ink. Carry a charcoal
      // backing with it so the same exported figure reads on a white worksheet.
      const input = files.openFileRead(url);
      let encoded = '';
      try {
        const buffer = {val:new Uint8Array()};
        let count;
        while ((count = input.readBytes(buffer,12288)) > 0)
          encoded += btoa(String.fromCharCode(...new Uint8Array(buffer.val).subarray(0,count)));
      } finally { input.closeInput(); }
      const stream = css.io.TextOutputStream.create(ctx);
      stream.setOutputStream(files.openFileWrite(svgUrl));
      try {
        stream.setEncoding('UTF-8');
        const w = Math.max(1,Math.min(3000,Math.ceil(size.Width*zoom/26)));
        const h = Math.max(1,Math.min(2000,Math.ceil(size.Height*zoom/26)));
        stream.writeString('<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="'+w+'" height="'+h+'" viewBox="0 0 '+w+' '+h+'"><rect width="100%" height="100%" fill="#292929"/><image width="'+w+'" height="'+h+'" xlink:href="data:image/png;base64,'+encoded+'"/></svg>');
      } finally { stream.closeOutput(); }
      const graphic = css.graphic.GraphicProvider.create(ctx).queryGraphic([prop('URL',svgUrl)]);
      if (!graphic) throw Error('Could not load equation.');
      const picture = document.createInstance('com.sun.star.drawing.GraphicObjectShape');
      page.add(picture);
      try {
        picture.setPropertyValue('Graphic',graphic);
        picture.setPropertyValue('Description',equationPrefix+formula);
        picture.setPropertyValue('Title','Equation');
        picture.setSize(size);
        picture.setPosition(previous ? previous.getPosition() : object.getPosition());
        if (cell) picture.setPropertyValue('Anchor',cell);
        if (document === model) model.getCurrentController().select(picture);
        if (previous) page.remove(previous);
      } catch(error) { page.remove(picture);throw error; }
    } finally { for (const temp of [url,svgUrl]) if (files.exists(temp)) files.kill(temp); }
  }
  function workbookMath(document) {
    const sheets = document.getSheets();
    const equations = [];
    for (const name of sheets.getElementNames()) {
      const page = sheets.getByName(name).getDrawPage();
      for (let i = 0; i < page.getCount(); i++) {
        const shape = page.getByIndex(i);
        if (shape.getShapeType() === 'com.sun.star.drawing.OLE2Shape' &&
            shape.getPropertyValue('CLSID').toUpperCase() === mathClass) equations.push({page, shape});
      }
    }
    return equations;
  }
  function pasteSpreadsheetHtml(controller,html){
    // Calc's clipboard HTML reader can crash in this runtime. Its document importer
    // reads the same table into cells, including merged ranges and text formatting.
    const ctx=bridge.getUnoComponentContext();
    const files=css.ucb.SimpleFileAccess.create(ctx);
    const url='file:///tmp/clipboard-table.html';
    let source;
    try{
      if(files.exists(url))files.kill(url);
      const stream=files.openFileWrite(url);
      try{stream.writeBytes(Array.from(new Int8Array(new TextEncoder().encode(html).buffer)));}
      finally{stream.closeOutput();}
      source=desktop.loadComponentFromURL(url,'_blank',0,[prop('Hidden',true),prop('FilterName','HTML (StarCalc)'),
        prop('MacroExecutionMode',new bridge.Any(bridge.type.short,css.document.MacroExecMode.NEVER_EXECUTE)),
        prop('UpdateDocMode',new bridge.Any(bridge.type.short,css.document.UpdateDocMode.NO_UPDATE))]);
      if(!source)throw Error('The editor could not import the clipboard table.');
      const range=source.getSheets().getByIndex(0).createCursor();
      range.gotoEndOfUsedArea(true);
      const input=source.getCurrentController();
      input.select(range);
      controller.insertTransferable(input.getTransferable());
    }finally{
      try{source?.dispose();}finally{if(files.exists(url))files.kill(url);}
    }
  }
  // Calc's XLSX writer omits the DrawingML highlight from text runs.
  // Read the native portions so two colors in the same text box stay distinct.
  function worksheetTextHighlights() {
    const result=[];
    const sheets=model.getSheets();
    for(let i=0;i<sheets.getCount();i++){
      const occurrences=new Map();
      function visit(shapes){
        for(let j=0;j<shapes.getCount();j++){
          const shape=shapes.getByIndex(j);
          if(shape.supportsService?.('com.sun.star.drawing.GroupShape')){visit(shape);continue;}
          if(!shape.getString?.() || !shape.createEnumeration)continue;
          const paragraphs=shape.createEnumeration(),ranges=[];
          let text='';
          while(paragraphs.hasMoreElements()){
            const paragraph=paragraphs.nextElement(),parts=paragraph.createEnumeration?.();
            if(!parts){text+=paragraph.getString?.() || '';continue;}
            while(parts.hasMoreElements()){
              const part=parts.nextElement(),start=text.length;
              text+=part.getString();
              const color=part.getPropertySetInfo?.()?.hasPropertyByName('CharBackColor') ? part.getPropertyValue('CharBackColor') : undefined;
              if(text.length>start && Number.isInteger(color) && color>=0 && color<=0xffffff)
                ranges.push({start,end:text.length,color:color.toString(16).padStart(6,'0')});
            }
          }
          const occurrence=occurrences.get(text) || 0;
          occurrences.set(text,occurrence+1);
          if(ranges.length)result.push({sheet:i+1,text,occurrence,ranges});
        }
      }
      visit(sheets.getByIndex(i).getDrawPage());
    }
    return result;
  }
  function exportExcelCopy(output, options) {
    if (!workbookMath(model).length) return model.storeToURL(output,options);
    // Convert equations on a disposable copy, preserving native math and the
    // undo history in the open ODS workbook.
    const source = 'file:///tmp/equation-export.ods';
    const files = css.ucb.SimpleFileAccess.create(bridge.getUnoComponentContext());
    let copy;
    try {
      model.storeToURL(source,[prop('FilterName',formats.ods[1]),prop('Overwrite',true)]);
      copy = desktop.loadComponentFromURL(source,'_blank',0,[prop('Hidden',true),
        prop('MacroExecutionMode',new bridge.Any(bridge.type.short,css.document.MacroExecMode.NEVER_EXECUTE)),
        prop('UpdateDocMode',new bridge.Any(bridge.type.short,css.document.UpdateDocMode.NO_UPDATE))]);
      if (!copy) throw Error('Could not prepare the workbook for Excel export.');
      for (const {page, shape} of workbookMath(copy)) {
        const formula = shape.getPropertyValue('Model').getPropertyValue('Formula');
        equationPicture(page,shape,formula,shape.getPropertyValue('Anchor'),undefined,copy);
        page.remove(shape);
      }
      copy.storeToURL(output,options);
    } finally {
      try { copy?.dispose(); } finally { if (files.exists(source)) files.kill(source); }
    }
  }
  function readMathML(xml) {
    if (typeof xml !== 'string' || xml.length > 128000 || /<!DOCTYPE/i.test(xml)) throw Error('Invalid equation.');
    const url = 'file:///tmp/insert-equation.mml';
    const files = css.ucb.SimpleFileAccess.create(bridge.getUnoComponentContext());
    let math;
    try {
      if (files.exists(url)) files.kill(url);
      const stream = files.openFileWrite(url);
      try { stream.writeBytes(Array.from(new Int8Array(new TextEncoder().encode(xml).buffer))); }
      finally { stream.closeOutput(); }
      math = desktop.loadComponentFromURL(url,'_blank',0,[prop('Hidden',true),prop('FilterName','MathML XML (Math)'),
        prop('MacroExecutionMode',new bridge.Any(bridge.type.short,css.document.MacroExecMode.NEVER_EXECUTE)),
        prop('UpdateDocMode',new bridge.Any(bridge.type.short,css.document.UpdateDocMode.NO_UPDATE))]);
      const value = math?.getPropertyValue('Formula');
      if (!value?.trim()) throw Error('The editor could not convert this LaTeX equation.');
      return value;
    } finally {
      try { math?.dispose(); } finally { if (files.exists(url)) files.kill(url); }
    }
  }
  function insertContent(mode, value) {
    if (!['symbol','equation'].includes(mode) || typeof value !== 'string' || !value.trim() ||
        value.length > (mode === 'symbol' ? 32 : 2048)) throw Error('Enter a symbol or equation.');
    const controller = model.getCurrentController();
    const moduleName = formats[extension][0];
    const math = mode === 'equation';
    if (moduleName === 'swriter') {
      const cursor = controller.getViewCursor();
      const text = cursor.getText();
      if (!math) {
        const edit = text.createTextCursorByRange(cursor);
        edit.setString(value);
        cursor.gotoRange(edit.getEnd(),false);
        return;
      }
      const object = model.createInstance('com.sun.star.text.TextEmbeddedObject');
      object.setPropertyValue('CLSID', mathClass);
      object.setPropertyValue('AnchorType',css.text.TextContentAnchorType.AS_CHARACTER);
      cursor.collapseToEnd();
      text.insertTextContent(cursor, object, false);
      try {
        object.getEmbeddedObject().setPropertyValue('Formula', value);
      } catch (error) { text.removeTextContent(object); throw error; }
      return;
    }
    const selection = controller.getSelection();
    let sheet, cell, page, position, previous;
    const existing = math && selectedEquation();
    if (existing?.formula) {
      existing.formula.setPropertyValue('Formula',value);
      const size = existing.formula.getVisualAreaSize?.(css.embed.Aspects.MSOLE_CONTENT);
      if (size?.Width > 0 && size.Height > 0) existing.shape.setSize(size);
      return;
    }
    if (moduleName === 'scalc') {
      sheet = controller.getActiveSheet();
      const range = selection?.getRangeAddress?.();
      previous = existing?.shape;
      if (!range && !previous) throw Error('Select a cell first.');
      cell = range ? sheet.getCellByPosition(range.StartColumn, range.StartRow) : previous.getPropertyValue('Anchor');
      if (!math) {
        if (cell.getType() === css.table.CellContentType.FORMULA || cell.getType() === css.table.CellContentType.VALUE)
          throw Error('Select an empty cell or a text cell to insert a symbol.');
        const cursor = cell.createTextCursor();
        cursor.gotoEnd(false);
        cell.insertString(cursor, value, false);
        return;
      }
      page = sheet.getDrawPage();
      position = previous ? previous.getPosition() : cell.getPropertyValue('Position');
    } else {
      page = controller.getCurrentPage();
      if (!math && selection?.getText?.() && selection?.getStart?.()) {
        selection.getText().insertString(selection, value, true);
        return;
      }
      const selected = selection?.getCount?.() === 1 ? selection.getByIndex(0) : null;
      if (!math && selected?.createTextCursor) {
        const cursor = selected.createTextCursor();
        cursor.gotoEnd(false);
        selected.insertString(cursor,value,false);
        return;
      }
      const width = page.getPropertyValue('Width'), height = page.getPropertyValue('Height');
      const location = selected?.getPosition?.(), bounds = selected?.getSize?.();
      position = new css.awt.Point({
        X:location ? Math.max(0, Math.min(location.X,width-3800)) : Math.round(width/3),
        Y:bounds ? Math.max(0,Math.min(location.Y+bounds.Height+250,height-1600)) : Math.round(height/3)
      });
    }
    const shape = model.createInstance('com.sun.star.drawing.' + (math ? 'OLE2Shape' : 'TextShape'));
    page.add(shape);
    try {
      shape.setPosition(position);
      if (!math) shape.setSize(new css.awt.Size({Width:2400,Height:1100}));
      if (math) {
        shape.setPropertyValue('CLSID', mathClass);
        const formula = shape.getPropertyValue('Model');
        formula.setPropertyValue('Formula', value);
        const natural = formula.getVisualAreaSize?.(css.embed.Aspects.MSOLE_CONTENT);
        if (natural?.Width > 0 && natural.Height > 0) shape.setSize(natural);
        if (cell && extension !== 'ods') {
          equationPicture(page,shape,value,cell,previous);
          page.remove(shape);
          return;
        }
        if (cell) shape.setPropertyValue('Anchor', cell);
      } else {
        shape.setString(value);
      }
      controller.select(shape);
    } catch (error) { page.remove(shape); throw error; }
  }
  function checkFormulas() {
    model.calculateAll();
    const sheets = model.getSheets();
    const errors = [];
    let total = 0;
    for (const name of sheets.getElementNames()) {
      const sheet = sheets.getByName(name);
      const ranges = sheet.queryFormulaCells(css.sheet.FormulaResult.ERROR).getRangeAddresses();
      for (const range of ranges) {
        total += (range.EndColumn - range.StartColumn + 1) * (range.EndRow - range.StartRow + 1);
        for (let row = range.StartRow; errors.length < 100 && row <= range.EndRow; row++) {
          for (let col = range.StartColumn; errors.length < 100 && col <= range.EndColumn; col++) {
            const cell = sheet.getCellByPosition(col, row);
            errors.push({ name, row, col, message: cell.getString(), formula: cell.getFormula().slice(0, 500) });
          }
        }
      }
    }
    port.postMessage({ kind: 'formula-report', errors, total });
  }
  port.onmessage = ({ data }) => {
    try {
      if(data.kind==='workspace-handshake'){port.postMessage({kind:'started'});return;}
      if ((data.kind === 'save' || data.kind === 'convert') && data.commit && formats[extension][0] === 'scalc') {
        const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
        dispatcher.executeDispatch(nativeDispatchProvider, '.uno:AcceptFormula', '_self', 0, []);
      }
      if(data.kind==='lookup-check'){repairUnsupportedLookups();return;}
      if(data.kind==='save' || data.kind==='convert')repairUnsupportedLookups();
      if (data.kind === 'open') {
        extension = data.extension;
        const [factory, filter] = formats[extension];
        const url = 'file:///tmp/' + data.name;
        if (factory === 'scalc') {
          const config = css.configuration.ReadWriteAccess.create(bridge.getUnoComponentContext(), 'en-US');
          const syntax = config.getByHierarchicalName('/org.openoffice.Office.Calc/Formula/Syntax');
          syntax.setPropertyValue('Grammar', new bridge.Any(bridge.type.long, 1));
          syntax.setPropertyValue('SeparatorArg', ',');
          syntax.setPropertyValue('EnglishFunctionName', true);
          config.commitChanges();
        }
        try {applyWorkspaceColors(css,bridge,factory);} catch(error) {console.warn('Workspace colors',error?.Message || error?.message || String(error));}
        const security = [prop('MacroExecutionMode', new bridge.Any(bridge.type.short, css.document.MacroExecMode.NEVER_EXECUTE)), prop('UpdateDocMode', new bridge.Any(bridge.type.short, css.document.UpdateDocMode.NO_UPDATE))];
        let source = data.blank ? 'private:factory/' + factory : url;
        if (data.csv && factory === 'scalc') {
          source = 'file:///tmp/import.csv';
          security.push(prop('FilterName', 'Text - txt - csv (StarCalc)'), prop('FilterOptions', '44,34,76,1,,0,false,true'));
        }
        if (data.drawingType && factory === 'sdraw') {
          source = 'file:///tmp/import.' + data.drawingType;
          if (data.drawingType !== 'svg') security.push(prop('FilterName', 'Visio Document'));
        }
        model = desktop.loadComponentFromURL(source, '_default', 0, security);
        if (!model) throw Error('Open failed');
        if (data.blank || data.csv || data.drawingType) model.storeAsURL(url, [prop('FilterName', filter), prop('Overwrite', true)]);
        const frame = model.getCurrentController().getFrame();
        if (factory==='scalc') {
          sheetCharts=sheetChartModels(model,css,bridge,prop,message=>port.postMessage({kind:'view-feedback',message}));
          sheetCharts.open(data.pivotCharts);
          hasLookupFallbacks=Boolean(data.compiledArrays);
          preserveStructureLock=Boolean(data.lockStructure && !model.isProtected());
          const controller=model.getCurrentController();
          workbookView=['HasSheetTabs','HasVerticalScrollBar','HasHorizontalScrollBar'].map(key=>[key,controller.getPropertyValue(key)]);
        }
        frame.getContainerWindow().FullScreen = true;
        connectFileMenu(frame);
        try { choiceDialogs=connectChoiceDialogs(css,bridge,model,port); }
        catch(error){console.warn('Office dialog theme',error.Message || error.message);}
        try {styleEditorWindows(frame);} catch(error) {console.warn('Workspace colors',error?.Message || error?.message || String(error));}
        try {desktopControls=hideDesktopControls(frame,css,bridge,factory,()=>port.postMessage({kind:'text-format-context'}));} catch(error) {console.warn('Desktop controls',error?.Message || error?.message || String(error));}

        try {setCompactView();} catch(error) {console.warn('Editor view',error?.Message || error?.message || String(error));}
        repairUnsupportedLookups();
        model.setModified(false);
        changeListener = bridge.unoObject([css.util.XModifyListener], {
          disposing() {},
          modified() {
            if (!writing && model.isModified()) port.postMessage({ kind: 'changed', revision: ++revision });
          }
        });
        model.addModifyListener(changeListener);
        model.getCurrentController().addSelectionChangeListener?.(bridge.unoObject([css.view.XSelectionChangeListener],{
          disposing(){},selectionChanged(){port.postMessage({kind:'navigation-dirty'});}
        }));
        saveListener = bridge.unoObject([css.document.XDocumentEventListener], {
          disposing() {},
          documentEventOccured(event) {
            if (!writing && event.EventName === 'OnSaveDone') port.postMessage({ kind: 'save-request' });
          }
        });
        model.addDocumentEventListener(saveListener);
        const fonts=new Set();
        for (const font of frame.getContainerWindow().getFontDescriptors?.() || []) if (font.Name) fonts.add(font.Name);
        let floatingForms=true;
        if(factory==='swriter' || factory==='scalc'){
          const ctx=bridge.getUnoComponentContext();
          const form=ctx.getServiceManager().createInstanceWithContext('com.sun.star.form.component.Form',ctx);
          floatingForms=Boolean(form);
          form?.dispose?.();
        }
        port.postMessage({ kind: 'ready', module: factory,fonts:[...fonts].sort(),preserveStructureLock,floatingForms });
      } else if(data.kind==='presentation-audio' && extension==='pptx'){
        let output='document.pptx';
        if(model.isModified()){
          output='narration-'+data.show+'.pptx';
          try{model.storeToURL('file:///tmp/'+output,[prop('FilterName',formats.pptx[1]),prop('Overwrite',true)]);}
          catch{return;}
        }
        port.postMessage({kind:'presentation-package',show:data.show,output});
      } else if (data.kind === 'animated-show' && formats[extension][0] === 'simpress') {
        const output = 'animated-' + data.sequence + '.svg';
        exportSlideShow(output);
        port.postMessage({kind:'animated-ready', output, sequence:data.sequence});
      } else if (data.kind === 'render-slide' && formats[extension][0] === 'simpress') {
        renderSlide(data);
      } else if(data.kind==='rehearsal-timings' && formats[extension][0]==='simpress'){
        const pages=model.getDrawPages();
        const times=data.times;
        if (!Array.isArray(times) || !times.length || !times.every(([index,seconds])=>
          Number.isInteger(index) && index>=0 && index<pages.getCount() && Number.isFinite(seconds) && seconds>0)) return;
        const undo=model.getUndoManager();
        undo.enterUndoContext('Rehearse slide timings');
        try{
          for(const [index,seconds] of times){
            const page=pages.getByIndex(index);
            // This PPTX exporter writes advance times in whole seconds and omits
            // a transition without a timing override when there is no effect.
            const duration=extension==='pptx' || extension==='ppt' ? Math.max(1,Math.round(seconds)) : seconds;
            if(!page.getPropertyValue('TransitionType')){
              page.setPropertyValue('TransitionDuration',new bridge.Any(bridge.type.double,0));
            }
            page.setPropertyValue('HighResDuration',new bridge.Any(bridge.type.double,duration));
            page.setPropertyValue('Change',new bridge.Any(bridge.type.long,1));
          }
          model.setModified(true);
        }finally{undo.leaveUndoContext();}
        port.postMessage({kind:'view-feedback',message:'Slide timings applied.'});
      } else if(data.kind==='read-validation' && formats[extension][0]==='scalc'){
        readValidation();
      } else if(data.kind==='set-validation' && formats[extension][0]==='scalc'){
        applyValidation(data.rule);
      } else if(data.kind==='sheet-functions' && formats[extension][0]==='scalc'){
        try {
          const ctx=bridge.getUnoComponentContext();
          functionDescriptions ??= ctx.getServiceManager().createInstanceWithContext('com.sun.star.sheet.FunctionDescriptions',ctx);
          let result;
          if(data.name){
            const description=functionDescriptions.getByName(data.name).find(p=>p.Name==='Description');
            result=description ? bridge.fromAny(description.Value) : '';
          }else result=functionDescriptions.getElementNames();
          port.postMessage({kind:'sheet-functions',name:data.name,result});
        }catch{
          port.postMessage({kind:'sheet-functions',name:data.name,error:'The function library could not be loaded. Try again.'});
        }
      } else if(data.kind==='navigation-state') {
        sheetCharts?.themeActive(revision);
        selectionState(data);
      } else if(data.kind==='rename-sheet' && formats[extension][0]==='scalc'){
        const sheets=model.getSheets(),name=data.name.trim();
        let problem;
        if(!canChangeWorksheets() || !sheets.hasByName(data.sheet))problem='This workbook does not allow renaming this worksheet.';
        else if(!name || name.length>31 || /[\\/?*:\[\]]/.test(name) || /^'|'$/.test(name))problem='Use a worksheet name of up to 31 characters without brackets, slashes, colons, question marks or asterisks. Avoid apostrophes at either end.';
        else if(sheets.getElementNames().some(existing=>existing!==data.sheet && existing.toLowerCase()===name.toLowerCase()))problem='A worksheet already has that name.';
        if(problem)port.postMessage({kind:'view-feedback',message:problem});
        else sheets.getByName(data.sheet).setName(name);
        selectionState();
      } else if(['delete-sheet','duplicate-sheet','move-sheet','hide-sheet'].includes(data.kind) && formats[extension][0]==='scalc'){
        changeWorksheet(data);selectionState();
      } else if(data.kind==='reorder-sheet' && formats[extension][0]==='scalc'){
        reorderWorksheet(data);selectionState();
      } else if(data.kind==='unhide-sheets' && formats[extension][0]==='scalc'){
        unhideWorksheets(data.sheets);selectionState();
      } else if(['sheet-color','protect-sheet','unprotect-sheet'].includes(data.kind) && formats[extension][0]==='scalc'){
        setWorksheetAppearance(data);selectionState();
        if(data.kind!=='sheet-color')port.postMessage({kind:'view-feedback',
          message:data.kind==='protect-sheet'?'Worksheet protected.':'Worksheet unprotected.'});
      } else if(data.kind==='transfer-worksheet' && formats[extension][0]==='scalc'){
        transferWorksheet(data);
      } else if(data.kind==='finish-worksheet-move' && formats[extension][0]==='scalc'){
        if(data.revision!==revision)throw Error('The source workbook changed after the destination copy was created.');
        changeWorksheet({...data,kind:'delete-sheet'});selectionState();
        port.postMessage({kind:'worksheet-transfer-result',id:data.id});
      } else if(data.kind==='add-sheet' && formats[extension][0]==='scalc') {
        if(!canChangeWorksheets()) {
          port.postMessage({kind:'view-feedback',message:'This workbook does not allow adding worksheets.'});
          selectionState();
          return;
        }
        const sheets=model.getSheets();
        const usedNames=new Set(sheets.getElementNames().map(name=>name.toLowerCase()));
        let number=sheets.getCount()+1;
        while(usedNames.has('sheet '+number))number++;
        const name='Sheet '+number;
        sheets.insertNewByName(name,sheets.getCount());
        const added=sheets.getByName(name);
        const controller=model.getCurrentController();
        controller.setActiveSheet(added);
        controller.select(added.getCellByPosition(0,0));
        selectionState();
      } else if(['select-sheet','select-cell','cell-entry'].includes(data.kind) && formats[extension][0]==='scalc') {
        const controller=model.getCurrentController();
        const sheet=data.kind==='select-cell' ? controller.getActiveSheet() : model.getSheets().getByName(data.sheet);
        if(data.kind==='select-sheet') controller.setActiveSheet(sheet);
        else if(data.kind==='select-cell') {
          const address=data.address.trim();
          const qualified=/^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(address);
          const reference=qualified?qualified[3]:address;
          const names=model.getPropertyValue('NamedRanges');
          let targetSheet=sheet,target;
          if(qualified){
            const name=qualified[1]?.replaceAll("''","'") || qualified[2];
            const match=model.getSheets().getElementNames().find(value=>value.toLowerCase()===name.toLowerCase());
            if(!match)throw Error('Worksheet not found.');
            targetSheet=model.getSheets().getByName(match);
          }else if(names.hasByName(reference)){
            target=names.getByName(reference).getReferredCells();
            if(!target)throw Error('This name does not refer to cells.');
            targetSheet=target.getSpreadsheet();
          }
          if(!targetSheet.getPropertyValue('IsVisible'))throw Error('Unhide the worksheet before navigating to it.');
          target=target || targetSheet.getCellRangeByName(reference.toUpperCase());
          if(targetSheet.getName()!==sheet.getName())controller.setActiveSheet(targetSheet);
          // Selecting a range alone can leave Calc in drawing-object mode after editing an equation.
          if(!controller.getSelection()?.getRangeAddress?.()){
            const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
            dispatcher.executeDispatch(nativeDispatchProvider,'.uno:GoToCell','_self',0,[prop('ToPoint',target.getPropertyValue('AbsoluteName')),prop('SynchronMode',true)]);
          }
          controller.select(target);
        }
        else {
          const target=sheet.getCellRangeByName(data.address).getCellByPosition(0,0);
          if(model.isReadonly()){
            selectionState();
            port.postMessage({kind:'view-feedback',message:'This workbook is read only.'});return;
          }
          if (sheet.isProtected() && target.getPropertyValue('CellProtection').IsLocked) {
            selectionState();
            port.postMessage({kind:'view-feedback',message:'This cell is protected.'});return;
          }
          const formula=compatibleFormula(data.value);
          const validation=target.getPropertyValue('Validation');
          if (validation.getPropertyValue('Type')===css.sheet.ValidationType.ANY) {
            if(!setLookupArray(sheet,target,data.value,formula))target.setPropertyValue('FormulaLocal',formula);
          } else {
            controller.setActiveSheet(sheet);controller.select(target);
            const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
            dispatcher.executeDispatch(nativeDispatchProvider,'.uno:EnterString','_self',0,[
              prop('StringName',formula),prop('DontCommit',true)]);
            dispatcher.executeDispatch(nativeDispatchProvider,'.uno:AcceptFormula','_self',0,[]);
          }
          if (data.returnToCell) {controller.setActiveSheet(sheet);controller.select(target);}
        }
        selectionState({addressRequest:data.addressRequest});
      } else if(data.kind==='goal-seek' && formats[extension][0]==='scalc'){
        const sheet=model.getSheets().getByName(data.sheet);
        const cell=address=>{
          if(!/^\$?[a-z]{1,3}\$?[1-9]\d*$/i.test(address))throw Error('Enter a single cell on the active worksheet.');
          return sheet.getCellRangeByName(address.toUpperCase()).getCellByPosition(0,0);
        };
        const formula=cell(data.formula),variable=cell(data.variable);
        if(model.isReadonly() || sheet.isProtected() && variable.getPropertyValue('CellProtection').IsLocked)
          throw Error('The changing cell is read only.');
        if(!formula.getFormula().startsWith('='))throw Error(data.sheet+'!'+data.formula+' must contain a formula.');
        if(![css.table.CellContentType.VALUE,css.table.CellContentType.EMPTY].includes(variable.getType()))
          throw Error('The changing cell must contain a number or be empty.');
        if(!Number.isFinite(data.target))throw Error('Enter a numeric target.');
        if(data.preview && data.preview.revision!==revision)throw Error('The worksheet changed. Calculate again.');
        const answer=model.seekGoal(formula.getCellAddress(),variable.getCellAddress(),String(data.target));
        if(!Number.isFinite(answer.Result) || !Number.isFinite(answer.Divergence) || answer.Divergence>=Number.MAX_VALUE)
          throw Error('No solution was found. Check the formula and starting value.');
        if(!data.preview){
          port.postMessage({kind:'goal-result',id:data.id,preview:{result:answer.Result,revision}});return;
        }
        if(answer.Result!==data.preview.result)throw Error('The solution changed. Calculate again.');
        if(variable.getPropertyValue('Validation').getPropertyValue('Type')!==css.sheet.ValidationType.ANY)
          throw Error('Apply the proposed value through the cell’s validation rule.');
        variable.setValue(answer.Result);
        selectionState();port.postMessage({kind:'goal-result',id:data.id,applied:true});
      } else if(data.kind==='selection-statistic' && formats[extension][0]==='scalc'){
        if(['SUM','AVERAGE','COUNT','COUNTNUMS','MIN','MAX'].includes(data.statistic))statistic=data.statistic;
        selectionState();
      } else if(data.kind==='read-outline' && formats[extension][0]==='swriter'){
        sendDocumentOutline();
      } else if(data.kind==='jump-heading' && formats[extension][0]==='swriter'){
        if(revision!==outlineRevision || data.revision!==outlineRevision){sendDocumentOutline();return;}
        const range=outlineRanges[data.index];
        if(range)model.getCurrentController().getViewCursor().gotoRange(range,false);
      } else if(data.kind==='reorder-page' && ['simpress','sdraw'].includes(formats[extension][0])){
        const pages=model.getDrawPages(),controller=model.getCurrentController(),count=pages.getCount();
        if(model.isReadonly() || data.revision!==revision || ![data.from,data.to].every(i=>Number.isInteger(i) && i>=0 && i<count)){
          throw Error('The page order changed. Select the page again.');
        }
        const page=pages.getByIndex(data.from);
        const ctx=bridge.getUnoComponentContext(),framework=css.drawing.framework;
        const config=controller.getConfigurationController(),prior=config.getRequestedConfiguration();
        const sorter=framework.ResourceId.createWithAnchorURL(ctx,'private:resource/view/SlideSorter','private:resource/pane/CenterPane');
        const toolkit=css.awt.Toolkit.create(ctx);
        const update=()=>{config.update();toolkit.processEventsToIdle();};
        const step=Math.sign(data.to-data.from),undo=model.getUndoManager();
        const dispatch=css.frame.DispatchHelper.create(ctx);
        try{
          config.requestResourceActivation(sorter,framework.ResourceActivationMode.REPLACE);
          update();
          const view=config.getResource(sorter);
          if(!view)throw Error('The page sorter could not be opened.');
          undo.enterUndoContext('Reorder pages');
          let moved=false,complete=false;
          try{
            for(let index=data.from;index!==data.to;index+=step){
              controller.setCurrentPage(page);
              dispatch.executeDispatch(nativeDispatchProvider,step<0?'.uno:MovePageUp':'.uno:MovePageDown','_self',0,[prop('SynchronMode',true)]);
              if(page.getPropertyValue('Number')!==index+step+1)throw Error('The editor could not move the selected page.');
              moved=true;
            }
            complete=true;
          }finally{undo.leaveUndoContext();if(moved && !complete)undo.undo();}
        }finally{
          config.restoreConfiguration(prior);update();controller.setCurrentPage(page);
        }
        selectionState({focusSlide:true});
      } else if (data.kind==='select-page') {
        model.getCurrentController().setCurrentPage(model.getDrawPages().getByIndex(data.index));
        selectionState();
      } else if (['copy-slide','paste-slide'].includes(data.kind) && formats[extension][0]==='simpress') {
        const pages=model.getDrawPages();
        const target=pages.getByIndex(data.index);
        if(data.kind==='copy-slide'){
          copiedSlide=target;
          port.postMessage({kind:'view-feedback',message:'Slide copied.'});
          return;
        }
        if(!copiedSlide)throw Error('Copy a slide from this presentation first.');
        if(model.isReadonly())throw Error('This presentation is read only.');
        const controller=model.getCurrentController(), count=pages.getCount();
        const sourceIndex=copiedSlide.getPropertyValue('Number')-1;
        if(sourceIndex<0 || sourceIndex>=count || pages.getByIndex(sourceIndex).getName()!==copiedSlide.getName()){
          throw Error('Copy a slide again before pasting.');
        }
        const insertion=data.index+1;
        controller.setCurrentPage(copiedSlide);
        const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
        dispatcher.executeDispatch(nativeDispatchProvider,'.uno:DuplicatePage','_self',0,[
          prop('InsertPos',new bridge.Any(bridge.type.unsigned_short,insertion)),prop('SynchronMode',true)
        ]);
        if(pages.getCount()!==count+1 || controller.getCurrentPage().getPropertyValue('Number')!==insertion+1){
          if(pages.getCount()>count)model.getUndoManager().undo();
          controller.setCurrentPage(target);
          throw Error('The editor could not paste after the selected slide.');
        }
        selectionState({focusSlide:true});
      } else if (data.kind==='select-layer' && formats[extension][0]==='sdraw') {
        const layers=model.getLayerManager();
        if (layers.hasByName(data.name)) model.getCurrentController().setPropertyValue('ActiveLayer',layers.getByName(data.name));
        selectionState();
      } else if (['read-layer','edit-layer'].includes(data.kind) && formats[extension][0]==='sdraw'){
        const controller=model.getCurrentController(),layers=model.getLayerManager();
        const current=controller.getPropertyValue('ActiveLayer'),original=current.getPropertyValue('Name');
        const builtIn=['layout','background','backgroundobjects','controls','measurelines'].includes(original);
        const respond=values=>port.postMessage({kind:'layer-result',...values});
        if(model.isReadonly()){respond({error:'This drawing is read only.'});return;}
        if(data.kind==='read-layer'){
          let next=1;
          while(layers.hasByName('Layer '+next))next++;
          respond({create:data.create,original,name:data.create ? 'Layer '+next : original,canRename:data.create || !builtIn,
            visible:data.create || current.getPropertyValue('IsVisible'),printable:data.create || current.getPropertyValue('IsPrintable'),
            locked:!data.create && current.getPropertyValue('IsLocked')});
          return;
        }
        const name=String(data.name || '').trim();
        if(!name){respond({error:'Enter a layer name.'});return;}
        if(!data.create && (original!==data.original || (builtIn && name!==original))){
          respond({error:'Select the layer again before editing it.'});return;
        }
        if((data.create || name!==original) && layers.getElementNames().some(existing=>existing.toLowerCase()===name.toLowerCase())){
          respond({error:'A layer with that name already exists.'});return;
        }
        const command=data.create ? '.uno:InsertLayer' : '.uno:ModifyLayer';
        css.frame.DispatchHelper.create(bridge.getUnoComponentContext()).executeDispatch(nativeDispatchProvider,command,'_self',0,[
          prop('LayerName',name),prop('IsVisible',!!data.visible),prop('IsPrintable',!!data.printable),prop('IsLocked',!!data.locked)
        ]);
        if(!layers.hasByName(name)){respond({error:'The drawing could not apply this layer change.'});return;}
        respond({saved:true});selectionState();
      } else if(data.kind==='page-thumb') {
        const pages=model.getDrawPages();
        if (data.index<0 || data.index>=pages.getCount()) return;
        const output='thumbnail-'+data.index+'-'+data.revision+'.png';
        renderPageImage(pages.getByIndex(data.index),output,'image/png',288,288);
        port.postMessage({kind:'page-thumb',index:data.index,revision:data.revision,output});
      } else if (data.kind==='adaptive-layout' && formats[extension][0]==='swriter') {
        const view=model.getCurrentController().getViewSettings();
        const modified=model.isModified();
        writing=true;
        try {
          if (data.narrow && !printLayout) {
            printLayout={online:view.getPropertyValue('ShowOnlineLayout'),type:view.getPropertyValue('ZoomType'),zoom:view.getPropertyValue('ZoomValue')};
            view.setPropertyValue('ShowOnlineLayout',true);
            view.setPropertyValue('ZoomValue',new bridge.Any(bridge.type.short,100));
          } else if(!data.narrow && printLayout) {
            view.setPropertyValue('ShowOnlineLayout',printLayout.online);
            view.setPropertyValue('ZoomValue',new bridge.Any(bridge.type.short,printLayout.zoom));
            view.setPropertyValue('ZoomType',new bridge.Any(bridge.type.short,printLayout.type));
            printLayout=null;
          }
        } finally {
          if(model.isModified()!==modified)model.setModified(modified);
          writing=false;
        }
      } else if (data.kind === 'zoom') {
        const controller=model.getCurrentController(),writer=formats[extension][0]==='swriter';
        const view=writer ? controller.getViewSettings() : controller;
        const set=(property,value)=>view.setPropertyValue(property,new bridge.Any(bridge.type.short,value));
        if (writer && ['width','page'].includes(data.value)) {
          view.setPropertyValue('ShowOnlineLayout',false);
          printLayout=null;
          set('ZoomType',data.value==='width' ? css.view.DocumentZoomType.PAGE_WIDTH : css.view.DocumentZoomType.ENTIRE_PAGE);
        } else if ([50,75,100,125,150,200].includes(Number(data.value))) {
          if(writer)set('ZoomType',css.view.DocumentZoomType.BY_VALUE);
          set('ZoomValue',Number(data.value));
        }
      } else if (data.kind === 'selection-color') {
        const moduleName=formats[extension][0];
        const controller=model.getCurrentController();
        const allowed=moduleName==='swriter' ? ['CharColor','CharBackColor'] : moduleName==='scalc' ? ['CharColor','CellBackColor'] : [];
        if (!allowed.includes(data.property) || (data.value!==null && !/^#[0-9a-f]{6}$/i.test(data.value))) return;
        const range=moduleName==='swriter' ? controller.getViewCursor() : controller.getSelection();
        if (!range?.getPropertySetInfo?.()?.hasPropertyByName(data.property)) {
          port.postMessage({kind:'view-feedback',message:'Select text or cells to apply a color.'});return;
        }
        const value=data.value===null?-1:parseInt(data.value.slice(1),16);
        range.setPropertyValue(data.property,new bridge.Any(bridge.type.long,value));
      } else if (data.kind === 'font-format') {
        const d=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
        if (typeof data.font==='string' && data.font.trim() && data.font.length<=128 && !/[\x00-\x1f]/.test(data.font))
          d.executeDispatch(nativeDispatchProvider,'.uno:CharFontName','_self',0,[prop('CharFontName.FamilyName',data.font),prop('SynchronMode',true)]);
        if (Number.isFinite(data.size) && data.size >= 1 && data.size <= 200)
          d.executeDispatch(nativeDispatchProvider,'.uno:FontHeight','_self',0,[prop('FontHeight.Height',new bridge.Any(bridge.type.float,data.size)),prop('SynchronMode',true)]);
      } else if (data.kind === 'hide-startup-toolbars') {
        // Impress and Draw create a second native toolbar when their first page view activates.
        desktopControls?.(false);
      } else if (data.kind === 'desktop-controls') {
        if (data.show) {
          model.getCurrentController().getFrame().getPropertyValue('LayoutManager').setVisible(true);
          desktopControls?.(true);
          showScrollbars(true);
        } else setCompactView();
      } else if (data.kind==='move-text-cursor' && formats[extension][0]==='swriter'){
        const cursor=model.getCurrentController().getViewCursor();
        const extend=data.extend===true;
        if(data.boundary==='start')cursor.gotoStart(extend);
        if(data.boundary==='end')cursor.gotoEnd(extend);
        if(data.boundary==='line-start')cursor.gotoStartOfLine(extend);
        if(data.boundary==='line-end')cursor.gotoEndOfLine(extend);
      } else if (data.kind === 'edit-shortcut') {
        // The native controller resolves the action against the current selection,
        // including when the command's ribbon tab is closed.
        if (!['SelectAll','Bold','Copy','Cut','Italic','Underline','Undo','Redo','SearchDialog',
              'GoLeft','GoRight','GoUp','GoDown'].includes(data.command)) return;
        const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
        dispatcher.executeDispatch(nativeDispatchProvider,'.uno:'+data.command,'_self',0,
          data.command==='SearchDialog' ? [] : [prop('SynchronMode',true)]);
        if(data.focusSlide && formats[extension][0]==='simpress')selectionState({focusSlide:true});
        else port.postMessage({kind:'navigation-dirty'});
      } else if (data.kind === 'watch') {
        try { watchCommands(data); }
        finally { port.postMessage({kind:'watch-ready', generation:data.generation}); }
      } else if (data.kind === 'check-formulas' && formats[extension][0] === 'scalc') {
        checkFormulas();
      } else if (data.kind === 'transition' && formats[extension][0] === 'simpress') {
        const types = css.animations.TransitionType;
        const variants = css.animations.TransitionSubType;
        const presets = { None: [0, 0], Fade: [types.FADE, variants.CROSSFADE], Wipe: [types.BARWIPE, variants.LEFTTORIGHT],
          Push: [types.PUSHWIPE, variants.FROMLEFT], Dissolve: [types.DISSOLVE, variants.DEFAULT] };
        if (!Object.hasOwn(presets, data.effect)) return;
        const page = model.getCurrentController().getCurrentPage();
        const [type, subtype] = presets[data.effect];
        page.setPropertyValue('TransitionType', new bridge.Any(bridge.type.short, type));
        page.setPropertyValue('TransitionSubtype', new bridge.Any(bridge.type.short, subtype));
        model.setModified(true);
      } else if (data.kind === 'show-cell' && formats[extension][0] === 'scalc') {
        const sheet = model.getSheets().getByName(data.name);
        const controller = model.getCurrentController();
        controller.setActiveSheet(sheet);
        controller.select(sheet.getCellByPosition(data.col, data.row));
      } else if (data.kind === 'command' && data.generation !== generation) {
        if (data.dimensions) port.postMessage({kind:'table-result',error:'The active tool group changed. Choose Insert again.'});
        if (data.pointerTool) port.postMessage({kind:'pointer-tool',request:data.request});
      } else if (data.kind === 'command') {
        const tool = observed.get(data.id);
        if (!tool?.state?.enabled) {
          if (data.pointerTool) port.postMessage({kind:'pointer-tool',request:data.request});
          const message = 'This tool is unavailable for the current selection.';
          if (data.dimensions) port.postMessage({kind:'table-result',error:message});
          else port.postMessage({kind:'view-feedback',message});
          return;
        }
        // Activate drawing tools on the UI thread before acknowledging the pointer tool.
        if (data.id === '.uno:InsertTable' && data.dimensions && !data.dimensions.advanced) {
          const {rows, columns} = data.dimensions;
          if (!Number.isInteger(rows) || rows < 1 || rows > 100 || !Number.isInteger(columns) || columns < 1 || columns > 63)
            throw Error('Invalid table dimensions');
          const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          const tables = model.getTextTables?.();
          const previous = tables && new Set(tables.getElementNames());
          dispatcher.executeDispatch(nativeDispatchProvider, data.id, '_self', 0, [
            prop('Rows',new bridge.Any(bridge.type.short,rows)), prop('Columns',new bridge.Any(bridge.type.short,columns))
          ]);
          if (tables) {
            const name = tables.getElementNames().find(name => !previous.has(name));
            if (!name) throw Error('The document did not accept the table.');
            const firstCell = tables.getByName(name).getCellByName('A1');
            try { model.getCurrentController().getViewCursor().gotoRange(firstCell.getStart(),false); }
            catch { port.postMessage({kind:'view-feedback',message:'Table inserted. Select its first cell to type.'}); }
          }
          port.postMessage({kind:'table-result'});
        } else if (shapeSettings.has(data.id) && Number.isFinite(data.value)) {
          const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          dispatcher.executeDispatch(nativeDispatchProvider,data.id,'_self',0,[
            prop(data.id.slice(5),new bridge.Any(shapeSettings.get(data.id),data.value))]);
        } else if (['.uno:Color','.uno:CharBackColor','.uno:BackgroundColor'].includes(data.id) && (data.color===null || /^#[0-9a-f]{6}$/i.test(data.color))) {
          const color=data.color===null?-1:parseInt(data.color.slice(1),16);
          const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          dispatcher.executeDispatch(nativeDispatchProvider,data.id,'_self',0,[prop(data.id.slice(5),new bridge.Any(bridge.type.long,color)),prop('SynchronMode',true)]);
        } else if (data.id === '.uno:AssignLayout' && formats[extension][0] === 'simpress' && Number.isInteger(data.layout)) {
          const page = model.getCurrentController().getCurrentPage();
          const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          dispatcher.executeDispatch(nativeDispatchProvider, data.id, '_self', 0, [
            prop('WhatPage',new bridge.Any(bridge.type.unsigned_short,page.getPropertyValue('Number')-1)),
            prop('WhatLayout',new bridge.Any(bridge.type.unsigned_short,data.layout)), prop('SynchronMode',true)
          ]);
          port.postMessage({kind:'navigation-dirty'});
        } else if (data.pointerTool) {
          const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          const activate=()=>dispatcher.executeDispatch(nativeDispatchProvider,data.id,'_self',0,[prop('SynchronMode',true)]);
          activate();
          // Draw keeps the current tool active across strokes when it is selected twice.
          if(formats[extension][0]==='sdraw' && data.id==='.uno:Freeline_Unfilled')activate();
          // The dispatcher can return before the UI loop installs the mouse tool.
          const uiQueue=css.awt.AsyncCallback.create(bridge.getUnoComponentContext());
          uiQueue.addCallback(bridge.unoObject([css.awt.XCallback],{
            notify(){port.postMessage({kind:'pointer-tool',request:data.request});}
          }),null);
        } else if (orderedEdits.has(data.id) || /^\.uno:Distribute(Horz|Vert)/.test(data.id)) {
          const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          dispatcher.executeDispatch(nativeDispatchProvider,data.id,'_self',0,[prop('SynchronMode',true)]);
          port.postMessage({kind:'navigation-dirty'});
        } else tool.dispatch.dispatch(tool.url, []);
      } else if (data.kind === 'choice-action') {
        choiceDialogs?.apply(data);
      } else if (data.kind === 'equation-selection') {
        const source = formats[extension][0] !== 'swriter' ? selectedEquation()?.value : '';
        port.postMessage({kind:'equation-selection', source:source || ''});
      } else if (data.kind === 'insert-content') {
        const undo = model.getUndoManager();
        undo.enterUndoContext('Insert ' + data.mode);
        try {
          if (data.mode === 'comment') insertComment(data.value);
          else insertContent(data.mode, data.mode === 'equation' && data.mathML ? readMathML(data.mathML) : data.value);
          port.postMessage({kind:'insertion-result'});
          port.postMessage({kind:'navigation-dirty'});
        } finally { undo.leaveUndoContext(); }
      } else if (data.kind === 'clipboard-graphics') {
        const clipboard=css.datatransfer.clipboard.SystemClipboard.create(bridge.getUnoComponentContext());
        const selection=clipboard.getContents();
        const formats={};
        for(const flavor of selection?.getTransferDataFlavors() || []){
          const mime=flavor.MimeType.split(';')[0];
          if(mime==='image/png' || mime==='application/x-openoffice-drawing'){
            const bytes=Uint8Array.from(bridge.fromAny(selection.getTransferData(flavor)));
            if(bytes.length)formats[mime==='image/png'?'png':'drawing']=bytes;
          }
        }
        port.postMessage({kind:data.kind,token:data.token,...formats},Object.values(formats).map(bytes=>bytes.buffer));
      } else if (data.kind === 'paste-native-drawing' && ['simpress','sdraw'].includes(formats[extension][0])) {
        if (!model.isReadonly()) {
          css.frame.DispatchHelper.create(bridge.getUnoComponentContext()).executeDispatch(nativeDispatchProvider,'.uno:Paste','_self',0,[prop('SynchronMode',true)]);
          port.postMessage({kind:'navigation-dirty'});
        }
      } else if (data.kind === 'paste-content') {
        const controller=model.getCurrentController();
        const selection=controller.getSelection();
        if(model.isReadonly() || (formats[extension][0]==='scalc' && controller.getActiveSheet().isProtected() && selection.getPropertyValue('CellProtection')?.IsLocked)){
          port.postMessage({kind:'view-feedback',message:'This selection is read only.'});return;
        }
        const html=data.parts.find(part=>part.type==='text/html');
        if(formats[extension][0]==='scalc' && html){
          pasteSpreadsheetHtml(controller,html.data);
          port.postMessage({kind:'navigation-dirty'});return;
        }
        const bytes=bridge.type.sequence(bridge.type.byte);
        const contents=new Map();
        for(const {type,data:value} of data.parts){
          if(type==='text/plain' && typeof value==='string')contents.set('text/plain;charset=utf-16',{type:bridge.type.string,value});
          if(type==='text/html' && typeof value==='string')contents.set(type,{type:bytes,value:new TextEncoder().encode(value)});
          if(type==='image/png' && value instanceof Uint8Array)contents.set(type,{type:bytes,value});
          if(type==='web application/x-openoffice-drawing' && value instanceof Uint8Array && ['sdraw','simpress'].includes(formats[extension][0])){
            contents.set('application/x-openoffice-drawing;windows_formatname="Drawing Format"',{type:bytes,value});
          }
        }
        if(!contents.size)return;
        const ctx=bridge.getUnoComponentContext();
        const plain=contents.get('text/plain;charset=utf-16');
        // The engine writes plain text to the OS but keeps the richer Office payload internally.
        // Reuse that payload only while the browser clipboard still matches it.
        if(plain && contents.size===1 && data.preferNative){
          const clipboard=ctx.getServiceManager().createInstanceWithContext('com.sun.star.datatransfer.clipboard.SystemClipboard',ctx);
          const native=clipboard?.getContents(),flavor=native?.getTransferDataFlavors().find(f=>f.MimeType==='text/plain;charset=utf-16');
          if(flavor && bridge.fromAny(native.getTransferData(flavor))===plain.value){
            css.frame.DispatchHelper.create(ctx).executeDispatch(nativeDispatchProvider,'.uno:Paste','_self',0,[prop('SynchronMode',true)]);
            port.postMessage({kind:'navigation-dirty'});return;
          }
        }
        const flavors=Array.from(contents,([MimeType,entry])=>new css.datatransfer.DataFlavor({MimeType,HumanPresentableName:MimeType,DataType:entry.type}));
        const transferable=bridge.unoObject([css.datatransfer.XTransferable],{
          getTransferDataFlavors:()=>flavors,
          isDataFlavorSupported:flavor=>contents.has(flavor.MimeType),
          getTransferData(flavor){
            const entry=contents.get(flavor.MimeType);
            if(!entry)throw new css.datatransfer.UnsupportedFlavorException();
            // UNO sequence<byte> uses signed bytes and the bridge accepts an ordinary array.
            const value=entry.value instanceof Uint8Array
              ? Array.from(new Int8Array(entry.value.buffer,entry.value.byteOffset,entry.value.byteLength)) : entry.value;
            return new bridge.Any(entry.type,value);
          }
        });
        if (controller.insertTransferable) controller.insertTransferable(transferable);
        else {
          const clipboard=css.datatransfer.clipboard.SystemClipboard.create(ctx);
          clipboard.setContents(transferable,null);
          css.frame.DispatchHelper.create(ctx).executeDispatch(nativeDispatchProvider,'.uno:Paste','_self',0,[prop('SynchronMode',true)]);
        }
        port.postMessage({kind:'navigation-dirty'});
      } else if (data.kind === 'review-file') {
        const factory=formats[extension][0];
        const allowed=factory==='swriter' ? ['docx','odt','doc','rtf'] : factory==='scalc' ? ['xlsx','ods','xls'] : [];
        const file=/^review-[a-f0-9-]{36}\.([a-z0-9]+)$/.exec(data.filename);
        if(!file || !allowed.includes(file[1]) || !['.uno:CompareDocuments','.uno:MergeDocuments'].includes(data.id))return;
        const isWriterMerge=factory==='swriter' && data.id==='.uno:MergeDocuments';
        const baseline=isWriterMerge && model.getRedlines().getCount()===0 ? 'file:///tmp/'+data.filename+'.original.odt' : null;
        const files=baseline && css.ucb.SimpleFileAccess.create(bridge.getUnoComponentContext());
        try {
          if(data.generation!==generation || !observed.get(data.id)?.state?.enabled){
            port.postMessage({kind:'view-feedback',message:'Return to Review and select the file again.'});return;
          }
          const dispatcher=css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
          function review(id,url) {
            const options=[prop('URL',url)];
            if(factory==='swriter' && id==='.uno:CompareDocuments')options.push(prop('NoAcceptDialog',true));
            const event=dispatcher.executeDispatch(nativeDispatchProvider,id,'_self',0,options);
            if(event?.State===css.frame.DispatchResultState.FAILURE)throw Error('Review failed');
            // Writer returns a difference count. Calc's return value is a slot result.
            return factory==='swriter' ? bridge.fromAny(event?.Result) : undefined;
          }
          // Writer can copy an insertion at the start of a paragraph without retaining
          // its review mark. Keep a baseline so the user can still accept or reject it.
          if(baseline)writeOffice(()=>model.storeToURL(baseline,[prop('FilterName',formats.odt[1]),prop('Overwrite',true)]));
          const count=review(data.id,'file:///tmp/'+data.filename);
          let message=data.id==='.uno:CompareDocuments' ? 'Comparison finished.' : 'Merge finished.';
          if(typeof count==='number' && count<=0)message=count===0 ? 'No changes found.' : 'The editor could not read the selected file.';
          else if(baseline && count>0 && !model.getRedlines().getCount()){
            review('.uno:CompareDocuments',baseline);
            message=model.getRedlines().getCount() ? 'Merge finished. Review marks were rebuilt from the original document.' :
              'The changes were merged, but the editor could not recreate their review marks.';
          }
          port.postMessage({kind:'view-feedback',message});
          port.postMessage({kind:'navigation-dirty'});
        } catch {
          port.postMessage({kind:'view-feedback',message:'The editor could not read the file for this review.'});
        } finally {
          try { if(files && files.exists(baseline))files.kill(baseline); }
          finally {port.postMessage({kind:'review-file-consumed',filename:data.filename});}
        }
      } else if (data.kind === 'insert-picture') {
        const dispatcher = css.frame.DispatchHelper.create(bridge.getUnoComponentContext());
        try {
          dispatcher.executeDispatch(nativeDispatchProvider, '.uno:InsertGraphic', '_self', 0,
            [prop('FileName', 'file:///tmp/' + data.filename), prop('AsLink', false)]);
        } finally { port.postMessage({ kind: 'picture-consumed', filename: data.filename }); }
      } else if (data.kind === 'convert') {
        if(data.recalculate && formats[extension][0]==='scalc')model.calculateAll();
        if(['png-zip','svg-zip'].includes(data.format) && ['sdraw','simpress'].includes(formats[extension][0])){
          const pages=model.getDrawPages(),pageCount=pages.getCount(),pageIndex=data.pageIndex ?? 0;
          if(data.snapshotRevision!==undefined && revision!==data.snapshotRevision)throw Error('The file changed during export. Try again.');
          if(pageCount>65535)throw Error('This file has too many pages for a ZIP export.');
          const vector=data.format==='svg-zip',output='export-page-'+pageIndex+(vector?'.svg':'.png');
          renderPageImage(pages.getByIndex(pageIndex),output,vector?'image/svg+xml':'image/png',1920,3840);
          port.postMessage({kind:'converted',output,pageIndex,pageCount,revision});
          return;
        }
        if (['png', 'jpg'].includes(data.format) && ['sdraw', 'simpress'].includes(formats[extension][0])) {
          const output = 'page.' + data.format;
          renderPageImage(model.getCurrentController().getCurrentPage(), output, data.format === 'png' ? 'image/png' : 'image/jpeg', 1920);
          port.postMessage({ kind: 'converted', output });
          return;
        }
        const format = { pdf: formats[extension][0].slice(1) + '_pdf_Export',
          csv: 'Text - txt - csv (StarCalc)', svg: formats[extension][0].slice(1) + '_svg_Export' }[data.format] || formats[data.format]?.[1];
        if (!format) throw Error('Unknown export format');
        const pivotCharts=data.format==='xlsx' ? sheetCharts?.sync() : undefined;
        const output = 'export.' + data.format;
        const options = [prop('FilterName', format), prop('Overwrite', true)];
        if (data.format === 'csv') options.push(prop('FilterOptions', '44,34,76,1'));
        if (data.format === 'svg' && formats[extension][0] === 'simpress') {
          exportSlideShow(output);
        } else if (extension === 'ods' && ['xlsx','xls'].includes(data.format)) {
          writeOffice(()=>exportExcelCopy('file:///tmp/' + output,options));
        } else writeOffice(()=>model.storeToURL('file:///tmp/' + output, options));
        port.postMessage({ kind: 'converted', output,pivotCharts,hasLookupFallbacks,highlights:data.format==='xlsx'?worksheetTextHighlights():undefined });
      } else if (data.kind === 'save') {
        if (data.reuse && data.revision === revision && !model.isModified()) {
          port.postMessage({ kind: 'unchanged', revision });
          return;
        }
        const pivotCharts=extension==='xlsx' ? sheetCharts?.sync() : undefined;
        writeOffice(()=>model.store(),true);
        let text;
        try { text = contextText(); } catch { /* A text preview is optional for binary documents. */ }
        port.postMessage({ kind: 'saved', revision, text, sheetPreview,pivotCharts,hasLookupFallbacks,highlights:extension==='xlsx'?worksheetTextHighlights():undefined });
      } else if (data.kind==='query-view'){
        if(!['xlsx','xls','ods'].includes(extension)){
          port.postMessage({kind:'query-view',id:data.id,modified:model.isModified(),revision});return;
        }
        try{
          const controller=model.getCurrentController(),selection=controller.getSelection(),r=selection.getRangeAddress();
          port.postMessage({kind:'query-view',id:data.id,modified:model.isModified(),revision,tab:controller.getActiveSheet().getName(),range:[r.StartColumn,r.StartRow,r.EndColumn,r.EndRow]});
        }catch{port.postMessage({kind:'query-view',id:data.id,modified:true});}
      } else if(data.kind==='restore-query-view'){
        const {tab,range}=data.view,sheets=model.getSheets();
        if(sheets.hasByName(tab) && range?.length===4 && range.every(Number.isInteger)){
          const sheet=sheets.getByName(tab),controller=model.getCurrentController();
          controller.setActiveSheet(sheet);controller.select(sheet.getCellRangeByPosition(...range));
        }
      } else if (data.kind === 'check-edits') {
        // Check the live model on its own queue. A modify notification may still be in transit.
        port.postMessage({kind:'edit-state',modified:model.isModified(),revision,check:data.check});
      } else if (data.kind === 'chart-source') {
        try { port.postMessage({kind:'chart-source',id:data.id,...chartSource(data.worksheet)}); }
        catch(error){port.postMessage({kind:'chart-source',id:data.id,error:error.message || 'Could not read the active worksheet.'});}
      } else if (data.kind==='scout-pivot') {
        try{
          const result=buildPivotCharts(data.replacement);
          port.postMessage({kind:'scout-result',id:data.id,selection:result});
        }catch(error){port.postMessage({kind:'scout-result',id:data.id,error:error?.Message || error?.message || 'Could not build the pivot charts.'});}
      } else if (data.kind === 'scout-selection' || data.kind === 'scout-apply') {
        try {
          const selection=data.kind==='scout-selection' ? readScoutSelection(data.id) : applyScoutSelection(data.id,data.replacement);
          port.postMessage({kind:'scout-result',id:data.id,selection});
        }catch(error){
          port.postMessage({kind:'scout-result',id:data.id,error:error?.Message || error?.message || 'The selection could not be edited.'});
        }
      } else if (data.kind === 'context') {
        port.postMessage({ kind: 'context', text: contextText(), sheetPreview });
      }
    } catch (error) {
      if(data.kind==='read-validation' || data.kind==='set-validation'){
        port.postMessage({kind:'validation-result',error:error?.Message || error?.message || 'The selected range could not accept this rule.'});
        return;
      }
      if (data.kind === 'render-slide' || data.kind === 'animated-show') {
        console.warn('Slide preview', error?.message || error?.Message || String(error));
        port.postMessage({kind:'show-failed',sequence:data.sequence}); return;
      }
      if (['navigation-state','page-thumb','select-cell','select-sheet','add-sheet','rename-sheet','cell-entry','select-page','select-layer','desktop-controls'].includes(data.kind)) {
        if(data.kind==='rename-sheet')port.postMessage({kind:'view-feedback',message:'The worksheet could not be renamed.'});
        if(data.kind==='add-sheet')port.postMessage({kind:'view-feedback',message:'Could not add a worksheet to this workbook.'});
        if(data.kind==='select-cell' && data.addressRequest)selectionState({addressRequest:data.addressRequest});
        console.warn('Editor view',data.kind,error?.Message || error?.message || String(error));
        if (data.kind==='select-cell' || data.kind==='cell-entry') port.postMessage({kind:'view-feedback',message:error instanceof Error?error.message:'Check the cell reference and whether the sheet allows editing.'});
        return;
      }
      if(['delete-sheet','duplicate-sheet','move-sheet','hide-sheet','reorder-sheet','unhide-sheets','sheet-color','protect-sheet','unprotect-sheet'].includes(data.kind)){
        port.postMessage({kind:'view-feedback',message:error instanceof Error?error.message:'The worksheet change could not be applied.'});
        selectionState();return;
      }
      if(data.kind==='goal-seek'){
        port.postMessage({kind:'goal-result',id:data.id,error:error?.message || error?.Message || 'Check the formula, input cell and target.'});return;
      }
      if(['read-outline','jump-heading','reorder-page','selection-statistic'].includes(data.kind)){
        port.postMessage({kind:'view-feedback',message:error?.Message || error?.message || 'The editor could not complete the command.'});
        selectionState();return;
      }
      if(data.kind==='transfer-worksheet' || data.kind==='finish-worksheet-move'){
        port.postMessage({kind:'worksheet-transfer-result',id:data.id,error:error instanceof Error?error.message:'Could not copy the worksheet to the destination workbook.'});
        return;
      }
      if(data.kind==='clipboard-graphics'){port.postMessage({kind:data.kind,token:data.token});return;}
      if(['copy-slide','paste-slide'].includes(data.kind)){
        port.postMessage({kind:'view-feedback',message:error instanceof Error?error.message:'Copy the slide again before pasting.'});return;
      }
      if(data.kind==='read-layer' || data.kind==='edit-layer'){
        port.postMessage({kind:'layer-result',error:'The drawing could not apply this layer change.'});return;
      }
      if(data.kind==='paste-content' || data.kind==='paste-native-drawing'){
        console.warn('Office paste',error?.Message || error?.message || String(error));
        port.postMessage({kind:'view-feedback',message:'The clipboard content could not be pasted into this selection.'});return;
      }
      if (data.kind === 'insert-content') {
        const reason = error?.Message || error?.message || String(error);
        console.warn('Office insertion',reason);
        port.postMessage({kind:'insertion-result',error:reason.startsWith('Select ') ? reason : 'Insertion failed. Choose an editable location and try again.'});
        return;
      }
      if (data.kind === 'command') {
        if (data.dimensions) {
          port.postMessage({kind:'table-result',error:'Select an editable location and try inserting the table again.'});
          console.warn('Table insertion',error?.Message || error?.message || String(error));
          return;
        }
        if (data.pointerTool) port.postMessage({kind:'pointer-tool',request:data.request});
        console.warn('Office command', data.id, error?.Message || error?.message || String(error));
        port.postMessage({kind:'view-feedback',message:'This tool could not be applied to the current selection.'});
        return;
      }
      if (data.kind === 'check-formulas') { port.postMessage({ kind: 'formula-report', failed: true }); return; }
      if (data.kind === 'context') { port.postMessage({ kind: 'context', text: '' }); return; }
      if (data.kind === 'watch') { console.warn('Office toolbar update failed', String(error)); return; }
      console.error('Office ' + data.kind, error?.message || error?.Message || String(error));
      port.postMessage({ kind: 'error', message: data.kind === 'open'
        ? 'The office engine could not open this file.' : ['command', 'insert-picture'].includes(data.kind) ? 'This command is unavailable for the current selection.' : 'The office engine could not write this file.' });
    } finally {
      if(data.kind==='paste-content' && data.importId)port.postMessage({kind:'clipboard-imported',id:data.importId});
    }
  };
  port.postMessage({ kind: 'started' });
});

// The native chart model retains the PivotTable association that Calc's XLSX
// writer omits. Record it by worksheet and drawing order before serializing.
function sheetChartModels(model,css,bridge,prop,notify) {
  const known=new Set(),imported=new Map(),drawCounts=new Map(),linked=new Map(),checked=new Map();
  function visit(fn,onlySheet) {
    const sheets=model.getSheets();
    for(const sheetName of onlySheet ? [onlySheet] : sheets.getElementNames()){
      const page=sheets.getByName(sheetName).getDrawPage();
      drawCounts.set(sheetName,page.getCount());
      let index=0;
      for(let n=0;n<page.getCount();n++){
        const shape=page.getByIndex(n);
        if(shape.getShapeType()!=='com.sun.star.drawing.OLE2Shape')continue;
        if(shape.getPropertyValue('CLSID').toUpperCase()!=='12DCAE26-281F-416F-A234-C3086127382E')continue;
        const doc=shape.getPropertyValue('Model');
        if(!doc?.supportsService('com.sun.star.chart2.ChartDocument'))continue;
        fn(doc,sheetName,index++,shape.getPropertyValue('PersistName'),shape);
      }
    }
  }
  const color=n=>new bridge.Any(bridge.type.long,n);
  function titleText(object) {
    for(const run of object?.getTitleObject?.()?.getText() || [])run.setPropertyValue('CharColor',color(0xeeeeee));
  }
  function theme(doc) {
    const area=doc.getPageBackground(),diagram=doc.getFirstDiagram();
    if(!diagram)return false;
    area.setPropertyValue('FillStyle',css.drawing.FillStyle.SOLID);
    area.setPropertyValue('FillColor',color(0));
    const wall=diagram.getWall();
    wall?.setPropertyValue('FillStyle',css.drawing.FillStyle.NONE);
    titleText(doc);
    const legend=diagram.getLegend();
    legend?.setPropertyValue('CharColor',color(0xeeeeee));
    legend?.setPropertyValue('FillStyle',css.drawing.FillStyle.NONE);
    legend?.setPropertyValue('LineStyle',css.drawing.LineStyle.NONE);
    for(const cs of diagram.getCoordinateSystems()){
      // High/low and closing ticks are thin strokes on the chart canvas.
      for(const type of cs.getChartTypes()){
        if(type.getChartType()!=='com.sun.star.chart2.CandleStickChartType')continue;
        for(const series of type.getDataSeries()){
          const props=series.getPropertySetInfo();
          for(const [key,value] of [['Color',0xd5d5d5],['LineColor',0xd5d5d5],['LineWidth',45]])
            if(props.hasPropertyByName(key))series.setPropertyValue(key,color(value));
        }
      }
      for(let d=0;d<cs.getDimension();d++){
        for(let i=0;i<=cs.getMaximumAxisIndexByDimension(d);i++){
          const axis=cs.getAxisByDimension(d,i);
          if(!axis)continue;
          axis.setPropertyValue('CharColor',color(0xdddddd));
          titleText(axis);
          axis.getGridProperties()?.setPropertyValue('LineColor',color(0x414141));
        }
      }
    }
    return true;
  }
  function numericPivotX(doc,owner) {
    const pivotName=doc.getDataProvider()?.getPivotTableName?.(),sheet=model.getSheets().getByName(owner);
    if(!pivotName || !sheet.getDataPilotTables().hasByName(pivotName))return;
    const pivot=sheet.getDataPilotTables().getByName(pivotName);
    if(pivot.getRowFields().getCount()!==1)return;
    const categories=doc.getDataProvider().createDataSource([prop('CellRangeRepresentation','PT@categories'),prop('DataRowSource',css.chart.ChartDataRowSource.COLUMNS)]).getDataSequences();
    if(categories.length!==1)return;
    const labels=categories[0].getValues().getTextualData();
    if(!labels.length)return;
    const bounds=pivot.getOutputRangeByType(css.sheet.DataPilotOutputRangeType.RESULT),column=bounds.StartColumn-1;
    if(column<0 || bounds.StartRow+labels.length-1>bounds.EndRow)return;
    const range=sheet.getCellRangeByPosition(column,bounds.StartRow,column,bounds.StartRow+labels.length-1);
    const values=range.getDataArray();
    if(!values.every(([v],i)=>labels[i].trim()!=='' && Number(labels[i])===bridge.fromAny(v)))return;
    const address=range.getPropertyValue('AbsoluteName');
    return "'"+owner.replaceAll("'","''")+"'!"+address.slice(address.lastIndexOf('.')+1);
  }
  let cellProvider;
  function checkSeries(doc,owner) {
    for(const system of doc.getFirstDiagram()?.getCoordinateSystems() || []){
      for(const type of system.getChartTypes()){
        const kind=type.getChartType(),bubble=kind==='com.sun.star.chart2.BubbleChartType';
        if(kind==='com.sun.star.chart2.CandleStickChartType'){
          // Calc recreates the data sequences on every pivot refresh. Assign
          // stock roles by measure name, including after a manual Data > Refresh.
          for(const series of type.getDataSeries()){
            const seqs=series.getDataSequences();
            const roles=seqs.map(seq=>{
              const label=seq.getLabel()?.getTextualData()?.[0] || '';
              const name=String(label).replace(/^.*?\s+-\s+/,'').trim().toLowerCase();
              return ({open:'values-first',high:'values-max',low:'values-min',close:'values-last'})[name];
            });
            if(roles.length<3 || roles.some(r=>!r) || new Set(roles).size!==roles.length)continue;
            if(seqs.some((s,i)=>s.getValues().getPropertyValue('Role')!==roles[i])){
              seqs.forEach((s,i)=>s.getValues().setPropertyValue('Role',roles[i]));
              series.setData(seqs);
            }
          }
          continue;
        }
        if(!bubble && kind!=='com.sun.star.chart2.ScatterChartType')continue;
        const series=type.getDataSeries();
        const range=numericPivotX(doc,owner);
        if(range){
          for(const s of series){
            const sequences=s.getDataSequences(),x=sequences.find(seq=>seq.getValues()?.getPropertyValue('Role')==='values-x');
            if(x?.getValues().getSourceRangeRepresentation()===range)continue;
            cellProvider ??=model.createInstance('com.sun.star.chart2.data.DataProvider');
            const data=cellProvider.createDataSequenceByRangeRepresentation(range);
            if(!data?.getNumericalData().some(Number.isFinite))continue;
            data.setPropertyValue('Role','values-x');
            const ctx=bridge.getUnoComponentContext();
            const axis=ctx.getServiceManager().createInstanceWithContext('com.sun.star.chart2.data.LabeledDataSequence',ctx);
            axis.setValues(data);
            s.setData([axis,...sequences.filter(seq=>seq.getValues()?.getPropertyValue('Role')!=='values-x')]);
          }
        }
        if(!bubble)continue;
        const complete=series.filter(s=>{
          const roles=s.getDataSequences().map(seq=>seq.getValues()?.getPropertyValue('Role'));
          return roles.includes('values-y') && roles.includes('values-size');
        });
        if(complete.length && complete.length<series.length){
          type.setDataSeries(complete);
          notify('Bubble charts use pairs of measures for height and size. The unpaired measure is available in the PivotTable.');
        }
      }
    }
  }
  function track(doc,sheet,index,id,shape){
    if(known.has(id) || !theme(doc))return;
    known.add(id);
    const ws=model.getSheets().getByName(sheet),charts=ws.getPivotCharts();
    if(!charts.hasByName(id))return;
    linked.set(id,{doc,sheet});
    const name=charts.getByName(id).getPivotTableName(),tables=ws.getDataPilotTables();
    if(!tables.hasByName(name))return;
    const bounds=tables.getByName(name).getOutputRange();
    if(bounds.EndColumn+2>=ws.getColumns().getCount())return;
    const start=ws.getCellByPosition(bounds.StartColumn,bounds.StartRow).getPropertyValue('Position');
    const end=ws.getCellByPosition(bounds.EndColumn,bounds.EndRow);
    const last=end.getPropertyValue('Position'),size=end.getPropertyValue('Size');
    const pos=shape.getPosition(),box=shape.getSize();
    if(pos.X<last.X+size.Width && pos.X+box.Width>start.X && pos.Y<last.Y+size.Height && pos.Y+box.Height>start.Y){
      const next=ws.getCellByPosition(bounds.EndColumn+2,bounds.StartRow).getPropertyValue('Position');
      shape.setPosition(next);
    }
  }
  return {
    open(bindings=[]) {
      visit((doc,sheet,index,id)=>{
        known.add(id);
        const binding=bindings.find(b=>b.sheet===sheet && b.index===index);
        if(!binding)return;
        imported.set(id,binding);
        linked.set(id,{doc,sheet});
        const native=model.getSheets().getByName(sheet).getPivotCharts();
        if(native.hasByName(id))return;
        const owner=model.getSheets();
        if(!owner.hasByName(binding.owner) || !owner.getByName(binding.owner).getDataPilotTables().hasByName(binding.pivot))return;
        const provider=model.createInstance('com.sun.star.chart2.data.PivotTableDataProvider');
        if(!provider?.setPivotTableName)return;
        provider.setPivotTableName(binding.pivot);
        doc.attachDataProvider(provider);
        doc.attachNumberFormatsSupplier(model);
        doc.setArguments([prop('CellRangeRepresentation',binding.pivot),prop('HasCategories',true),prop('DataRowSource',css.chart.ChartDataRowSource.COLUMNS)]);
      });
    },
    themeActive(revision) {
      const sheet=model.getCurrentController().getActiveSheet(),name=sheet.getName();
      if(drawCounts.get(name)!==sheet.getDrawPage().getCount()){
        for(const [id,chart] of linked)if(chart.sheet===name)linked.delete(id);
        visit((doc,sheet,index,id,shape)=>{
          track(doc,sheet,index,id,shape);
          if(imported.has(id) || model.getSheets().getByName(sheet).getPivotCharts().hasByName(id))linked.set(id,{doc,sheet});
        },name);
        checked.delete(name);
      }
      if(checked.get(name)===revision)return;
      checked.set(name,revision);
      for(const chart of linked.values())if(chart.sheet===name)checkSeries(chart.doc,name);
    },
    sync() {
      const result=[];
      visit((doc,sheet,index,id,shape)=>{
        track(doc,sheet,index,id,shape);
        const native=model.getSheets().getByName(sheet).getPivotCharts();
        const pivot=native.hasByName(id) ? native.getByName(id).getPivotTableName() : imported.get(id)?.pivot;
        if(pivot){
          checkSeries(doc,sheet);
          const sheets=model.getSheets();
          const owner=sheets.getElementNames().find(s=>sheets.getByName(s).getDataPilotTables().hasByName(pivot));
          if(owner)result.push({sheet,index,owner,pivot});
        }
      });
      return result;
    }
  };
}
