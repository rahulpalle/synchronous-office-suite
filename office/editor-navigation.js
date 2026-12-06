// Workspace controls read the current view and edit the same native model as the canvas.
function mountEditorNavigation(moduleName,port) {
  const sheet=moduleName==='scalc',pages=['simpress','sdraw'].includes(moduleName);
  const doc=id=>document.getElementById(id),address=doc('cell-address'),formula=doc('cell-expression');
  const strip=doc('sheet-strip'),rail=doc('page-strip'),fx=doc('formula-strip');
  address.disabled=formula.disabled=true;
  fx.hidden=strip.hidden=!sheet;rail.hidden=!pages;
  function showFormulaBar(){
    fx.hidden=false;
    document.querySelector('#commands [aria-controls="formula-strip"]')?.setAttribute('aria-pressed','true');
  }
  let state,timer,feedbackTimer,revision=0,renderedRevision=-1;
  let addressSequence=0,pendingAddress;
  const previewURLs=new Map();
  const showLayer=moduleName==='sdraw' && mountDrawingLayerDialog(port,message=>handle({kind:'view-feedback',message}));
  if(moduleName==='simpress')rail.addEventListener('keydown',event=>{
    const thumbnail=event.target.closest('button[data-page]');
    if(!thumbnail || event.isComposing)return;
    const index=Number(thumbnail.dataset.page);
    if(!event.metaKey && !event.ctrlKey && !event.altKey && ['ArrowUp','ArrowDown','Home','End'].includes(event.key)){
      const next=event.key==='Home'?0:event.key==='End'?rail.childElementCount-1:
        index+(event.key==='ArrowUp'?-1:1);
      const target=rail.children[Math.max(0,Math.min(rail.childElementCount-1,next))];
      event.preventDefault();target.focus();target.click();
      return;
    }
    if(event.ctrlKey===event.metaKey || event.altKey)return;
    const key=event.key.toLowerCase();
    const action=!event.shiftKey && {c:'copy-slide',v:'paste-slide'}[key];
    const history=key==='z'?(event.shiftKey?'Redo':'Undo'):!event.shiftKey && key==='y'?'Redo':'';
    if(!action && !history)return;
    event.preventDefault();
    port.postMessage(action?{kind:action,index}:{kind:'edit-shortcut',command:history,focusSlide:true});
  });
  function request() {
    if (timer!==undefined) return;
    timer=setTimeout(()=>{
      timer=undefined;
      port.postMessage({kind:'navigation-state'});
    },60);
  }
  function selectCell() {
    if (!address.value.trim()) return;
    pendingAddress=++addressSequence;
    formula.disabled=true;
    port.postMessage({kind:'select-cell',address:address.value.trim(),addressRequest:pendingAddress});canvas.focus();
  }
  let editedFormula=false,editTarget,pick,previousRef,returnToCell=false,pickSequence=0;
  let editFromGrid=false;
  formula.onfocus=()=>{if(!editedFormula)editTarget=state;};
  formula.oninput=()=>{
    if(!editedFormula) notify({kind:'formula-edit',active:true});
    editedFormula=true;previousRef=null;
  };
  function canPickReference() {
    if (!editedFormula || !formula.value.startsWith('=')) return false;
    const caret=formula.selectionStart;
    return caret!==formula.selectionEnd || previousRef?.end===caret || /[=+*/^(,:&<>-]\s*$/.test(formula.value.slice(0,caret));
  }
  canvas.addEventListener('pointerdown',()=>{
    if (document.activeElement!==formula || !canPickReference())return;
    const end=formula.selectionEnd;
    const start=end===previousRef?.end && formula.selectionStart===end ? previousRef.start : formula.selectionStart;
    pick={id:++pickSequence,start,end};
    returnToCell=true;
  },true);
  canvas.addEventListener('pointerup',()=>{
    if (!pick)return;
    const pickId=pick.id;
    requestAnimationFrame(()=>port.postMessage({kind:'navigation-state',pickId}));
  });
  canvas.addEventListener('pointercancel',()=>{if(pick){pick=null;formula.focus();}});
  strip.addEventListener('pointerdown',event=>{
    if(document.activeElement===formula && canPickReference())event.preventDefault();
  });
  function commitFormula() {
    if (!editTarget || !editedFormula) return;
    editedFormula=false;
    const changed=formula.value!==editTarget.value || returnToCell;
    if (changed) {
      port.postMessage({kind:'cell-entry',sheet:editTarget.sheet,address:editTarget.address,value:formula.value,returnToCell});
    }
    notify({kind:'formula-edit',active:false,changed});
    pick=previousRef=null;returnToCell=false;
  }
  fx.onsubmit=e=>{e.preventDefault();};
  for (const input of [address,formula]) {
    input.onkeydown=e=>{
      if (e.key==='Escape') {
        if(editedFormula) notify({kind:'formula-edit',active:false});
        editedFormula=false;input.value=input===formula ? (editTarget?.value ?? state.value) : state.address;
        if(returnToCell && editTarget){
          port.postMessage({kind:'select-sheet',sheet:editTarget.sheet});
          port.postMessage({kind:'select-cell',address:editTarget.address});
        }
        pick=previousRef=null;returnToCell=false;canvas.focus();return;
      }
      if(input===formula && (e.ctrlKey || e.metaKey) && e.key.toLowerCase()==='s'){
        e.preventDefault();commitFormula();canvas.focus();notify({kind:'save-request'});return;
      }
      if (input===formula && editFromGrid && (e.key==='Enter' || e.key==='Tab') && !e.isComposing) {
        e.preventDefault();commitFormula();canvas.focus();
        const command=e.key==='Tab' ? (e.shiftKey?'GoLeft':'GoRight') : (e.shiftKey?'GoUp':'GoDown');
        port.postMessage({kind:'edit-shortcut',command});
        return;
      }
      if (e.key!=='Enter' || e.isComposing)return;
      e.preventDefault();
      if (input===address) selectCell(); else {commitFormula();canvas.focus();}
    };
  }
  formula.onblur=()=>{if(!pick){editFromGrid=false;commitFormula();}};
  const sheetTabs=document.createElement('div');
  async function renameWorksheet(name){
    if(!state?.canAddSheet || !name)return;
    commitFormula();await finishCellEdit();
    const value=await workspaceDialog('Rename worksheet',{action:'Rename',cancel:true,value:name});
    if(value!==null && value!==name)port.postMessage({kind:'rename-sheet',sheet:name,name:value});
    canvas.focus();
  }
  async function changeWorksheet(kind,name,direction){
    if(!state?.canAddSheet || !state.sheets.includes(name))return;
    commitFormula();await finishCellEdit();
    if(kind==='delete-sheet' && !await workspaceConfirm('Delete worksheet “'+name+'”?','Delete worksheet'))return;
    port.postMessage({kind,sheet:name,direction});
    canvas.focus();
  }
  async function unhideWorksheets(){
    if(!state?.canAddSheet || !state.hiddenSheets?.length)return;
    commitFormula();await finishCellEdit();
    const names=await chooseHiddenWorksheets(state.hiddenSheets);
    if(names.length)port.postMessage({kind:'unhide-sheets',sheets:names});
    canvas.focus();
  }
  async function worksheetColor(name,clear=false){
    const color=clear?null:await chooseWorksheetColor(state.sheetDetails?.[name]?.color);
    if(clear || color!==null)port.postMessage({kind:'sheet-color',sheet:name,color});
    canvas.focus();
  }
  async function worksheetProtection(name){
    const locked=state.sheetDetails?.[name]?.protected;
    commitFormula();await finishCellEdit();
    const label=locked?'Unprotect worksheet':'Protect worksheet';
    const password=await workspaceDialog(label+' · Password (optional)',{action:locked?'Unprotect':'Protect',cancel:true,value:'',inputType:'password'});
    if(password!==null)port.postMessage({kind:locked?'unprotect-sheet':'protect-sheet',sheet:name,password});
    canvas.focus();
  }
  let transferringWorksheet=false;
  function requestWorksheetTransfer(message){
    return new Promise((resolve,reject)=>{
      function finish(error,data){clearTimeout(timer);port.removeEventListener('message',receive);error?reject(error):resolve(data);}
      function receive({data}){
        if(data.kind==='worksheet-transfer-result' && data.id===message.id)finish(data.error && Error(data.error),data);
      }
      const timer=setTimeout(()=>finish(Error('The worksheet transfer took too long.')),60000);
      port.addEventListener('message',receive);
      port.postMessage(message);
    });
  }
  async function transferWorksheet(name){
    if(transferringWorksheet)return;
    transferringWorksheet=true;
    let input,output;
    try{
      commitFormula();await finishCellEdit();
      const transfer=await parent.prepareNativeWorksheetTransfer(name,state.canAddSheet && state.sheets.length>1);
      if(!transfer)return;
      const id=crypto.randomUUID();
      if(transfer.bytes){
        input='/tmp/sheet-'+id+'.xlsx';FS.writeFile(input,new Uint8Array(transfer.bytes));
      }
      output='/tmp/transferred-'+id+'.xlsx';
      handle({kind:'view-feedback',message:'Copying worksheet…'});
      const {revision}=await requestWorksheetTransfer({kind:'transfer-worksheet',id,sheet:name,existing:Boolean(input)});
      const destination=await parent.saveNativeWorksheetTransfer(transfer.plan,FS.readFile(output));
      if(transfer.plan.move){
        try {
          await requestWorksheetTransfer({kind:'finish-worksheet-move',id,sheet:name,revision});
          await transfer.plan.editor.saveForInsertion();
        }catch{
          throw Error('The destination has a copy. Check the source workbook and save it to finish the move.');
        }
      }
      handle({kind:'view-feedback',message:'Worksheet '+(transfer.plan.move?'transferred to ':'copied to ')+destination+'.'});
    }catch(error){handle({kind:'view-feedback',message:error.message});}
    finally{
      if(input && FS.analyzePath(input).exists)FS.unlink(input);
      if(output && FS.analyzePath(output).exists)FS.unlink(output);
      transferringWorksheet=false;canvas.focus();
    }
  }
  function worksheetActions(name){
    const index=state?.sheets.indexOf(name) ?? -1,disabled=!state?.canAddSheet || index<0;
    return [
      {label:'Rename worksheet',disabled,action:()=>renameWorksheet(name)},
      {label:'Duplicate worksheet',disabled,action:()=>changeWorksheet('duplicate-sheet',name)},
      {label:'Move or copy to workbook…',disabled:index<0 || transferringWorksheet,action:()=>transferWorksheet(name)},
      {label:'Tab color…',disabled,action:()=>worksheetColor(name)},
      {label:'Clear tab color',disabled:disabled || !state?.sheetDetails?.[name]?.color,action:()=>worksheetColor(name,true)},
      {label:state?.sheetDetails?.[name]?.protected?'Unprotect worksheet…':'Protect worksheet…',
        disabled:index<0 || !state?.canProtectSheet,action:()=>worksheetProtection(name)},
      {label:'Move left',disabled:disabled || index===0,action:()=>changeWorksheet('move-sheet',name,-1)},
      {label:'Move right',disabled:disabled || index===state?.sheets.length-1,action:()=>changeWorksheet('move-sheet',name,1)},
      {label:'Hide worksheet',disabled:disabled || state?.sheets.length<=1,action:()=>changeWorksheet('hide-sheet',name)},
      {label:'Unhide worksheets',disabled:!state?.canAddSheet || !state.hiddenSheets?.length,action:unhideWorksheets},
      {label:'Delete worksheet',disabled:disabled || state?.sheets.length<=1,action:()=>changeWorksheet('delete-sheet',name)}
    ];
  }
  function readFunctions(name){
    return new Promise((resolve,reject)=>{
      const receive=({data})=>{
        if(data.kind!=='sheet-functions' || data.name!==name)return;
        port.removeEventListener('message',receive);
        if(data.error)reject(Error(data.error));
        else resolve(data.result);
      };
      port.addEventListener('message',receive);
      port.postMessage({kind:'sheet-functions',name});
    });
  }
  let functionNames, libraryOpen=false;
  async function openFunctions(){
    if(!state?.address || pendingAddress || libraryOpen)return;
    libraryOpen=true;
    const target=state;
    try{
      commitFormula();await finishCellEdit();
      functionNames ??= await readFunctions();
      const name=await chooseSheetFunction(functionNames,readFunctions,{
        DDE:'Requires a desktop application that supplies DDE data.',
        WEBSERVICE:'This editor cannot retrieve live web data with WEBSERVICE.',
        ODDFPRICE:'Odd first coupon pricing is unavailable in this editor.',
        ODDFYIELD:'Odd first coupon yield is unavailable in this editor.'
      });
      if(!name){canvas.focus();return;}
      if(name==='XLOOKUP'){
        const value=await parent.chooseLookupFormula();
        if(value!==null)port.postMessage({kind:'cell-entry',sheet:target.sheet,address:target.address,value});
        canvas.focus();
        return;
      }
      showFormulaBar();
      formula.focus();
      editTarget=target;
      formula.value='='+name+'()';
      formula.setSelectionRange(formula.value.length-1,formula.value.length-1);
      formula.dispatchEvent(new Event('input',{bubbles:true}));
    }catch(error){
      handle({kind:'view-feedback',message:error.message});
    }finally{libraryOpen=false;}
  }
  sheetTabs.className='sheet-names';
  const addSheet=document.createElement('button');
  if(sheet){
    bindWorksheetDrag(sheetTabs,async(source,target,after)=>{
      if(!state?.canAddSheet)return;
      commitFormula();await finishCellEdit();
      port.postMessage({kind:'reorder-sheet',sheet:source,target,after});
      canvas.focus();
    });
    doc('browse-functions').onclick=openFunctions;
    addSheet.type='button';
    addSheet.className='add-worksheet';
    addSheet.title='Add worksheet';
    addSheet.setAttribute('aria-label','Add worksheet');
    addSheet.append(parent.outlineIcon('plus'));
    addSheet.disabled=true;
    addSheet.onclick=async()=>{
      commitFormula();
      await finishCellEdit();
      port.postMessage({kind:'add-sheet'});
      canvas.focus();
    };
    const options=document.createElement('button');
    options.type='button';options.className='add-worksheet';options.title='Worksheet options';
    options.setAttribute('aria-label','Worksheet options');options.textContent='⋯';
    bindWorksheetMenu(options,()=>worksheetActions(state?.sheet),true);
    strip.append(sheetTabs,addSheet,options);
  }
  function renderSheets(next) {
    if(next.addressRequest===pendingAddress)pendingAddress=undefined;
    address.disabled=false;formula.disabled=!!pendingAddress || !next.address;
    address.dataset.selection=next.address;
    if (document.activeElement!==address) address.value=next.address;
    if (pick && next.pickId===pick.id) {
      if(next.range) {
        const prefix=next.sheet===editTarget.sheet?'':"'"+next.sheet.replaceAll("'","''")+"'!";
        const reference=prefix+next.range;
        formula.setRangeText(reference,pick.start,pick.end,'end');
        previousRef={start:pick.start,end:pick.start+reference.length};
      }
      pick=null;formula.focus();
    } else if (!editedFormula && document.activeElement!==formula) formula.value=next.value;
    if (JSON.stringify(next.sheets)!==JSON.stringify(state?.sheets)) {
      sheetTabs.replaceChildren();
      for (const name of next.sheets) {
        const tab=document.createElement('button');tab.type='button';tab.textContent=name;
        tab.dataset.worksheet=name;
        tab.onclick=()=>{
          port.postMessage({kind:'select-sheet',sheet:name});
          if(document.activeElement===formula && canPickReference())returnToCell=true;
          else canvas.focus();
        };
        tab.ondblclick=()=>renameWorksheet(name);
        bindWorksheetMenu(tab,()=>worksheetActions(name));
        sheetTabs.append(tab);
      }
    }
    addSheet.disabled=!next.canAddSheet;
    for(const tab of sheetTabs.children){
      const active=tab.textContent===next.sheet;
      tab.toggleAttribute('data-worksheet-movable',next.canAddSheet && next.sheets.length>1);
      tab.toggleAttribute('data-worksheet-protected',Boolean(next.sheetDetails?.[tab.dataset.worksheet]?.protected));
      paintWorksheetTab(tab,next.sheetDetails?.[tab.dataset.worksheet]?.color);
      tab.setAttribute('aria-pressed',String(active));
      if(active && state?.sheet!==next.sheet)tab.scrollIntoView({block:'nearest',inline:'nearest'});
    }
  }
  const observer=pages ? new IntersectionObserver(entries=>{
    for (const entry of entries) if(entry.isIntersecting && entry.target.dataset.version!==String(revision)) {
      entry.target.dataset.version=String(revision);
      port.postMessage({kind:'page-thumb',index:Number(entry.target.dataset.page),revision});
    }
  },{root:rail,rootMargin:'80px'}) : null;
  function renderPages(next) {
    if(next.layers) {
      strip.hidden=!next.layers.length;
      strip.setAttribute('aria-label','Drawing layers');
      if (JSON.stringify(next.layers)!==JSON.stringify(state?.layers)) {
        const labels={layout:'Layout',controls:'Controls',measurelines:'Dimension Lines'};
        strip.replaceChildren(...next.layers.map(name=>{
          const tab=document.createElement('button');
          tab.type='button';tab.dataset.layer=name;tab.textContent=labels[name] || name;
          tab.onclick=()=>{port.postMessage({kind:'select-layer',name});canvas.focus();};
          return tab;
        }));
        window.dispatchEvent(new Event('resize'));
      }
      for (const tab of strip.children)tab.setAttribute('aria-pressed',String(tab.dataset.layer===next.layer));
    }
    rail.style.setProperty('--page-ratio', next.pageRatio);
    rail.style.setProperty('--number-width', Math.max(2,String(next.count).length)+'ch');
    if (rail.childElementCount!==next.count || revision!==renderedRevision) {
      renderedRevision=revision;observer.disconnect();
      while(rail.childElementCount>next.count){
        const index=rail.childElementCount-1;
        if(previewURLs.has(index)) {URL.revokeObjectURL(previewURLs.get(index));previewURLs.delete(index);}
        rail.lastElementChild.remove();
      }
      for (let i=0;i<next.count;i++) {
        let tab=rail.children[i];
        if (!tab) {
          tab=document.createElement('button');tab.type='button';tab.dataset.page=i;
          tab.setAttribute('aria-label',(moduleName==='simpress'?'Slide ':'Page ')+(i+1));
          if(moduleName==='simpress')tab.setAttribute('aria-keyshortcuts','Meta+C Control+C Meta+V Control+V');
          const number=document.createElement('span');number.textContent=String(i+1);
          const preview=document.createElement('span');preview.className='page-thumbnail';
          const thumb=document.createElement('img');thumb.alt='';thumb.draggable=false;
          thumb.onload=()=>preview.style.setProperty('--page-ratio',thumb.naturalWidth/thumb.naturalHeight);
          preview.append(thumb);tab.append(number,preview);
          tab.onclick=()=>{
            port.postMessage({kind:'select-page',index:i});
            if(moduleName==='simpress')tab.focus({preventScroll:true});else canvas.focus();
          };rail.append(tab);
        }
        observer.observe(tab);
      }
    }
    Array.from(rail.children).forEach((tab,i)=>{if(i===next.index)tab.setAttribute('aria-current','page');else tab.removeAttribute('aria-current');});
    if(next.focusSlide)rail.children[next.index]?.focus();
    if(next.index!==state?.index)rail.children[next.index]?.scrollIntoView({block:'nearest'});
  }
  function handle(data) {
    if(data.kind==='edit-selected-cell'){
      port.postMessage({kind:'navigation-state',editCell:true});
      return;
    }
    if(data.kind==='layer-result' && showLayer){showLayer(data);return;}
    if(data.kind==='rename-sheet-prompt'){return renameWorksheet(state?.sheet);}
    if(data.kind==='browse-functions'){return openFunctions();}
    if(data.kind==='view-feedback') {
      const feedback=doc('editor-feedback');
      clearTimeout(feedbackTimer);
      feedback.textContent=data.message;
      feedbackTimer=setTimeout(()=>{feedback.textContent='';},6000);
      return;
    }
    if(data.kind==='navigation-dirty') {request();return;}
    if(data.kind==='page-thumb') {
      const bytes=FS.readFile('/tmp/'+data.output);FS.unlink('/tmp/'+data.output);
      const tab=rail.children[data.index];
      if(!tab || data.revision!==revision)return;
      const previous=previewURLs.get(data.index);if(previous)URL.revokeObjectURL(previous);
      const url=URL.createObjectURL(new Blob([bytes],{type:'image/png'}));previewURLs.set(data.index,url);tab.querySelector('img').src=url;return;
    }
    if(data.kind==='changed') {revision++;request();return;}
    if(data.kind!=='navigation-state')return;
    if(sheet)renderSheets(data);
    if(pages)renderPages(data);
    state=data;
    if(sheet && data.editCell && !formula.disabled && document.activeElement===canvas) {
      editFromGrid=true;
      showFormulaBar();
      formula.focus();
      formula.setSelectionRange(formula.value.length,formula.value.length);
    }
  }
  if(sheet||pages){canvas.addEventListener('pointerup',request);canvas.addEventListener('keyup',request);request();}
  window.dispatchEvent(new Event('resize'));
  handle.commitFormula=commitFormula;
  return handle;
}

function mountDrawingLayerDialog(port,showError){
  const layerDialog=document.getElementById('drawing-layer'),layerForm=layerDialog.querySelector('form'),fields=layerForm.elements;
  let editingLayer;
  function showLayer(data){
    const status=layerDialog.querySelector('[role=status]');
    fields.apply.disabled=fields.cancel.disabled=false;
    if(data.error){
      if(layerDialog.open)status.textContent=data.error;
      else showError(data.error);
      return;
    }
    if(data.saved){layerDialog.close();return;}
    editingLayer=data;
    document.getElementById('layer-title').textContent=data.create ? 'Insert layer' : 'Edit layer';
    fields.apply.textContent=data.create ? 'Insert' : 'Apply';
    fields.layerName.value=data.name;
    fields.layerName.readOnly=!data.canRename;
    for(const key of ['visible','printable','locked'])fields[key].checked=data[key];
    status.textContent='';
    layerDialog.showModal();
    if(data.canRename)fields.layerName.select();else fields.visible.focus();
  }
  fields.cancel.onclick=()=>layerDialog.close();
  layerDialog.oncancel=event=>{if(fields.apply.disabled)event.preventDefault();};
  layerDialog.onclose=()=>{editingLayer=null;canvas.focus();};
  layerForm.onsubmit=event=>{
    event.preventDefault();
    if(!editingLayer || fields.apply.disabled)return;
    fields.apply.disabled=fields.cancel.disabled=true;
    port.postMessage({kind:'edit-layer',create:editingLayer.create,original:editingLayer.original,name:fields.layerName.value,
      visible:fields.visible.checked,printable:fields.printable.checked,locked:fields.locked.checked});
  };
  return showLayer;
}
