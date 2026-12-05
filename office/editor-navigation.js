// Workspace controls read the current view and edit the same native model as the canvas.
function mountEditorNavigation(moduleName,port) {
  const sheet=moduleName==='scalc',pages=['simpress','sdraw'].includes(moduleName);
  const doc=id=>document.getElementById(id),address=doc('cell-address'),formula=doc('cell-expression');
  const strip=doc('sheet-strip'),rail=doc('page-strip'),fx=doc('formula-strip');
  address.disabled=formula.disabled=true;
  fx.hidden=strip.hidden=!sheet;rail.hidden=!pages;
  let state,timer,feedbackTimer,revision=0,renderedRevision=-1;
  let addressSequence=0,pendingAddress;
  const previewURLs=new Map();
  const showLayer=moduleName==='sdraw' && mountDrawingLayerDialog(port,message=>handle({kind:'view-feedback',message}));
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
      if (e.key!=='Enter')return;
      e.preventDefault();
      if (input===address) selectCell(); else {commitFormula();canvas.focus();}
    };
  }
  formula.onblur=()=>{if(!pick)commitFormula();};
  const sheetTabs=document.createElement('div');
  async function renameWorksheet(name){
    if(!state?.canAddSheet || !name)return;
    commitFormula();await finishCellEdit();
    const value=await workspaceDialog('Rename worksheet',{action:'Rename',cancel:true,value:name});
    if(value!==null && value!==name)port.postMessage({kind:'rename-sheet',sheet:name,name:value});
    canvas.focus();
  }
  async function insertLookup(){
    if(!state?.address || pendingAddress)return;
    const {sheet,address}=state;
    commitFormula();await finishCellEdit();
    const value=await parent.chooseLookupFormula();
    if(value!==null)port.postMessage({kind:'cell-entry',sheet,address,value});
    canvas.focus();
  }
  sheetTabs.className='sheet-names';
  const addSheet=document.createElement('button');
  if(sheet){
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
    strip.append(sheetTabs,addSheet);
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
        tab.onclick=()=>{
          port.postMessage({kind:'select-sheet',sheet:name});
          if(document.activeElement===formula && canPickReference())returnToCell=true;
          else canvas.focus();
        };
        tab.ondblclick=()=>renameWorksheet(name);
        sheetTabs.append(tab);
      }
    }
    addSheet.disabled=!next.canAddSheet;
    for(const tab of sheetTabs.children){
      const active=tab.textContent===next.sheet;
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
          const number=document.createElement('span');number.textContent=String(i+1);
          const preview=document.createElement('span');preview.className='page-thumbnail';
          const thumb=document.createElement('img');thumb.alt='';thumb.draggable=false;
          thumb.onload=()=>preview.style.setProperty('--page-ratio',thumb.naturalWidth/thumb.naturalHeight);
          preview.append(thumb);tab.append(number,preview);
          tab.onclick=()=>{port.postMessage({kind:'select-page',index:i});canvas.focus();};rail.append(tab);
        }
        observer.observe(tab);
      }
    }
    Array.from(rail.children).forEach((tab,i)=>{if(i===next.index)tab.setAttribute('aria-current','page');else tab.removeAttribute('aria-current');});
    if(next.index!==state?.index)rail.children[next.index]?.scrollIntoView({block:'nearest'});
  }
  function handle(data) {
    if(data.kind==='layer-result' && showLayer){showLayer(data);return;}
    if(data.kind==='rename-sheet-prompt'){return renameWorksheet(state?.sheet);}
    if(data.kind==='insert-lookup'){return insertLookup();}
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
