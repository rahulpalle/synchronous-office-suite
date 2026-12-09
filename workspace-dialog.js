// Use the browser's modal focus handling with the workspace's own colors.
function workspaceDialog(message, {action = 'OK', cancel = false, value, inputType='text'} = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog';
  dialog.setAttribute('aria-label', message);
  const form = document.createElement('form');
  form.method = 'dialog';
  const text = document.createElement('p');
  text.textContent = message;
  form.append(text);
  let input;
  if (value !== undefined) {
    input = document.createElement('input');
    input.type = inputType;
    input.setAttribute('aria-label', message);
    input.value = value;
    form.append(input);
  }
  const buttons = document.createElement('div');
  if (cancel) {
    const dismiss = document.createElement('button');
    dismiss.type = 'button';
    dismiss.textContent = 'Cancel';
    dismiss.onclick = () => dialog.close();
    buttons.append(dismiss);
  }
  const accept = document.createElement('button');
  accept.type = 'submit';
  accept.textContent = action;
  accept.value = 'accept';
  buttons.append(accept);
  form.append(buttons);
  dialog.append(form);
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.addEventListener('close', () => {
      const accepted = dialog.returnValue === 'accept';
      dialog.remove();
      resolve(input ? (accepted ? input.value : null) : accepted);
    }, {once:true});
    dialog.showModal();
    if (input) { input.focus(); input.select(); }
  });
}
function chooseWorksheetColor(current) {
  return workspaceDialog('Worksheet tab color',{action:'Apply color',cancel:true,
    value:current || '#527ce8',inputType:'color'});
}
function paintWorksheetTab(tab,color){
  if(/^#[a-f0-9]{6}$/i.test(color || ''))tab.style.setProperty('--worksheet-tab-ink',color);
  else tab.style.removeProperty('--worksheet-tab-ink');
}

function workspaceAlert(message) { return workspaceDialog(message); }
function workspaceConfirm(message, action) { return workspaceDialog(message, {action, cancel:true}); }
function workspacePrompt(message, value = '') { return workspaceDialog(message, {value, cancel:true}); }

function bindWorksheetMenu(trigger, actions, primary=false, menuLabel='Worksheet actions') {
  trigger.setAttribute('aria-haspopup','menu');
  function open(event, atPointer=false) {
    event.preventDefault();
    const menu=document.createElement('div');
    menu.className='worksheet-menu';menu.popover='auto';menu.tabIndex=-1;
    menu.setAttribute('role','menu');menu.setAttribute('aria-label',menuLabel);
    for(const {label,disabled,action} of actions()){
      const item=document.createElement('button');
      item.type='button';item.textContent=label;item.setAttribute('role','menuitem');item.disabled=Boolean(disabled);
      item.onclick=()=>{menu.hidePopover();action();};
      menu.append(item);
    }
    menu.addEventListener('toggle',event=>{if(event.newState==='closed')menu.remove();});
    menu.addEventListener('keydown',event=>{
      const available=[...menu.querySelectorAll('button:enabled')];
      if(!available.length)return;
      const index=available.indexOf(document.activeElement);
      const target={ArrowDown:available[(index+1)%available.length],
        ArrowUp:available[(index+available.length-1)%available.length],Home:available[0],End:available.at(-1)}[event.key];
      if(target){event.preventDefault();target.focus();}
    });
    const box=trigger.getBoundingClientRect();
    document.body.append(menu);
    trigger.focus({preventScroll:true});menu.showPopover();
    const left=atPointer?event.clientX:box.left;
    const bottom=atPointer?event.clientY:box.top;
    menu.style.left=Math.max(4,Math.min(left,innerWidth-menu.offsetWidth-4))+'px';
    menu.style.top=Math.max(4,Math.min(bottom-menu.offsetHeight,innerHeight-menu.offsetHeight-4))+'px';
    (menu.querySelector('button:enabled') || menu).focus({preventScroll:true});
  }
  // Safari can light-dismiss a popover on the same pointer release that opens it.
  // Let the secondary click finish before showing the menu. Keyboard and touch
  // context menus also work when no mouse button is down.
  let secondaryDown=false,contextEvent;
  trigger.addEventListener('mousedown',event=>{
    if(event.button!==2 && !(event.button===0 && event.ctrlKey))return;
    secondaryDown=true;
    const listeners=new AbortController();
    function finish(event){
      listeners.abort();secondaryDown=false;
      const pending=contextEvent;contextEvent=undefined;
      if(pending && event.type==='mouseup')setTimeout(()=>{if(trigger.isConnected)open(pending,true);},0);
    }
    for(const type of ['mouseup','pointercancel'])window.addEventListener(type,finish,{capture:true,signal:listeners.signal});
  });
  trigger.addEventListener('contextmenu',event=>{
    event.preventDefault();
    if(secondaryDown){contextEvent=event;return;}
    open(event,Boolean(event.clientX || event.clientY));
  });
  trigger.addEventListener('keydown',event=>{
    if(event.key==='ContextMenu' || event.key==='F10' && event.shiftKey)open(event);
  });
  if(primary)trigger.addEventListener('click',event=>open(event));
}

function bindWorksheetDrag(list, move) {
  let drag,marker,frame,suppressClick=false;
  function clearMarker(){
    if(marker)delete marker.dataset.worksheetDrop;
    marker=null;
  }
  function after(x,tab){
    const box=tab.getBoundingClientRect();
    const right=x>=box.left+box.width/2;
    return getComputedStyle(list).direction==='rtl'?!right:right;
  }
  function target(){
    const tab=document.elementFromPoint(drag.x,drag.y)?.closest('button[data-worksheet]');
    return drag.source.isConnected && tab && tab!==drag.source && list.contains(tab)?tab:null;
  }
  function draw(){
    const tab=target();
    clearMarker();
    if(!tab)return;
    tab.dataset.worksheetDrop=after(drag.x,tab)?'after':'before';
    marker=tab;
  }
  function scroll(){
    if(!drag?.started)return;
    const box=list.getBoundingClientRect();
    if(drag.y>=box.top && drag.y<=box.bottom && drag.x>=box.left && drag.x<=box.right){
      const delta=drag.x<box.left+20?-8:drag.x>box.right-20?8:0;
      if(delta){list.scrollLeft+=delta;draw();}
    }
    frame=requestAnimationFrame(scroll);
  }
  list.addEventListener('pointerdown',event=>{
    const source=event.target.closest('button[data-worksheet-movable]');
    if(!source || !event.isPrimary || event.button!==0 || drag)return;
    const listeners=new AbortController(),settings={signal:listeners.signal};
    drag={source,x:event.clientX,y:event.clientY,started:false};
    const origin=event;
    document.addEventListener('pointermove',event=>{
      if(event.pointerId!==origin.pointerId)return;
      drag.x=event.clientX;drag.y=event.clientY;
      if(!drag.started){
        if(origin.defaultPrevented || !source.isConnected || Math.abs(drag.x-origin.clientX)<6)return;
        drag.started=true;
        list.setPointerCapture(event.pointerId);
        frame=requestAnimationFrame(scroll);
      }
      draw();
    },settings);
    function stop(event){
      if(event.pointerId!==origin.pointerId)return;
      if(drag.started){
        drag.x=event.clientX;drag.y=event.clientY;
        const tab=event.type==='pointerup'?target():null;
        suppressClick=true;
        setTimeout(()=>{suppressClick=false;},0);
        if(tab)move(source.dataset.worksheet,tab.dataset.worksheet,after(drag.x,tab));
      }
      drag=null;cancelAnimationFrame(frame);clearMarker();listeners.abort();
    }
    document.addEventListener('pointerup',stop,settings);
    document.addEventListener('pointercancel',stop,settings);
  });
  list.addEventListener('click',event=>{
    if(suppressClick && event.detail){event.preventDefault();event.stopPropagation();}
  },true);
}

function chooseHiddenWorksheets(names) {
  if(!names.length)return Promise.resolve([]);
  const dialog=document.createElement('dialog');
  dialog.className='workspace-dialog worksheet-unhide';
  dialog.setAttribute('aria-label','Unhide worksheets');
  const form=document.createElement('form');form.method='dialog';
  const title=document.createElement('h2');title.textContent='Unhide worksheets';
  const list=document.createElement('fieldset');
  const legend=document.createElement('legend');legend.textContent='Hidden worksheets';list.append(legend);
  const fields=names.map(name=>{
    const label=document.createElement('label'),input=document.createElement('input');
    input.type='checkbox';input.value=name;label.append(input,document.createTextNode(name));
    list.append(label);return input;
  });
  const actions=document.createElement('div');
  const cancel=document.createElement('button');cancel.type='button';cancel.textContent='Cancel';cancel.onclick=()=>dialog.close();
  const unhide=document.createElement('button');unhide.type='submit';unhide.value='unhide';unhide.textContent='Unhide';unhide.disabled=true;
  list.onchange=()=>{unhide.disabled=!fields.some(input=>input.checked);};
  actions.append(cancel,unhide);form.append(title,list,actions);dialog.append(form);document.body.append(dialog);
  return new Promise(resolve=>{
    dialog.addEventListener('close',()=>{
      const selected=dialog.returnValue==='unhide'?fields.filter(input=>input.checked).map(input=>input.value):[];
      dialog.remove();resolve(selected);
    },{once:true});
    dialog.showModal();
  });
}

const lookupFunctionDescription = 'Find a value in a row or column and return the corresponding value from another range.';

async function chooseSheetFunction(names, describe, unavailable = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog function-library';
  dialog.setAttribute('aria-label', 'Function library');
  dialog.innerHTML = `<form method="dialog"><h2>Function library</h2>
    <input type="search" aria-label="Search functions" placeholder="Search functions" autocomplete="off" spellcheck="false">
    <p class="function-count" role="status"></p>
    <select aria-label="Functions" size="8"></select>
    <p class="function-description" aria-live="polite"></p>
    <div><button type="button">Cancel</button><button type="submit" value="insert">Insert function</button></div></form>`;
  const search = dialog.querySelector('input'), list = dialog.querySelector('select');
  const count = dialog.querySelector('.function-count'), detail = dialog.querySelector('.function-description');
  const insert = dialog.querySelector('[type=submit]');
  const catalog = [...new Set([...names, 'XLOOKUP'])].filter(Boolean).sort();
  async function showDescription() {
    const name = list.value;
    insert.disabled = !name || Object.hasOwn(unavailable, name);
    detail.textContent = '';
    if (!name) return;
    if (insert.disabled) {
      detail.textContent = unavailable[name];
      return;
    }
    const text = name === 'XLOOKUP' ? lookupFunctionDescription : await describe(name).catch(() => '');
    if (list.value === name) detail.textContent = text;
  }
  function filter() {
    const query = search.value.trim().replace(/^=/, '').toUpperCase();
    const matches = catalog.filter(name => name.startsWith(query))
      .concat(catalog.filter(name => !name.startsWith(query) && name.includes(query)));
    const previous = list.value;
    list.replaceChildren(...matches.map(name => new Option(Object.hasOwn(unavailable, name) ? name + ' · Unavailable' : name, name)));
    list.value = matches.includes(query) ? query : matches.includes(previous) ? previous : matches[0] || '';
    count.textContent = matches.length ? matches.length + (matches.length === 1 ? ' function' : ' functions') : 'No matching functions';
    showDescription();
  }
  search.oninput = filter;
  dialog.onkeydown = event => {
    if (event.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      dialog.close();
    } else if (event.key === 'Enter' && [search,list].includes(event.target)) {
      event.preventDefault();
      if (!insert.disabled) dialog.close('insert');
    } else if (event.key === 'ArrowDown' && event.target === search && list.value) {
      event.preventDefault();
      list.focus();
    }
  };
  list.onchange = showDescription;
  list.ondblclick = () => { if (!insert.disabled) dialog.close('insert'); };
  dialog.querySelector('[type=button]').onclick = () => dialog.close();
  document.body.append(dialog);
  filter();
  return new Promise(resolve => {
    dialog.onclose = () => {
      const name = dialog.returnValue === 'insert' ? list.value : null;
      dialog.remove();
      resolve(name);
    };
    dialog.showModal();
    search.focus();
  });
}

function chooseLookupFormula() {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog lookup-dialog';
  dialog.setAttribute('aria-label','Insert XLOOKUP');
  dialog.innerHTML = `<form><h2>Insert XLOOKUP</h2>
    <label>Lookup value or cell<input name="key" required placeholder='e.g. Revenue or A2' autocomplete="off"></label>
    <label>Lookup range<input name="source" required placeholder="A2:A100" spellcheck="false"></label>
    <label>Return range<input name="result" required placeholder="C2:C100" spellcheck="false"></label>
    <label>If not found (optional)<input name="missing" placeholder="#N/A" autocomplete="off"></label>
    <label>Match<select name="match" aria-label="Match"><option value="0">Exact match</option><option value="-1">Exact or next smaller</option>
      <option value="1">Exact or next larger</option><option value="2">Wildcard</option></select></label>
    <label>Search order<select name="order" aria-label="Search order"><option value="1">First to last</option><option value="-1">Last to first</option>
      <option value="2">Binary, sorted ascending</option><option value="-2">Binary, sorted descending</option></select></label>
    <p role="status"></p><div><button type="button">Cancel</button><button type="submit">Insert</button></div></form>`;
  const form = dialog.querySelector('form'), fields = form.elements;
  const status = form.querySelector('[role=status]');
  form.querySelector('[type=button]').onclick = () => dialog.close();
  fields.match.onchange = () => {
    for (const option of fields.order.options) {
      option.disabled = fields.match.value === '2' && Math.abs(Number(option.value)) === 2;
    }
    if (fields.order.selectedOptions[0].disabled) fields.order.value = '1';
  };
  function argument(text) {
    if (lookupReference.test(text) || /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(text) || /^"(?:[^"]|"")*"$/.test(text)) return text;
    return '"' + text.replaceAll('"','""') + '"';
  }
  let formula = null;
  form.onsubmit = event => {
    event.preventDefault();
    const key = fields.key.value.trim();
    const source = fields.source.value.trim(), result = fields.result.value.trim();
    const shape=lookupOutputShape(source,result);
    if (!key) { fields.key.focus(); return; }
    if (!shape) {
      status.textContent = 'Use ranges with the same number of cells along the lookup row or column.';
      (!lookupVector(source) ? fields.source : fields.result).focus();
      return;
    }
    const args = [argument(key),source,result];
    const missing = fields.missing.value.trim(), match = fields.match.value, order = fields.order.value;
    if (missing || match !== '0' || order !== '1') args.push(missing ? argument(missing) : '');
    if (match !== '0' || order !== '1') args.push(match);
    if (order !== '1') args.push(order);
    formula = '=XLOOKUP(' + args.join(',') + ')';
    dialog.close();
  };
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.onclose = () => { dialog.remove(); resolve(formula); };
    dialog.showModal();
    fields.key.focus();
  });
}

function chooseTableSize({advanced = false, insert} = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog table-size-dialog';
  dialog.setAttribute('aria-label', 'Insert table');
  dialog.innerHTML = `<form method="dialog"><h2>Insert table</h2>
    <fieldset><label>Columns<input name="columns" type="number" min="1" max="63" required value="2"></label>
    <label>Rows<input name="rows" type="number" min="1" max="100" required value="2"></label></fieldset>
    <p role="status"></p><div><button type="button" data-advanced>More options…</button>
    <button type="button" data-cancel>Cancel</button><button value="insert">Insert</button></div></form>`;
  const form = dialog.querySelector('form');
  const more = form.querySelector('[data-advanced]');
  more.hidden = !advanced;
  more.onclick = () => dialog.close('advanced');
  form.querySelector('[data-cancel]').onclick = () => dialog.close();
  let submitting = false;
  if (insert) {
    dialog.oncancel = event => { if (submitting) event.preventDefault(); };
    form.onsubmit = async event => {
      event.preventDefault();
      if (submitting) return;
      submitting = true;
      const {columns,rows} = form.elements;
      const size = {columns:columns.valueAsNumber, rows:rows.valueAsNumber};
      dialog.setAttribute('aria-busy','true');
      for (const button of form.querySelectorAll('button')) button.disabled = true;
      try {
        await insert(size);
        dialog.close('insert');
      } catch (error) {
        form.querySelector('[role=status]').textContent = error.message;
      } finally {
        submitting = false;
        dialog.removeAttribute('aria-busy');
        for (const button of form.querySelectorAll('button')) button.disabled = false;
      }
    };
  }
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.onclose = () => {
      const result = dialog.returnValue;
      const {columns, rows} = form.elements;
      dialog.remove();
      resolve(result === 'insert' ? {columns:columns.valueAsNumber, rows:rows.valueAsNumber}
        : result === 'advanced' ? {advanced:true} : null);
    };
    dialog.showModal();
    form.elements.columns.select();
  });
}

// Reopening a shared dialog can precede the queued close event from its file picker.
function afterWorkspaceDialogClose(dialog,cleanup){
  function closed(){if(dialog.open)return;dialog.removeEventListener('close',closed);cleanup();}
  dialog.addEventListener('close',closed);
}
