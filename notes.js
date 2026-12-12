const noteColors = { Default: '', Sage: '#24382e', Slate: '#273541', Plum: '#382c40', Sand: '#413725', Clay: '#452f2d' };
const noteBoard = { archive: false };

function noteText(file) {
  return [file.content || '', ...(file.note?.items || []).map(item => (item.done ? '☑ ' : '☐ ') + item.text)].filter(Boolean).join('\n');
}

function renderNotes(host) {
  const notes = files.filter(file => file.type === 'Note' && !file.trash);
  const archive = ribbonTool('Archive', 'archive', () => {
    noteBoard.archive = !noteBoard.archive;
    renderNotes(host);
    host.querySelector('button[aria-label="More file actions"]').focus();
  });
  archive.setAttribute('aria-pressed', String(noteBoard.archive));
  const imports = libraryPopup('Import', 'import');
  imports.panel.append(button('Google Keep JSON', importKeepNotes));
  if (workspaceHasProviderAPI) imports.panel.append(button('OneNote pages', () => oneNoteDialog()));
  imports.panel.addEventListener('click', event => {
    if (event.target.closest('button')) imports.panel.hidePopover();
  }, {capture: true});
  const labels = [...new Set(notes.flatMap(file => file.note?.labels || []))].sort(libraryCollator.compare);
  const tools = libraryToolbar('notes', [
    pageCreate('New note', 'note', () => openWorkspaceFile(create('Note'), true)), archive, imports.trigger, imports.panel
  ], draw, {labels,moreActions:[
    ['Export as text', () => {
      const visible=filterLibraryFiles(notes.filter(file=>Boolean(file.note?.archived)===noteBoard.archive));
      downloadFile('Notes.txt','text/plain',visible.map(file=>file.name+'\n'+noteText(file)).join('\n\n'));
    }],
    ['Manage reminders',()=>{
      const reminders=workspaceRecords.filter(record=>record.noteId);
      chooseLibraryItem('Choose a note reminder',notes.filter(file=>reminders.some(r=>r.noteId===file.id)),
        file=>editRecord(reminders.find(r=>r.noteId===file.id)));
    }]
  ]});
  const board = element('div', '', 'notes-board');
  function draw() {
    libraryPreviews.reset();
    board.replaceChildren();
    const shown = filterLibraryFiles(notes.filter(file => Boolean(file.note?.archived) === noteBoard.archive));
    function change(file, patch) {
      save(files.map(current => current.id === file.id ? { ...file, note: { ...file.note, ...patch }, updated: Date.now() } : current));
    }
    for (const pinned of [true, false]) {
      const group = shown.filter(file => Boolean(file.note?.pinned) === pinned);
      if (!group.length) continue;
      if (pinned || shown.some(file => file.note?.pinned)) board.append(element('h2', pinned ? 'Pinned' : 'Other notes'));
      const tiled = libraryView() === 'grid';
      const grid = element('div', '', 'notes-grid' + (tiled ? '' : ' list'));
      for (const file of group) {
        if (tiled && hasFileRoles(file) && existingSharedId(file)) {
          grid.append(libraryFileEntry(file,true));
          continue;
        }
        const content = element('div','','library-card-preview grid-note-board');
        const card = tiled ? libraryFileEntry(file,true,content) : element('article');
        card.classList.add('note-card');
        const body = tiled ? content : card;
        body.style.backgroundColor = noteColors[file.note?.color] || '';
        const pin = ribbonTool(pinned ? 'Unpin note' : 'Pin note', 'pin', () => change(file, { pinned: !pinned }));
        const top = element('div', '', 'note-card-head');
        if (!tiled) {
          top.append(button(file.name, () => openWorkspaceFile(file), 'note-title'),pin);
          card.append(top);
        }
        if(file.note?.sketch?.length) {
          const preview=drawingSvg(file.note.sketch);preview.classList.add('note-sketch-preview');body.append(preview);
        }
        const reminder=workspaceRecords.find(r=>r.noteId===file.id);
        if(reminder) body.append(ribbonTool('Reminder · '+calendarDate(reminder.when).toLocaleString(),'calendar',()=>editRecord(reminder),true));
        if (file.content) body.append(element('p', file.content, 'note-preview'));
        for (const item of (file.note?.items || []).filter(item=>!file.note?.hideCompleted || !item.done).slice(0,5)) {
          const line = element('label', '', 'note-check');
          const box = element('input'); box.type = 'checkbox'; box.checked = item.done;
          box.onchange = () => change(file, { items: file.note.items.map(other => other.id === item.id ? { ...other, done: box.checked } : other) });
          line.append(box, element('span', item.text)); body.append(line);
        }
        const footer = element('div', '', 'note-actions');
        for (const value of file.note?.labels || []) footer.append(button(value, () => { library.label = value; renderNotes(host); }, 'note-label'));
        if (tiled) footer.append(pin);
        footer.append(ribbonTool(noteBoard.archive ? 'Unarchive note' : 'Archive note', 'archive', () => change(file, { archived: !noteBoard.archive })));
        if (tiled) {
          content.append(footer);
        } else {
          footer.append(actionTrigger(file)); card.append(footer);
        }
        grid.append(card);
      }
      board.append(grid);
    }
    if (!shown.length) board.append(element('p', library.search.trim() || library.label || library.starred || library.days ? 'No matching notes.' : noteBoard.archive ? 'Archive is empty.' : 'No notes yet.'));
  }
  host.replaceChildren(tools, board); draw();
}

function noteFindBar(surface, fields) {
  const bar=element('div','','note-find');bar.hidden=true;
  const query=element('input');query.type='search';query.placeholder='Find in note';query.setAttribute('aria-label','Find text in note');
  const replacement=element('input');replacement.placeholder='Replace with';replacement.setAttribute('aria-label','Replace with');
  const status=element('output');status.setAttribute('aria-live','polite');
  let matches=[],current=-1,returnFocus;
  function collect(){
    matches=[];
    if(query.value){
      const escape=char=>'\\'+char;
      const literal=Array.from(query.value,c=>'\\^$.*+?()[]{}|'.includes(c)?escape(c):c).join('');
      const pattern=new RegExp(literal,'giu');
      for(const field of fields())for(const match of field.value.matchAll(pattern)){
        matches.push({field,start:match.index,end:match.index+match[0].length});
      }
    }
    current=-1;showStatus();
  }
  function showStatus(){status.value=!query.value?'':matches.length?(current<0?matches.length+' matches':(current+1)+' of '+matches.length):'No matches';}
  function move(direction){
    if(!matches.length)return;
    current=current<0?(direction<0?matches.length-1:0):(current+direction+matches.length)%matches.length;
    const {field,start,end}=matches[current];
    field.focus();field.setSelectionRange(start,end);field.scrollIntoView({block:'nearest'});showStatus();
  }
  function replace(all){
    if(!matches.length)return;
    if(current<0)move(1);
    const targets=all?matches.slice().reverse():[matches[current]];
    const modified=new Set();
    for(const {field,start,end} of targets){
      field.setRangeText(replacement.value,start,end,'end');modified.add(field);
    }
    for(const field of modified)field.dispatchEvent(new Event('input',{bubbles:true}));
    collect();status.value=targets.length+' replaced';
  }
  function open(){
    if(bar.hidden)returnFocus=document.activeElement;
    bar.hidden=false;query.focus();query.select();collect();
  }
  function close(){bar.hidden=true;(returnFocus?.isConnected?returnFocus:fields()[0]).focus();}
  function key(event){
    if((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase()==='f'){
      event.preventDefault();open();return;
    }
    if(bar.hidden)return;
    if(event.key==='Escape'){event.preventDefault();close();}
    else if(event.key==='Enter' && (event.target===query || (event.metaKey || event.ctrlKey) && fields().includes(event.target))){
      event.preventDefault();move(event.shiftKey?-1:1);
    }
  }
  query.oninput=collect;
  surface.addEventListener('keydown',key);
  for(const kind of ['input','change'])surface.addEventListener(kind,()=>{if(!bar.hidden)collect();});
  // Search controls do not mutate the note or start an autosave.
  for(const kind of ['input','change'])bar.addEventListener(kind,event=>event.stopPropagation());
  bar.append(query,ribbonTool('Previous match','up',()=>move(-1)),ribbonTool('Next match','down',()=>move(1)),status,replacement,
    button('Replace',()=>replace(false)),button('Replace all',()=>replace(true)),ribbonTool('Close find','close',close));
  return {bar,open};
}

function buildNoteEditor(file, surface) {
  const canvas = element('div', '', 'note-paper');
  const input=element('textarea');input.value=file.content || '';input.setAttribute('aria-label','Content');
  input.placeholder='Write a note…';input.className='note-writing-area';canvas.append(input);
  const sketch=element('details','','note-sketch');sketch.open=Boolean(file.note?.sketch?.length);
  sketch.append(element('summary','Sketch'));
  const readSketch=drawingEditor({content:file.note?.sketch || []},sketch);
  const links=new Set(file.note?.fileIds || []);
  const linked=element('div','','note-links');
  function renderLinks() {
    linked.replaceChildren();
    for(const id of links) {
      const target=files.find(f=>f.id===id && !f.trash);
      const row=element('div','','note-link-row');
      if(target) row.append(ribbonTool('Open '+target.name,types[target.type][0],()=>openWorkspaceFile(target),true));
      else row.append(element('span','Unavailable file'));
      row.append(ribbonTool('Remove file link','close',()=>{links.delete(id);renderLinks();canvas.dispatchEvent(new Event('input',{bubbles:true}));}));
      linked.append(row);
    }
  }
  function chooseLink() {
    pickWorkspaceFile('Link a workspace file',new Set([file.id,...links]),f=>{
      links.add(f.id);renderLinks();canvas.dispatchEvent(new Event('input',{bubbles:true}));
    });
  }
  renderLinks();
  const checks = element('div', '', 'note-checklist');
  const items = [];
  let hideCompleted=Boolean(file.note?.hideCompleted);
  const visibility=ribbonTool('Hide completed items','checkboxField',()=>{
    hideCompleted=!hideCompleted;updateMoveButtons();
    checks.dispatchEvent(new Event('input',{bubbles:true}));
  });
  function updateMoveButtons(){
    visibility.setAttribute('aria-pressed',String(hideCompleted));
    const visible=items.filter(item=>!hideCompleted || !item.box.checked);
    for(const item of items){
      item.text.parentElement.hidden=hideCompleted && item.box.checked;
      item.up.disabled=item===visible[0];item.down.disabled=item===visible.at(-1);
    }
  }
  function addItem(data, focus, deferLayout=false) {
    const row = element('div', '', 'note-check-row');
    const box = element('input'); box.type = 'checkbox'; box.checked = Boolean(data.done); box.setAttribute('aria-label', 'Completed');
    const text = element('input'); text.value = data.text; text.placeholder = 'List item'; text.setAttribute('aria-label', 'List item');
    const item = { id: data.id || crypto.randomUUID(), box, text };
    function move(offset){
      const visible=items.filter(entry=>!hideCompleted || !entry.box.checked);
      const index=items.indexOf(item),other=visible[visible.indexOf(item)+offset];
      if(!other)return;
      const sibling=other.text.parentElement;
      if(offset<0)sibling.before(row);else sibling.after(row);
      items.splice(index,1);
      items.splice(items.indexOf(other)+(offset>0?1:0),0,item);
      updateMoveButtons();
      text.focus();
      checks.dispatchEvent(new Event('input',{bubbles:true}));
    }
    item.up=ribbonTool('Move item up','up',()=>move(-1));
    item.down=ribbonTool('Move item down','down',()=>move(1));
    items.push(item);
    const remove = ribbonTool('Remove checklist item', 'close', () => {
      items.splice(items.indexOf(item), 1); row.remove();updateMoveButtons();
      checks.dispatchEvent(new Event('input', { bubbles: true }));
    });
    text.onkeydown = event => {
      if (event.key === 'Enter') { event.preventDefault(); addItem({text:''}, true); }
    };
    box.addEventListener('change',updateMoveButtons);
    row.append(box, text, item.up, item.down, remove); checks.append(row);if(!deferLayout)updateMoveButtons();
    if (focus) { text.focus(); checks.dispatchEvent(new Event('input', { bubbles:true })); }
  }
  for (const data of file.note?.items || []) addItem(data,false,true);
  canvas.append(checks,sketch,linked);
  const label = field('Labels (comma separated)', 'input', (file.note?.labels || []).join(', '), canvas);
  const color = ribbonSelect('Note color', Object.keys(noteColors), () => { canvas.style.backgroundColor = noteColors[color.value]; });
  color.value = file.note?.color || 'Default'; canvas.style.backgroundColor = noteColors[color.value];
  const tools = element('div', '', 'app-ribbon');
  updateMoveButtons();
  const find=noteFindBar(surface,()=>[input,...items.filter(item=>!item.text.parentElement.hidden).map(item=>item.text)]);
  const convert=ribbonTool('Convert text to checklist','form',()=>{
    const lines=input.value.split(/\r?\n/).filter(line=>line.trim());
    if(!lines.length)return;
    for(const line of lines){
      const match=/^\s*[-*] \[([ xX])\] (.*)$/.exec(line);
      addItem({text:match?match[2]:line,done:!!match && match[1].toLowerCase()==='x'},false,true);
    }
    updateMoveButtons();input.value='';input.dispatchEvent(new Event('input',{bubbles:true}));
    items.find(item=>!item.text.parentElement.hidden)?.text.focus();
  });
  const updateConvert=()=>{convert.disabled=!input.value.trim();};
  input.addEventListener('input',updateConvert);updateConvert();

  tools.append(ribbonGroup('Find',ribbonTool('Find in note','find',find.open)),ribbonGroup('Insert',ribbonTool('Link workspace file','link',chooseLink,true), ribbonTool('Checklist item', 'form', () => addItem({ text:'' }, true), true),
    ribbonTool('Bullet', 'bullets', () => insertText(input, '• ')), ribbonTool('Date', 'calendar', () => insertText(input, new Date().toLocaleDateString()))),
    ribbonGroup('Checklist',convert,visibility),ribbonGroup('Appearance', color));
  if(file.meetingArchiveKey)tools.append(ribbonGroup('Meeting',ribbonTool('Download meeting archive','export',async()=>{
    try{await downloadMeetingArchive(file);}catch(error){workspaceAlert(error.message);}
  },true)));
  surface.append(tools, find.bar, canvas);
  return { content: () => input.value, metadata: () => ({ ...file.note, hideCompleted,color: color.value, sketch:readSketch(),fileIds:[...links],
    labels: [...new Set(label.value.split(',').map(s => s.trim()).filter(Boolean))],
    items: items.filter(item => item.text.value.trim()).map(item => ({ id: item.id, text: item.text.value, done: item.box.checked })) }) };
}

function importKeepNotes() {
  const picker = element('input'); picker.type = 'file'; picker.accept = '.json,application/json'; picker.multiple = true;
  picker.onchange = async () => {
    const added = [], skipped = [];
    const existingKeys = new Set(files.map(file => file.keepImport).filter(Boolean));
    const colors = {RED:'Clay',ORANGE:'Sand',YELLOW:'Sand',GREEN:'Sage',TEAL:'Sage',BLUE:'Slate',DARK_BLUE:'Slate',PURPLE:'Plum',PINK:'Plum',BROWN:'Clay',GRAY:'Slate'};
    for (const source of picker.files) {
      try {
        const data = JSON.parse(await source.text());
        if ((!Object.hasOwn(data,'textContent') && !Array.isArray(data.listContent)) || data.attachments?.length) {
          skipped.push(source.name); continue;
        }
        const key = [source.name,data.createdTimestampUsec || '',data.userEditedTimestampUsec || ''].join('|');
        if (existingKeys.has(key)) continue;
        const note = create('Note',data.title || source.name.replace(/\.json$/i,''),data.textContent || '');
        note.keepImport = key;
        note.note = {archived:!!data.isArchived,pinned:!!data.isPinned,color:colors[data.color] || 'Default',
          labels:(data.labels || []).map(label => label.name).filter(Boolean),
          items:(data.listContent || []).map(item => ({id:crypto.randomUUID(),text:String(item.text || ''),done:!!item.isChecked}))};
        if (data.isTrashed) note.trash = {root:note.id,at:Date.now()};
        added.push(note); existingKeys.add(key);
      } catch { skipped.push(source.name); }
    }
    if (added.length && !save([...files,...added])) return;
    if (skipped.length) workspaceAlert('Skipped files with attachments or unsupported data: ' + skipped.join(', '));
  };
  picker.click();
}
async function oneNoteRequest(path,note) {
  const response = await fetch('/api/onenote/' + path,{method:note ? 'POST' : 'GET',cache:'no-store',
    headers:{'Content-Type':'application/json','X-Workspace-Calendar':'1'},body:note ? JSON.stringify(note) : undefined});
  const body = await response.json(); if (!response.ok) throw Error(body.error || 'OneNote request failed.'); return body;
}
function oneNoteDialog(file) {
  const dialog = $('file-action-dialog'), body = $('file-action-body');
  $('file-action-title').textContent = 'Microsoft OneNote'; const info = element('p','Checking account…');
  body.replaceChildren(info); dialog.showModal();
  oneNoteRequest('status').then(async account => {
    if (!info.isConnected || !dialog.open) return;
    if (!account.configured) {info.textContent = 'This server needs Microsoft OAuth credentials to connect a notebook.';return;}
    if (!account.connected) {
      info.textContent = 'Connect your Microsoft account to copy notes between this workspace and OneNote.';
      body.append(button('Connect OneNote',() => location.assign('/api/onenote/connect')));return;
    }
    if (file) {
      info.textContent = 'Create a copy of “' + file.name + '” in your default OneNote notebook?';
      const send = button('Create OneNote page',async () => {
        send.disabled = true;
        try {
          const page = await oneNoteRequest('pages',{name:file.name,content:file.content || '',items:file.note?.items || []});
          info.textContent = 'Page created in OneNote.';
          if (page.web && safeMeetingUrl(page.web)) body.append(meetingAnchor('Open OneNote page',page.web));
        } catch(e) {info.textContent = e.message;send.disabled = false;}
      });
      body.append(send); return;
    }
    info.textContent = 'Choose a page to copy its text and checklists into Notes.';
    const list = element('div','','onenote-pages');
    const more = button('Load more pages',load);
    const disconnect = button('Disconnect OneNote',async () => {
      try {await oneNoteRequest('disconnect',{});dialog.close();} catch(e){info.textContent=e.message;}
    });
    body.append(list,more,disconnect);
    let skip = 0;
    async function load() {
      more.disabled = true;
      try {
        const result = await oneNoteRequest('pages?skip=' + skip);
        for (const page of result.pages) list.append(button(page.title,async () => {
          try {
            const {html} = await oneNoteRequest('content?id=' + encodeURIComponent(page.id));
            // An inert template keeps provider HTML and remote image resources out of the workspace DOM.
            const template = document.createElement('template'); template.innerHTML = html;
            const content = template.content;
            content.querySelectorAll('title,script,style').forEach(node => node.remove());
            const tasks = [...content.querySelectorAll('[data-tag]')].filter(node => /(?:^|,)to-do(?:[:,]|$)/.test(node.dataset.tag));
            const items = tasks.map(node => ({id:crypto.randomUUID(),text:node.textContent,done:node.dataset.tag.includes('to-do:completed')}));
            tasks.forEach(node => node.remove());
            content.querySelectorAll('br').forEach(node => node.replaceWith('\n'));
            content.querySelectorAll('p,li,div,h1,h2,h3,tr').forEach(node => node.append('\n'));
            const note = create('Note',page.title,content.textContent.trim());
            note.note = {labels:['OneNote'],items};
            if (save([...files,note])) {dialog.close();openWorkspaceFile(note);}
          } catch(e) {info.textContent=e.message;}
        }));
        skip += result.pages.length; more.hidden = !result.more;
        if (!skip) info.textContent = 'No pages in this notebook account.';
      } catch(e) {info.textContent=e.message;} finally {more.disabled=false;}
    }
    await load();
  }).catch(e => {info.textContent=e.message;});
}
function noteFileActions(file) {
  const tools = [button('Calendar reminder',()=>{
    closeFileMenu();
    const existing=workspaceRecords.find(r=>r.noteId===file.id);
    const time=new Date();time.setHours(time.getHours()+1,0,0,0);
    editRecord(existing || {type:'event',noteId:file.id,title:file.name,when:localDayKey(time)+'T'+String(time.getHours()).padStart(2,'0')+':00',reminder:10});
  }),button('Copy to Docs',() => {
    closeFileMenu();
    const doc = create('Doc',file.name,noteText(file)); doc.parent = file.parent;
    if (save([...files,doc])) openWorkspaceFile(doc);
  })];
  if(file.note?.sketch?.length) tools.push(button('Copy sketch to Drawings',()=>{
    closeFileMenu();const drawing=create('Drawing',file.name+' · Sketch',structuredClone(file.note.sketch));drawing.parent=file.parent;
    if(save([...files,drawing])) openWorkspaceFile(drawing);
  }));
  if (workspaceHasProviderAPI) tools.push(button('Copy to OneNote',() => {closeFileMenu();oneNoteDialog(file);}));
  return tools;
}
