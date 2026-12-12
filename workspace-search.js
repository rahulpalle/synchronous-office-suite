function initializeWorkspaceSearch() {
  const dialog = $('search-box');
  const input = $('search');
  const list = $('search-results');
  const trigger = $('search-toggle');
  const scoutTrigger = $('assistant-workspace-search');
  const sort = $('search-sort');
  let returnFocus;
  let oldestFirst = false;

  function draw() {
    const query = input.value.trim().toLowerCase();
    const results = [];
    const available = files.filter(file => !file.trash);
    if (window.betaAccount) {
      for (const kind of Object.keys(officeDefaults)) available.push(...betaLibraryFiles(kind));
    }
    for (const file of available) {
      if (query && !(file.sharedDocument ? file.name.toLowerCase().includes(query) : fileMatchesQuery(file, query))) continue;
      results.push({
        file, name:file.name, type:file.assistantChat ? 'Scout chat' : file.type,
        glyph:types[file.type][0], time:libraryFileTime(file),
        open:() => file.sharedDocument ? betaOpenShared(file) : openWorkspaceFile(file)
      });
    }
    if (query) {
      for (const record of workspaceRecords) {
        const fields = [record.title,record.body,record.recipient,record.location,...(record.guests || [])];
        if (!fields.some(value => value?.toLowerCase().includes(query))) continue;
        const [type,glyph] = {draft:['Email draft','mail'],event:['Calendar event','calendar'],meeting:['Meeting','video']}[record.type];
        results.push({name:record.title || type,type,glyph,
          time:record.updated || (record.when ? calendarDate(record.when).getTime() : 0),open:() => editRecord(record)});
      }
    }
    const ascending = query && oldestFirst;
    results.sort((a,b) => (ascending ? a.time-b.time : b.time-a.time) || libraryCollator.compare(a.name,b.name));
    if (query) {
      for (const app of pluginApps) {
        if (app.name.toLowerCase().includes(query))
          results.push({name:app.name,type:'Plugin',glyph:'plug',open:() => openPluginDetail(app)});
      }
    }
    const shown = query ? results : results.slice(0,6);
    $('search-summary').textContent = !shown.length ? (query ? 'No matching workspace items.' : 'No recent files.')
      : query ? results.length + (results.length === 1 ? ' result' : ' results') : 'Recent files';
    sort.hidden = !query || !results.some(item=>item.time);
    sort.textContent = oldestFirst ? 'Oldest first' : 'Newest first';
    list.replaceChildren(...shown.map(item => {
      const row = element('li');
      const action = button('', () => { close(); item.open(); }, 'workspace-search-result');
      action.append(outlineIcon(item.glyph),element('span',item.name),element('small',item.type));
      warmOfficeOnIntent(action,item.file);
      row.append(action);
      return row;
    }));
    list.scrollTop = 0;
  }

  function open(origin = document.activeElement) {
    if (dialog.open || document.querySelector('dialog:modal')) return;
    returnFocus = origin;
    input.value = '';
    oldestFirst = false;
    draw();
    dialog.showModal();
    for (const button of [trigger,scoutTrigger]) button.setAttribute('aria-expanded','true');
  }

  function close() {
    if (!dialog.open) return;
    dialog.close();
    for (const button of [trigger,scoutTrigger]) button.setAttribute('aria-expanded','false');
    (returnFocus?.isConnected ? returnFocus : trigger).focus({preventScroll:true});
    returnFocus = null;
  }

  input.before(outlineIcon('find'));
  $('search-close').append(outlineIcon('close'));
  $('search-close').onclick = close;
  scoutTrigger.append(outlineIcon('externalLink'));
  for (const button of [trigger,scoutTrigger]) button.onclick = () => open(button);
  sort.onclick = () => { oldestFirst = !oldestFirst; draw(); };
  input.oninput = draw;
  dialog.addEventListener('cancel',event => { event.preventDefault(); close(); });
  dialog.addEventListener('click',event => {
    if (event.target !== dialog) return;
    const rect = dialog.getBoundingClientRect();
    if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) close();
  });
  dialog.addEventListener('keydown',event => {
    // Modal keys belong to search even when a workspace editor or Scout is open underneath.
    event.stopPropagation();
    if (event.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      close();
      return;
    }
    if (event.target === input && event.key === 'Enter') {
      event.preventDefault();
      list.querySelector('button')?.click();
    }
    if ((event.key === 'ArrowDown' || event.key === 'ArrowUp') && (event.target === input || list.contains(event.target))) {
      event.preventDefault();
      const buttons = [...list.querySelectorAll('button')];
      const index = buttons.indexOf(event.target);
      const next = event.key === 'ArrowDown' ? Math.min(index+1,buttons.length-1) : index-1;
      (buttons[next] || input).focus();
    }
  });
  document.addEventListener('keydown',event => {
    if (event.key !== '/' || event.defaultPrevented || event.isComposing || event.metaKey || event.ctrlKey || event.altKey) return;
    if (event.target.isContentEditable || event.target.closest('input,textarea,select,[role="textbox"]') || document.querySelector('dialog[open]')) return;
    event.preventDefault();
    open();
  });
  return {open,close};
}
