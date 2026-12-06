const assistantAttachments = new Map();
let assistantThreadId = crypto.randomUUID();
const assistantOpenTabs = new Set([assistantThreadId]);
const assistantNewTabs = new Set([assistantThreadId]);
const assistantRequests = new Map();
const assistantDrafts = new Map();
const assistantProjects = new Map();
const assistantDraftParents = new Map();
const assistantContextLimit = 36000;
let assistantRecognition;

function assistantFileText(file) {
  if (file.officeExcerpt || file.officeBlob) return file.officeExcerpt || '';
  if (file.type === 'Doc') {
    const documentBody = documentContent(file);
    return Array.from(documentBody.childNodes, node => node.textContent).join('\n');
  }
  if (file.type === 'Chart') return chartReportText(file.content);
  if (file.type === 'Note') return noteText(file);
  if (file.type === 'Chat') return file.content.map(messageText).join('\n');
  if (file.type === 'Project') return [...(file.tasks || []).map(t=>[t.title,t.status,t.assignee,t.due,t.description].filter(Boolean).join(' · ')),...files.filter(f=>f.parent===file.id && !f.trash).map(f=>f.name)].join('\n');
  if (file.type === 'Sheet') return workbookSheets(file.content).map((sheet, index, sheets) =>
    sheet.name + '\n' + evaluateSheet(sheet.rows,sheets,sheet.name).map(row => row.join('\t')).join('\n')).join('\n\n');
  if (file.type === 'Slide') return file.content.map(([title, body, , right], i) =>
    'Slide ' + (i + 1) + ': ' + [title, body, right].filter(Boolean).join('\n')).join('\n\n');
  if (file.type === 'Drawing') return 'Drawing with ' + (file.content?.length ?? 0) + ' strokes.';
  if (isContainer(file)) return files.filter(item => item.parent === file.id && !item.trash).map(item => item.name).join('\n');
  return typeof file.content === 'string' ? file.content : JSON.stringify(file.content);
}

function assistantReadingMode() {
  const value = workspacePreference('assistantContext');
  return value==='false' || value==='off' ? 'off' : ['selection','folder','workspace'].includes(value) ? value : 'page';
}

function assistantProject(selection) {
  return files.find(file=>file.id===selection && file.type==='Project' && !file.trash);
}

function assistantReadingFolder(project, item) {
  const id = item ? item.parent : folder;
  return project || files.find(file=>file.id===id && isContainer(file) && !file.trash);
}

function assistantScope(selection = assistantProjects.get(assistantThreadId), mode = assistantReadingMode(), includeText=true) {
  if (mode==='off') return null;
  const project = assistantProject(selection);
  const item = activeEditor?.readFile();
  if(mode==='selection')return {mode,item,label:item?.name || 'Office selection',text:''};
  const container = mode==='folder' ? assistantReadingFolder(project,item) : null;
  if (mode==='page' || (mode==='folder' && !container)) {
    const page = item && !includeText ? {label:item.name || 'Untitled file',item} : currentAssistantPage(item);
    return {...page,mode:'page',parent:project?.id || page.parent};
  }
  const items = (container ? fileTree(container) : files).filter(file=>file.id!==container?.id && !file.trash && !file.assistantChat);
  const active = items.some(file=>file.id===item?.id) ? item : undefined;
  const label = container?.name || 'Entire workspace';
  return {label,mode,readRoot:container?.id,parent:project?.id || container?.id,item:active,items,
    text:includeText?[container?.type==='Project' ? assistantFileText(container) : '',
      ...items.map(file=>file.name+' · '+file.type),active ? assistantFileText(active) : ''].filter(Boolean).join('\n'):''};
}

function currentAssistantPage(item) {
  if (item) return { label: item.name || 'Untitled file', text: assistantFileText(item), item };
  const current = files.find(file => file.id === folder && !file.trash);
  const label = current?.name ?? view;
  if (connectors[view]) {
    return { label, text: localRecordsFor(view).map(({ title, when, body }) =>
      [title, when, body].filter(Boolean).join(' · ')).join('\n') };
  }
  if (view === 'Plugins') {
    return { label, text: pluginApps.filter(app => addedPlugins.has(app.name)).map(app => app.name + ' · ' + app.description).join('\n') };
  }
  const items = files.filter(file => {
    if (view === 'Trash') return file.trash?.root === file.id;
    if (file.trash || (file.assistantChat && view!=='Chats')) return false;
    if (view === 'Starred') return file.starred;
    if (view === 'Recent' || (view === 'Home' && !current)) return true;
    if (current) return file.parent === current.id;
    return types[file.type][1] === view;
  }).sort((a, b) => b.updated - a.updated);
  const home = $('home-grid');
  const text = view==='Home' && !home.hidden ? [...home.querySelectorAll('.home-item')].map(node=>node.textContent).join('\n') :
    current?.type==='Project' ? assistantFileText(current) : items.map(file=>file.name+' · '+file.type).join('\n');
  return { label, parent:current?.id || null, items, text };
}

function refreshAssistantContext() {
  if ($('assistant-panel').inert) return;
  const list = $('assistant-workspace');
  const projects = files.filter(file => !file.trash && file.type === 'Project')
    .sort((a,b)=>a.name.localeCompare(b.name));
  const choices = [...projects.map(file=>[file.id,file.name]),[':new','New project…'],['current','Don’t work in a project']];
  const optionsKey = JSON.stringify(choices);
  if (list.dataset.choices !== optionsKey) {
    list.replaceChildren(...choices.flatMap(([id,name]) => {
      const option = button(name, () => chooseScoutProject(id));
      option.value = id;
      return id===':new' ? [element('hr','','scout-project-divider'),option] : [option];
    }));
    list.dataset.choices = optionsKey;
  }
  const project = projects.find(file=>file.id===assistantProjects.get(assistantThreadId));
  const selected = project?.id || 'current';
  assistantProjects.set(assistantThreadId,selected);
  renderAssistantContextTabs(project);
  for (const option of list.querySelectorAll('button')) {
    if (option.value !== ':new') option.setAttribute('aria-pressed',String(option.value===selected));
  }
  const scope = assistantScope(undefined,undefined,false);
  const item = scope?.item;
  $('assistant-projects').dataset.scoped = String(Boolean(project));
  $('assistant-projects').title = project?.name || 'Don’t work in a project';
  const mode = scope?.mode || 'off';
  const contextMenu = $('assistant-context-menu');
  const container = assistantReadingFolder(project,item || activeEditor?.readFile());
  const folderOption = contextMenu.querySelector('[value=folder]');
  folderOption.disabled = !container;
  folderOption.parentElement.title = container?.name || 'Open a folder or select a project to use this scope';
  contextMenu.querySelector('[value='+mode+']').checked = true;
  const detail = mode==='selection' ? 'Selection only · Highlight text, select cells, or select a slide text box' :
    mode==='off' ? 'Workspace context is off' : (mode==='folder'?'Folder: ':mode==='page'?'Page: ':'')+scope.label;
  $('assistant-context').textContent = detail;
  $('assistant-context-detail').textContent = detail;
  $('assistant-document-context').title = 'Reading scope · '+detail;
}

function assistantConversation(id = assistantThreadId) {
  return files.find(file => file.id === id && file.assistantChat && !file.trash);
}

function renderAssistantLinks() {
  if ($('assistant-library').hidden) return;
  const list = $('assistant-history-list');
  const query = $('assistant-history-search').value.trim().toLowerCase();
  const threads = files.filter(file => file.assistantChat && !file.trash)
    .sort((a,b) => b.updated-a.updated);
  const containers = files.filter(file => !file.trash && ['Project','Folder'].includes(file.type))
    .sort((a,b)=>a.name.localeCompare(b.name));
  const byId = new Map(containers.map(file=>[file.id,file]));
  const grouped = new Map(containers.map(file=>[file.id,[]]));
  const searchMatches = [];
  for (const chat of threads) {
    const locations = new Set();
    let parent = byId.get(chat.parent);
    let hasProject = false;
    while (parent && !locations.has(parent)) {
      locations.add(parent);
      if (parent.type==='Project') hasProject = true;
      parent = byId.get(parent.parent);
    }
    if (!hasProject) {
      const scoped = byId.get(chat.content.findLast(message=>message.scopeId)?.scopeId);
      if (scoped?.type==='Project') locations.add(scoped);
    }
    for (const location of locations) grouped.get(location.id).push(chat);
    if (query && chat.name.toLowerCase().includes(query)) searchMatches.push(chat);
  }
  const priorOpen = new Map([...list.querySelectorAll('details')].map(node=>[node.dataset.container,node.open]));
  const sections = [];
  function section(title) {
    const group = element('section');
    group.setAttribute('aria-label',title);
    group.append(element('h3',title));
    sections.push(group);
    return group;
  }
  function addChats(group, chats, empty) {
    if (!chats.length) group.append(element('p',empty));
    for (const chat of chats) {
      const row = element('div','','scout-history-row');
      const link = button(chat.name,()=>openAssistantThread(chat.id),'scout-history-link');
      link.dataset.thread = chat.id;
      link.title = chat.name;
      link.setAttribute('aria-label','Resume '+chat.name);
      if (chat.id===assistantThreadId) link.setAttribute('aria-current','true');
      row.append(link,actionTrigger(chat));
      group.append(row);
    }
  }
  if (query) {
    if (searchMatches.length) addChats(section('Chats'),searchMatches);
  } else {
    addChats(section('Starred'),threads.filter(chat=>chat.starred),'No starred chats');
    const recent = section('Recents');
    addChats(recent,threads.slice(0,5),'No recent chats');
    if (threads.length>5) recent.append(button('Show all chats',()=>{
      list.querySelector('section[aria-label="Chats"] h3').focus();
    },'scout-show-all'));
  }
  for (const type of ['Project','Folder']) {
    const members = containers.filter(file=>file.type===type && file.name.toLowerCase().includes(query));
    if (query && !members.length) continue;
    const group = section(type+'s');
    if (!members.length) group.append(element('p','No '+type.toLowerCase()+'s yet'));
    for (const file of members) {
      const chats = grouped.get(file.id);
      const details = element('details');
      details.dataset.container = file.id;
      details.open = query ? true : (priorOpen.get(file.id) ?? Boolean(chats.length));
      const summary = element('summary');
      summary.title = file.name;
      summary.append(outlineIcon(type==='Project'?'project':'folder'),element('span',file.name));
      const children = element('div','','scout-history-children');
      if (chats.length) addChats(children,chats);
      const start = button('New chat',()=>openAssistantThread(null,false,file),'scout-group-new');
      start.setAttribute('aria-label','New chat in '+file.name);
      start.prepend(outlineIcon('plus'));
      children.append(start);
      details.append(summary,children);
      group.append(details);
    }
  }
  if (!query) {
    const chats = section('Chats');
    chats.querySelector('h3').tabIndex=-1;
    addChats(chats,threads,'No chats yet');
  }
  if (!sections.length) sections.push(element('p','No matches'));
  list.replaceChildren(...sections);
}
function showAssistantHistory(open, focusNewChat = true) {
  $('assistant-library').hidden = !open;
  $('assistant-history-toggle').setAttribute('aria-expanded', String(open));
  if (open) {
    renderAssistantLinks();
    if (focusNewChat) $('assistant-library-new').focus({preventScroll:true});
  }
  else {
    $('assistant-history-search').value='';
    $('assistant-history-search').hidden=true;
    $('assistant-history-find').setAttribute('aria-expanded','false');
  }
}

function renderAssistantTabs() {
  const bar = $('assistant-tabs');
  const tabs = [...assistantOpenTabs].map(id => [id,assistantConversation(id)?.name || 'New chat']);
  const signature = JSON.stringify([assistantThreadId,tabs]);
  if (bar.dataset.signature === signature) return;
  const focusedTab = bar.contains(document.activeElement);
  bar.dataset.signature = signature;
  bar.replaceChildren(...tabs.map(([id,title]) => {
    const selected = assistantThreadId === id;
    const group = element('div','','assistant-tab');
    group.setAttribute('role','presentation');
    const tab = button(title, () => openAssistantThread(id, true));
    tab.id = 'assistant-tab-'+id;
    tab.title = title;
    tab.setAttribute('role','tab');
    tab.setAttribute('aria-controls','assistant-chat');
    tab.setAttribute('aria-selected',String(selected));
    tab.tabIndex = selected ? 0 : -1;
    const close = button('', () => closeAssistantTab(id), 'icon-button assistant-tab-close');
    close.setAttribute('aria-label','Close tab: '+title);
    close.title = 'Close tab';
    close.tabIndex = -1;
    close.append(outlineIcon('close'));
    group.append(tab,close);
    return group;
  }));
  const active = bar.querySelector('[aria-selected=true]');
  $('assistant-chat').setAttribute('aria-labelledby',active.id);
  if (focusedTab) active.focus({preventScroll:true});
  const group = active.closest('.assistant-tab');
  if (group.offsetLeft < bar.scrollLeft) bar.scrollLeft = group.offsetLeft;
  if (group.offsetLeft + group.offsetWidth > bar.scrollLeft + bar.clientWidth)
    bar.scrollLeft = group.offsetLeft + group.offsetWidth - bar.clientWidth;
}

async function closeAssistantTab(id) {
  const draft = id === assistantThreadId ? {prompt:$('assistant-prompt').value,attachments:[...assistantAttachments]} : assistantDrafts.get(id);
  if (assistantNewTabs.has(id) && (draft?.prompt.trim() || draft?.attachments.length) &&
      !await workspaceConfirm('Discard this unsent chat?', 'Discard')) return;
  const tabs = [...assistantOpenTabs];
  const replacement = tabs[tabs.indexOf(id)+1] || tabs[tabs.indexOf(id)-1];
  assistantOpenTabs.delete(id);
  if (id === assistantThreadId) openAssistantThread(replacement || null, true);
  else renderAssistantTabs();
  if (assistantNewTabs.delete(id)) {
    assistantDrafts.delete(id);
    assistantDraftParents.delete(id);
  }
}

function syncAssistantConversation() {
  if ($('assistant-panel').inert) return;
  for (const id of assistantOpenTabs) {
    if (!assistantNewTabs.has(id) && !assistantConversation(id)) assistantOpenTabs.delete(id);
  }
  if (!assistantOpenTabs.has(assistantThreadId)) {
    openAssistantThread([...assistantOpenTabs].at(-1) || null);
    return;
  }
  renderAssistantLinks();
  const thread = assistantConversation();
  renderAssistantTabs();
  const history = $('assistant-thread');
  const messages = thread?.content || [];
  const signature = JSON.stringify([assistantThreadId,messages,messages.flatMap(m=>(m.links || []).map(l=>l.record?
    workspaceRecords.find(r=>r.id===l.id)?.title:files.find(f=>f.id===l.id && !f.trash)?.name))]);
  if (history._signature !== signature) {
    history._signature = signature;
    history.replaceChildren(...messages.map(message => {
      const role = message.role === 'assistant' ? 'assistant' : 'user';
      const entry = element('article','','assistant-message assistant-'+role);
      entry.append(element('strong',role === 'user' ? 'You' : 'Scout'),element('p',message.text));
      const detail=[message.contextLabel,...(Array.isArray(message.attachmentNames)?message.attachmentNames:[])].filter(Boolean);
      for (const link of message.links || []) {
        const target = link.record ? workspaceRecords.find(r=>r.id===link.id) : files.find(file => file.id === link.id && !file.trash);
        if (target) {
          const open = button('Open ' + (link.record ? target.title : target.name), () => {
            if (link.record) {
              const current = workspaceRecords.find(record => record.id === link.id);
              if (current) editRecord(current);
              return;
            }
            const current = files.find(file => file.id === link.id && !file.trash);
            if (!current) return;
            if (matchMedia('(max-width:1000px)').matches) toggleAssistant(false);
            openWorkspaceFile(current);
          },'assistant-file-link');
          if (!link.record && types[target.type]) open.prepend(outlineIcon(types[target.type][0]));
          entry.append(open);
        }
      }
      if(detail.length) entry.append(element('small',detail.join(' · '),'assistant-message-source'));
      return entry;
    }));
    history.scrollTop = history.scrollHeight;
  }
  const busy=assistantRequests.has(assistantThreadId);
  $('assistant-send').disabled=busy;
  $('assistant-send').hidden=busy;
  $('assistant-stop').hidden=!busy;
  $('assistant-stop').disabled=busy && assistantRequests.get(assistantThreadId).committing===true;
}

function openAssistantThread(id, focusTab = false, container = null) {
  if (id && !assistantNewTabs.has(id) && !assistantConversation(id)) return;
  if (!id) {
    id = crypto.randomUUID();
    assistantNewTabs.add(id);
    if (container) {
      assistantDraftParents.set(id,container.id);
      if (container.type==='Project') assistantProjects.set(id,container.id);
    }
  }
  assistantOpenTabs.add(id);
  if (!assistantProjects.has(id)) assistantProjects.set(id,assistantConversation(id)?.content.findLast(message=>message.scopeId)?.scopeId || 'current');
  if (id !== assistantThreadId) {
    assistantDrafts.set(assistantThreadId,{prompt:$('assistant-prompt').value,attachments:[...assistantAttachments]});
    const draft = assistantDrafts.get(id);
    assistantThreadId = id;
    assistantRecognition?.abort();
    assistantAttachments.clear();
    for (const [key,value] of draft?.attachments || []) assistantAttachments.set(key,value);
    refreshAssistantContext();
    $('assistant-prompt').value = draft?.prompt || '';
    $('assistant-status').textContent = assistantRequests.has(id) ? 'Waiting for the model…' : '';
  }
  showAssistantHistory(false);
  toggleAssistant(true);
  if (focusTab) $('assistant-tab-'+id)?.focus({preventScroll:true});
}

function writeAssistantMessage(thread, role, text, details = {}) {
  const message = {id:crypto.randomUUID(),role,text,links:[],at:Date.now(),...details};
  const updated = {...thread,updated:Date.now(),content:[...thread.content,message]};
  return save(files.some(f=>f.id===thread.id) ? files.map(f=>f.id===thread.id ? updated : f) : [...files,updated]);
}

function localAssistantReply(prompt, scope, attachments, conversation) {
  const message = prompt.toLowerCase().replace(/[.!?,'’…\s]+$/u,'');
  const previous = conversation?.content.findLast(entry=>entry.role==='assistant');
  if (/^(?:hi|hey|hello)(?:[ ,]+scout)?$/.test(message)) {
    return previous ? 'Hey again! What would you like to work on?' : 'Hi! What can I help you with?';
  }
  if (/^(?:thanks|thank you)(?: so much| scout)?$/.test(message)) return 'You’re welcome!';
  if (/^(?:help|what can you (?:do|help (?:me )?with))$/.test(message)) {
    return 'I can summarize a file you open or attach, create projects and tasks, and draft emails. For example, try “Create a project called Launch with tasks Review budget and Schedule kickoff.”';
  }
  const fileQuery = /^(?:please )?(?:(list|show)(?: me)? (?:the |my |all )?files|(count) (?:the |my |all )?files|(how many) files(?: are there| do i have)?)(?: (?:here|in this folder|in this workspace))?$/.exec(message);
  if (fileQuery) {
    if (!scope?.items) return 'Select a folder or workspace under Context so I can see its files.';
    const available = scope.items.filter(file=>!file.trash && !file.assistantChat && !isContainer(file));
    if (!available.length) return 'I don’t see any files in '+scope.label+'.';
    const count = available.length+' '+(available.length===1 ? 'file' : 'files');
    return fileQuery[1] ? count+' in '+scope.label+'\n'+available.map(file=>'• '+file.name).join('\n') :
      'I found '+count+' in '+scope.label+'.';
  }
  if (!/^(?:(?:please|can you|could you|would you)\s+)*(?:summari[sz]e\b|(?:give me )?(?:an? )?(?:summary|overview)\b)/i.test(prompt)) {
    return 'I’m using built-in commands in this chat. For open-ended questions and follow-ups, choose a connected model or set one up in Settings → Assistant.';
  }
  const sections = [];
  if (scope?.item?.type === 'Sheet' && (!scope.item.officeExtension || scope.item.officeSheetPreview)) {
    const summary = analyze(scope.item);
    sections.push(scope.label + '\n' + summary.shape + '\n' + summary.body);
  } else if (scope) {
    const lines = scope.text.trim().split(/\n+|(?<=[.!?])\s+/).filter(Boolean);
    if (lines.length) sections.push(scope.label + '\n' + lines.slice(0, 6).map(line => '• ' + line.slice(0, 380)).join('\n'));
  }
  for (const [label, content] of attachments) {
    if (content.trim()) sections.push(label + '\n' + content.trim().slice(0, 650));
  }
  return sections.join('\n\n') || 'There is no content in the selected context yet.';
}

function assistantArtifactType(prompt) {
  const command=prompt.match(/^(?:(?:please|can you|could you|would you|help me)\s+)*(?:create|make|build|generate|draft|turn|convert|combine|merge|transform|prepare|write|put together)\b(?:\s+me\b)?(.+)/i);
  if (!command) return null;
  const request=command[1].split(/\b(?:into|as)\s+(?:an?\s+)?/i).at(-1).split(/\b(?:from|based on|using)\b/i)[0];
  if(/^\s*(?:an? |some |new )*(?:tasks?|projects?|folders?|events?|meetings?|emails?)\b/i.test(request))return null;
  const match=request.match(/\b(presentation|slide deck|deck|slides|powerpoint|document|doc|brief|memo|note|report|dashboard|charts?|form|survey|questionnaire|spreadsheet|workbook|sheet)\b/i);
  if (!match) return null;
  const name=match[0].toLowerCase();
  if (/presentation|deck|slides|powerpoint/.test(name)) return 'Slide';
  if (/report|dashboard|chart/.test(name)) return 'Chart';
  if (/form|survey|questionnaire/.test(name)) return 'Form';
  if (/spreadsheet|workbook|sheet/.test(name)) return 'Sheet';
  return name==='note'?'Note':'Doc';
}
async function assistantSources(prompt,scope,attached) {
  const sources=[...attached];
  function include(file) {
    if (!sources.some(source=>source.file?.id===file.id)) sources.push({name:file.name,file,text:assistantFileText(file)});
  }
  if (scope && scope.mode!=='page' && !sources.length) {
    const matching=(scope.items || []).filter(f=>f.id!==scope.item?.id && !f.trash && !f.assistantChat && !isContainer(f) && prompt.toLowerCase().includes(f.name.toLowerCase()));
    for (const file of matching.slice(0,4)) include(file);
  }
  if (scope?.item && !sources.length) {include(scope.item);sources[0].liveEdits=Boolean(activeEditor?.dirty());}
  for (const source of sources) {
    if (!source.text && source.file?.officeBlob) {
      const preview=await officeContext(await savedOfficeBlob(source.file),source.file.type);
      source.text=preview.officeExcerpt || '';
    }
  }
  return sources;
}
function assistantSampleFinancialReport() {
  const months=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const revenue=[84000,91000,95000,98000,104000,108000,106000,114000,121000,126000,132000,143000];
  const expenses=[69000,72000,75000,78000,80000,83000,85000,87000,91000,94000,97000,101000];
  const matrix=[['Month','Revenue','Expenses','Operating profit','Revenue budget'],
    ...months.map((month,i)=>[month,revenue[i],expenses[i],revenue[i]-expenses[i],85000+i*5000])];
  const report=Object.assign(newChartReport(),chartDataset(matrix));
  report.source.name='Synthetic monthly financial data';
  const page=report.pages[0];
  page.name='Financial overview';
  for(const [kind,title,y] of [
    ['kpi','Total revenue','Revenue'],
    ['kpi','Total expenses','Expenses'],
    ['kpi','Operating profit','Operating profit'],
    ['line','Monthly revenue','Revenue'],
    ['column','Monthly expenses','Expenses'],
    ['line','Monthly operating profit','Operating profit'],
    ['column','Monthly revenue budget','Revenue budget']
  ]){
    page.visuals.push({...newReportVisual(report,kind),title,x:'Month',y,format:'USD'});
  }
  page.visuals.push({...newReportVisual(report,'table'),title:'Monthly revenue detail',format:'USD',wide:true});
  return report;
}

async function assistantBuildArtifact(type, prompt, sources, parent, draft, id, sampleFinancialDashboard) {
  const charts=[],reports=[],tables=new Map();
  for (const source of sources) {
    const file=source.file;
    let matrix=source.matrix,tab=source.tab;
    if (file?.type==='Sheet' && !matrix) {
      if(file.officeSheetPreview && (!file.officeBlob || source.liveEdits)) matrix=file.officeSheetPreview;
      else {
        const book=await chartWorkbook(file);
        const named=prompt.match(/(?:tab|worksheet)\s+["“]([^"”]+)["”]/i)?.[1];
        tab=named?book.names.find(n=>n.toLowerCase()===named.toLowerCase()):book.names[0];
        if(!tab)throw Error('Choose a worksheet in '+file.name+': '+book.names.join(', '));
        matrix=book.read(tab);
      }
    }
    if (!matrix && /\.csv$/i.test(source.name)) matrix=parseCSV(source.text);
    if (!matrix && /\.tsv$/i.test(source.name)) matrix=source.text.trim().split(/\r?\n/).map(row=>row.split('\t'));
    if(matrix?.length) tables.set(source,matrix);
    let report=file?.type==='Chart' ? file.content : null;
    if(matrix?.length>1 && ['Slide','Doc','Chart'].includes(type)) {
      report=Object.assign(newChartReport(),chartDataset(matrix));
      report.source={name:source.name,...(file?.id && tab?{sheetId:file.id,tab}:{})};
      report.pages[0].visuals.push(newReportVisual(report));
    }
    if(report) {
      reports.push(report);
      for(const page of report.pages) for(const visual of page.visuals) {
        const points=chartGroups(report,visual,chartFilteredRows(report,page));
        if(points.length) charts.push(reportOfficeVisual(visual,points));
      }
    }
  }
  const base=sources[0]?.name || prompt.replace(/^(?:please )?(?:create|make|build|draft|write|generate) (?:an? )?/i,'').slice(0,90);
  const name=sampleFinancialDashboard ? 'Mock Financial Dashboard' :
    draft?.title || base+({Slide:' presentation',Chart:' report',Doc:' brief',Note:' notes',Form:' survey',Sheet:' workbook'})[type];
  const sections=draft?.sections?.length ? draft.sections : sources.filter(s=>s.text?.trim() || tables.has(s)).flatMap(source=>{
    if(source.file?.type==='Chart')return source.file.content.pages.map(page=>({heading:page.name,body:page.visuals.map(chartTitle).join('\n')}));
    if(tables.has(source)) {
      const matrix=tables.get(source);
      return [{heading:source.name,body:matrix ? (matrix.length-1)+' rows · '+matrix[0].length+' columns\n'+matrix[0].join(' · '):source.name}];
    }
    const chunks=source.text.slice(0,36000).split(/\n+/).map(t=>t.trim()).filter(Boolean);
    return chunks.reduce((acc,line)=>{
      const last=acc.at(-1);
      if(!last || last.body.length+line.length>850)acc.push({heading:source.name,body:line});
      else last.body+='\n'+line;
      return acc;
    },[]);
  });
  let content;
  if(sampleFinancialDashboard) content=assistantSampleFinancialReport();
  else if(type==='Chart') {
    if(!reports.length) throw Error('Attach a worksheet, CSV, or chart report to build a dashboard.');
    content=structuredClone(reports[0]);
    if(reports.length>1) throw Error('Choose one dataset for a dashboard. A presentation can combine multiple reports.');
  } else if(type==='Slide') content=[[name,sources.map(s=>s.name).join(' · '),'cover'],...sections.map(s=>[s.heading,s.body])];
  else if(type==='Form') {
    const questions=(draft ? sections.map(s=>s.heading) : sources.flatMap(s=>s.text.split(/\n+/))).map(q=>q.trim()).filter(Boolean);
    if(!questions.length) throw Error('Attach a list of questions or choose a configured model to draft a form.');
    content={description:name,questions,fields:questions.map(label=>({id:crypto.randomUUID(),label,type:'text',required:false,options:[]})),responses:[]};
  } else if(type==='Sheet') {
    if(!tables.size && !sections.length) throw Error('Attach a dataset or enter the material to put in the worksheet.');
    const lib=await chartLibrary('workbook'),book=lib.utils.book_new();
    for(const [source,rows] of tables){
      const base=source.name.replace(/[\[\]:*?\/\\]/g,' ').replace(/^'+|'+$/g,'').trim().slice(0,31) || 'Data';
      let tab=base,number=1;
      while(book.SheetNames.some(name=>name.toLowerCase()===tab.toLowerCase())){
        const suffix=' '+(++number);tab=base.slice(0,31-suffix.length)+suffix;
      }
      const cells=rows.map((row,i)=>i===0?row:row.map(value=>{
        if(typeof value==='string' && /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value) && value.replace(/[^0-9]/g,'').length<=15)return Number(value);
        return value;
      }));
      lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet(cells),tab);
    }
    if(!tables.size)lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet([['Topic','Details'],...sections.map(s=>[s.heading,s.body])]),'Sheet 1');
    const record={...create(type,name),id,parent,officeExtension:'xlsx'};
    const result=await commitOfficeBlob(record,undefined,new Blob([lib.write(book,{type:'array',bookType:'xlsx'})]));
    if(window.betaAccount)await betaFlush();
    return result;
  } else content=sections.map(s=>[s.heading,s.body].join('\n')).join('\n\n');
  if(!sources.length && !draft && !sampleFinancialDashboard) throw Error('Attach a source file or open it with Context selected. A configured model can also draft from your instructions.');
  const record={...create(type,name,content),id,parent};
  if(charts.length && ['Slide','Doc'].includes(type))return saveReportArtifact(record,undefined,charts);
  if(!save([...files,record])) throw Error('Could not save the new file.');
  if(window.betaAccount) await betaFlush();
  return record;
}

async function assistantModelReply({model,artifactType,history,scope,sources,request,selection}) {
  const visible=(scope?.item && scope.mode==='page' ? [scope.item] : scope?.items || [])
    .filter(f=>!f.trash && !f.assistantChat);
  const included=new Map();
  let manifestLength=0;
  for (const f of visible) {
    const row={id:f.id,type:f.type,name:f.name};
    manifestLength+=JSON.stringify(row).length+1;
    if(manifestLength>12000)break;
    included.set(f.id,row);
  }
  const allowActions=assistantActionsEnabled();
  const savedInstructions = savedAssistantInstructions();
  const manualEffort = currentAssistantEffort();
  const reasoningEffort = workspacePreference('assistantEffortAuto')==='true' ? undefined : manualEffort;
  async function query(allowRead){
    const context={page:scope && {name:scope.label.slice(0,300),text:scope.text.slice(0,14000)},files:[...included.values()],
      ...(selection ? {selection:selection.kind==='text'?{text:selection.text}:{rows:selection.rows}} : {}),
      localDate:calendarTime(new Date(),true),attachments:[],
      ...(savedInstructions ? {savedInstructions} : {})};
    while(context.page?.text && JSON.stringify(context).length>60000)context.page.text=context.page.text.slice(0,Math.floor(context.page.text.length*.8));
    for(const source of sources){
      let text=source.text || '';
      const max=Math.min(12000,Math.max(0,64000-JSON.stringify(context).length-source.name.length-100));
      text=text.slice(0,max);
      const item={name:source.name,text};
      while(item.text && JSON.stringify({...context,attachments:[...context.attachments,item]}).length>65000)item.text=item.text.slice(0,Math.floor(item.text.length*.8));
      if(item.text)context.attachments.push(item);
    }
    const timeout=setTimeout(()=>request.abort(new DOMException('The model request timed out.','TimeoutError')),manualEffort ? 95000 : 45000);
    try {
      const response=await fetch('/api/assistant',{method:'POST',headers:{'Content-Type':'application/json'},
        body:JSON.stringify({model,reasoningEffort,artifactType,allowActions,allowRead,selectionKind:selection?.kind,messages:history,context:JSON.stringify(context),
          images:sources.filter(source=>source.image).map(source=>source.image)}),
        signal:request.signal});
      const result=await response.json();
      if(!response.ok)throw Error(result.error || 'The model request failed.');
      if((result.actions || result.draft) && !allowActions && !artifactType)throw Error('Ask Scout directly to make this change.');
      return result;
    }finally{clearTimeout(timeout);}
  }
  const readIds=new Set(sources.filter(source=>source.file).map(source=>source.file.id));
  let result;
  for(let remaining=3;;remaining--){
    const canRead=remaining>0 && [...included.keys()].some(id=>!readIds.has(id));
    result=await query(canRead);
    if(!result.readFiles)break;
    if(!canRead || result.readFiles.every(id=>readIds.has(id)))throw Error('Scout could not find more files to read in the selected context.');
    for(const id of new Set(result.readFiles)){
      if(!included.has(id))throw Error('That file is outside the selected context.');
      const file=files.find(f=>f.id===id && !f.trash);
      if(!file)throw Error('A requested file is no longer available.');
      if(scope?.readRoot){
        const parent=files.find(f=>f.id===scope.readRoot && !f.trash);
        if(!parent || !fileTree(parent).some(f=>f.id===id))throw Error('A requested file moved outside the selected folder.');
      }
      if(!readIds.has(id)){
        const source=(await assistantSources('',null,[{name:file.name,file,text:assistantFileText(file)}]))[0];
        sources.push(source);
        readIds.add(id);
      }
    }
    request.signal.throwIfAborted();
  }
  if(!result.text && !result.draft && !result.actions && !result.selectionEdit)throw Error('The model returned no answer or workspace action.');
  return result;
}

const internalScoutError=error=>error instanceof ReferenceError || error instanceof TypeError || error instanceof SyntaxError;
const scoutErrorMessage=error=>internalScoutError(error)?'Something went wrong. Try again.':error.message;

async function sendAssistantMessage(value) {
  const thread=assistantThreadId;
  try {await runAssistantMessage(value);}
  catch(error){
    if(assistantThreadId===thread)$('assistant-status').textContent=scoutErrorMessage(error);
  }
}

async function runAssistantMessage(value) {
  const prompt = value.trim();
  if (!prompt) return;
  const pending=assistantRequests.get(assistantThreadId);
  if(pending){
    if(pending.committing && $('assistant-prompt').value.trim()===prompt)pending.nextPrompt=prompt;
    return;
  }
  if (prompt.length > 4000) {
    $('assistant-status').textContent = 'Use a message of 4,000 characters or fewer.';
    return;
  }
  const contextEditor = activeEditor;
  const readingMode = assistantReadingMode();
  const useSelection=readingMode==='selection';
  let scope = assistantScope();
  const attached = [...assistantAttachments.values()].map(source=>({...source}));
  if(useSelection && attached.length){
    $('assistant-status').textContent='Remove the attachments to work on the Office selection.';
    return;
  }
  const selectedScope=assistantProjects.get(assistantThreadId) || 'current';
  const conversation=assistantConversation();
  if(!useSelection && !attached.length && scope && scope.mode!=='page' && /\b(it|them|that|those|attached|previous|same)\b/i.test(prompt)){
    const receipt=conversation?.content.at(-1);
    if(!scope?.item && receipt?.role==='assistant' && !/\b(attached|previous|same)\b/i.test(prompt)){
      for(const link of (receipt.links || []).filter(l=>!l.record).slice(-4)){
        const file=scope?.items?.find(f=>f.id===link.id && !f.trash);
        if(file)attached.push({key:file.id,name:file.name,file,text:assistantFileText(file)});
      }
    }
    const previous=conversation?.content.findLast(m=>m.role==='user' && m.scopeId===selectedScope && m.sources?.length);
    for(const source of attached.length?[]:(previous?.sources || [])) {
      if(source.fileId) {
        const file=scope.items?.find(f=>f.id===source.fileId && !f.trash);
        if(file)attached.push({key:file.id,name:file.name,file,text:assistantFileText(file)});
      } else if(!source.reattach) attached.push({key:'upload:'+source.name,name:source.name,text:source.text,matrix:source.matrix});
      else { $('assistant-status').textContent='Reattach '+source.name+' to use its full dataset again.';return; }
    }
  }
  const attachments = attached.map(source=>[source.name,source.text]);
  let artifactType = assistantArtifactType(prompt);
  const sampleFinancialDashboard = artifactType==='Chart' && !attached.length &&
    /^(?:(?:please|can you|could you|would you|help me)\s+)*(?:build|create|make|generate)(?: me)? (?:an? )?(?:(?:entire|full|complete) )?(?:mock|sample|demo) (?:financial|finance) dashboard[.!?]?$/i.test(prompt.replace(/\s+/g,' '));
  const model = resolvedAssistantModel();
  if (model==='local' && attached.some(source=>source.image)) {
    $('assistant-status').textContent = 'Choose a connected model to read image or video attachments.';
    return;
  }
  const project=assistantProject(selectedScope);
  const parent=scope?.parent ?? project?.id ?? scope?.item?.parent ?? null;
  const draftParent = assistantDraftParents.get(assistantThreadId);
  const thread = assistantConversation() || {...create('Chat',prompt.replace(/\s+/g,' ').slice(0,80)),id:assistantThreadId,assistantChat:true,
    parent:files.some(file=>file.id===draftParent && isContainer(file) && !file.trash) ? draftParent : null};
  const id = thread.id;
  assistantThreadId = id;
  const request=new AbortController();
  assistantRequests.set(id,request);
  if (!writeAssistantMessage(thread,'user',prompt,{scopeId:selectedScope,contextLabel:scope?.label || '',attachmentNames:attachments.map(([name])=>name),
    sources:attached.map(s=>s.file?{name:s.name,fileId:s.file.id}:s.image || s.matrix && JSON.stringify(s.matrix).length>24000?{name:s.name,reattach:true}:{name:s.name,text:s.text,matrix:s.matrix})})) {
    assistantRequests.delete(id);
    syncAssistantConversation();
    return;
  }
  assistantNewTabs.delete(id);
  assistantDraftParents.delete(id);
  const history = assistantConversation(id).content.slice(-12).map(m=>({role:m.role === 'assistant'?'assistant':'user',content:messageText(m).slice(0,12000)}));
  $('assistant-prompt').value = '';
  assistantAttachments.clear();
  refreshAssistantContext();
  $('assistant-status').textContent = model==='local' || sampleFinancialDashboard ? '' : 'Waiting for the model…';
  let committed=false;
  try {
    const actionsEnabled=assistantActionsEnabled();
    if(useSelection){
      if(!contextEditor?.readScoutSelection)throw Error('Open a supported Office editor and select the content you want Scout to work on.');
      const target=await contextEditor.readScoutSelection(request.signal);
      const selectedData=target.kind==='text'?target.text:target.rows;
      if(JSON.stringify(selectedData).length>12000)throw Error('Select a smaller section to work on.');
      const literal=/^(?:please )?(replace (?:the )?selection with|set (?:the )?selected cells to)\s+([\s\S]+)$/i.exec(prompt);
      if(literal && /^set\b/i.test(literal[1]) && target.kind!=='cells')
        throw Error('Select cells in a spreadsheet to use that command.');
      let result;
      if(literal && (model==='local' || /^["“][\s\S]*["”]$/.test(literal[2]))){
        const value=literal[2].replace(/^["“]([\s\S]*)["”]$/,'$1');
        result={selectionEdit:{replacement:target.kind==='cells'?target.rows.map(row=>row.map(()=>value)):value}};
      }else if(model==='local'){
        result={text:'To make a direct edit, say “Replace selection with” followed by the text or cell value. Connect a model to ask Scout to rewrite or analyze what you selected.'};
      }else {
        result=await assistantModelReply({model,history,scope,sources:[],request,selection:target});
      }
      request.signal.throwIfAborted();
      const latest=assistantConversation(id);
      if(!latest)return;
      let reply=result.text;
      if(result.selectionEdit){
        if(!assistantActionsEnabled())throw Error('Enable workspace actions in Settings to edit the selection.');
        if(activeEditor!==contextEditor || assistantReadingMode()!=='selection')
          throw Error('The editor or context changed. Select the content again and retry.');
        const {replacement}=result.selectionEdit;
        if(target.kind==='cells' ? !Array.isArray(replacement) || replacement.length!==target.rows.length ||
          replacement.some((row,i)=>!Array.isArray(row) || row.length!==target.rows[i].length ||
            row.some(cell=>typeof cell!=='string' || cell.length>2000)) :
          typeof replacement!=='string' || !replacement.length || replacement.length>12000)
          throw Error('The replacement did not match the selected content.');
        request.committing=true;
        syncAssistantConversation();
        await contextEditor.applyScoutSelection(target,replacement);
        committed=true;
        reply='Updated and saved the selection in “'+scope.label+'”.';
      }
      if(!writeAssistantMessage(assistantConversation(id) || latest,'assistant',reply))throw Error('Could not save the reply.');
      if(assistantThreadId===id)$('assistant-status').textContent='';
      return;
    }
    let localActions;
    try{localActions=assistantLocalActions(prompt);}catch(error){if(model==='local')throw error;}
    if(localActions)artifactType=null;
    if(!actionsEnabled && (localActions || artifactType))throw Error('Enable workspace actions in Settings to make this change.');
    let chartSource;
    if (!sampleFinancialDashboard && ['Slide','Chart'].includes(artifactType) && !attached.length &&
        scope?.item?.type==='Sheet' && contextEditor?.readChartWorksheet) {
      if(assistantThreadId===id)$('assistant-status').textContent='Reading worksheet…';
      const worksheet=prompt.match(/(?:tab|worksheet)\s+["“]([^"”]+)["”]/i)?.[1];
      const {matrix,tab}=await contextEditor.readChartWorksheet(request.signal,worksheet);
      const text=tab+'\n'+matrix.map(row=>row.join('\t')).join('\n').slice(0,12000);
      chartSource={file:scope.item,name:scope.item.name,text,matrix,tab};
      scope={...scope,text:[scope.parent ? scope.text : '',text].filter(Boolean).join('\n')};
    } else if (!sampleFinancialDashboard && scope?.item && contextEditor?.requestContext) {
      await contextEditor.requestContext();
      if (contextEditor === activeEditor) scope = assistantScope(selectedScope,readingMode);
    }
    let sources=attached;
    if(chartSource)sources=[chartSource];
    else if(!sampleFinancialDashboard && (artifactType || model!=='local'))sources=await assistantSources(prompt,scope,attached);
    request.signal.throwIfAborted();
    let reply, draft, artifact, actions=localActions;
    if (model !== 'local' && !localActions && !sampleFinancialDashboard) {
      const result=await assistantModelReply({model,artifactType,history,scope,sources,request});
      reply=result.text;draft=result.draft;actions=result.actions;artifactType=draft?(result.artifactType || artifactType):null;
    }
    request.signal.throwIfAborted();
    if(!assistantConversation(id))return;
    if((actions || artifactType) && !assistantActionsEnabled())throw Error('Workspace actions are turned off in Settings.');
    if(actions) {
      const attachMeetingRooms=location.protocol!=='file:' && actions.some(action=>action.action==='schedule_meeting');
      if(attachMeetingRooms)await loadSynchronousMeetingOrigin(request.signal);
      request.signal.throwIfAborted();
      if(!assistantConversation(id))return;
      if(!assistantActionsEnabled())throw Error('Workspace actions are turned off in Settings.');
      const previous=conversation?.content.findLast(m=>m.role==='assistant' && m.links?.some(l=>!l.record));
      const last=previous?.links.filter(l=>!l.record).at(-1)?.id;
      const plan=prepareAssistantActions(actions,scope || (project ? {parent:project.id} : null),attached,last);
      if(attachMeetingRooms){
        const beforeFiles=files,beforeRecords=workspaceRecords;
        for(const record of plan.records)if(record.type==='meeting'){
          record.url=newMeetingLink();
          await reserveScheduledRoom(record,request.signal);
        }
        request.signal.throwIfAborted();
        if(!assistantActionsEnabled())throw Error('Workspace actions are turned off in Settings.');
        if(files!==beforeFiles || workspaceRecords!==beforeRecords)throw Error('The workspace changed while preparing the meeting. Try again.');
      }
      request.committing=true;
      commitAssistantActions(plan,assistantConversation(id));
      committed=true;
      if(window.betaAccount)await betaFlush();
      if(assistantThreadId===id){
        $('assistant-status').textContent='';
        const target=files.find(file=>file.id===plan.openFile && !file.trash);
        if(target)openWorkspaceFile(target);
        else if(plan.openFile===null)navigate('Home');
      }
      return;
    }
    if(artifactType) {
      request.committing=true;syncAssistantConversation();
      request.artifactId=crypto.randomUUID();
      if(assistantThreadId===id)$('assistant-status').textContent=artifactType==='Slide'?'Building presentation…':'Creating file…';
      artifact=await assistantBuildArtifact(artifactType,prompt,sources,parent,draft,request.artifactId,sampleFinancialDashboard);
      reply='Created '+artifact.name+(sampleFinancialDashboard ? ' with 12 months of sample financial data and editable charts.' : '.');
    } else if(model==='local') reply=localAssistantReply(prompt,scope,attachments,conversation);
    const latest = assistantConversation(id);
    if (latest && !writeAssistantMessage(latest,'assistant',reply,{links:artifact?[{id:artifact.id,name:artifact.name}]:[]})) throw Error('Could not save the reply.');
    if (assistantThreadId === id) $('assistant-status').textContent = '';
  } catch (error) {
    delete request.nextPrompt;
    const internal=internalScoutError(error);
    const message=scoutErrorMessage(error);
    const savedArtifact=request.artifactId && files.find(f=>f.id===request.artifactId);
    if(savedArtifact){
      const latest=assistantConversation(id);
      if(latest && !latest.content.some(m=>m.links?.some(l=>l.id===savedArtifact.id))){
        writeAssistantMessage(latest,'assistant','Created '+savedArtifact.name+'.',{links:[{id:savedArtifact.id,name:savedArtifact.name}]});
      }
      if(assistantThreadId===id)$('assistant-status').textContent=internal?'The file was created.':'The file was created. '+message;
      return;
    }
    if(committed){
      if(assistantThreadId===id)$('assistant-status').textContent=internal?'Changes are pending account sync.':'Changes are pending account sync. '+message;
      return;
    }
    if(request.signal.aborted){
      if(assistantThreadId===id)$('assistant-status').textContent=request.signal.reason?.name==='TimeoutError'?'The model request timed out.':'Stopped.';
      return;
    }
    if (assistantThreadId === id) {
      $('assistant-status').textContent = error.name === 'TimeoutError' ? 'The model request timed out.' : message;
      $('assistant-prompt').value ||= prompt;
      for (const source of attached) assistantAttachments.set(source.key,source);
      refreshAssistantContext();
    } else assistantDrafts.set(id,{prompt,attachments:attached.map(s=>[s.key,s])});
  } finally {
    assistantRequests.delete(id);
    syncAssistantConversation();
    if(request.nextPrompt && assistantThreadId===id && $('assistant-prompt').value.trim()===request.nextPrompt)
      sendAssistantMessage(request.nextPrompt);
  }
}

function renderAssistantContextTabs(project) {
  const strip=$('assistant-attachments');
  const tabs=[...assistantAttachments.values()].map(({key,name})=>({key,name,icon:'doc'}));
  if(project)tabs.unshift({key:project.id,name:project.name,icon:'project'});
  const signature=JSON.stringify(tabs);
  if(strip.dataset.signature===signature)return;
  strip.dataset.signature=signature;
  strip.hidden=!tabs.length;
  strip.replaceChildren(...tabs.map(({key,name,icon})=>{
    const tab=element('div','','assistant-context-tab');
    const label=element('span',name);
    label.title=name;
    const remove=button('',()=>{
      if(icon==='project')assistantProjects.set(assistantThreadId,'current');
      else assistantAttachments.delete(key);
      refreshAssistantContext();
      $('assistant-prompt').focus({preventScroll:true});
    },'assistant-context-remove');
    const description=(icon==='project'?'Clear project ':'Remove attachment ')+name;
    remove.setAttribute('aria-label',description);
    remove.title=description;
    remove.append(outlineIcon('close'));
    tab.append(outlineIcon(icon),label,remove);
    return tab;
  }));
}
function addAssistantAttachment(name, text, file, matrix, image) {
  const key=file?.id || 'upload:'+name;
  if (assistantAttachments.size >= 4 && !assistantAttachments.has(key)) {
    $('assistant-status').textContent = 'Attach up to four files per message.';
    return;
  }
  assistantAttachments.set(key,{key,name,text:text.slice(0,12000),file,matrix,image});
  if (text.length > 12000) $('assistant-status').textContent = 'Attached the first 12,000 characters of ' + name + '.';
  refreshAssistantContext();
}

function toggleAssistant(open) {
  $('assistant-panel').inert = !open;
  document.body.classList.add('assistant-motion');
  document.body.classList.toggle('assistant-open', open);
  $('assistant').setAttribute('aria-expanded', String(open));
  if (open) {
    syncAssistantConversation();
    refreshAssistantContext();
    if(assistantReadingMode()!=='selection' && assistantScope(undefined,undefined,false)?.item)
      activeEditor?.requestContext?.()?.catch(e=>{$('assistant-status').textContent=scoutErrorMessage(e);});
    $('assistant-prompt').focus({preventScroll:true});
  } else {
    $('assistant-form').querySelector('details[open]')?.removeAttribute('open');
    $('assistant-attach-dialog').close();
    showAssistantHistory(false);
    assistantRecognition?.stop();
    $('assistant').focus();
  }
}

function startAssistantDictation() {
  if (assistantRecognition) return assistantRecognition.stop();
  const Recognition = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!Recognition) {
    $('assistant-status').textContent = 'Voice dictation is unavailable in this browser.';
    return;
  }
  const recognition = new Recognition();
  assistantRecognition = recognition;
  recognition.lang = document.documentElement.lang || 'en';
  $('assistant-mic').setAttribute('aria-pressed', 'true');
  $('assistant-status').textContent = 'Listening…';
  const dictationThread = assistantThreadId;
  recognition.onresult = event => {
    if (dictationThread !== assistantThreadId) return;
    const prompt = $('assistant-prompt');
    prompt.value += (prompt.value.trim() ? ' ' : '') + event.results[0][0].transcript;
    prompt.focus();
    $('assistant-status').textContent = '';
  };
  recognition.onerror = event => { $('assistant-status').textContent = 'Dictation failed: ' + event.error; };
  recognition.onend = () => {
    assistantRecognition = undefined;
    $('assistant-mic').setAttribute('aria-pressed', 'false');
    if ($('assistant-status').textContent === 'Listening…') $('assistant-status').textContent = '';
  };
  try { recognition.start(); } catch {
    recognition.onend();
    $('assistant-status').textContent = 'Could not start dictation.';
  }
}

function initializeAssistant() {
  $('assistant-panel').addEventListener('keydown',event=>{
    if(event.key!=='Escape' || event.defaultPrevented)return;
    const menu=$('assistant-form').querySelector('details[open]');
    if($('assistant-attach-dialog').open){
      closeScoutPicker();
    }else if(menu){
      menu.open=false;
      menu.querySelector('summary').focus();
    }else if($('assistant-library').hidden)toggleAssistant(false);
    else return;
    event.preventDefault();
  });
  $('assistant-history-toggle').append(outlineIcon('sidebar'));
  $('assistant-history-toggle').onclick = () => showAssistantHistory($('assistant-library').hidden);
  $('assistant-library-new').prepend(outlineIcon('draft'));
  $('assistant-library-new').onclick = () => openAssistantThread(null);
  $('assistant-history-find').append(outlineIcon('find'));
  $('assistant-history-find').onclick = () => {
    const search=$('assistant-history-search');
    if ($('assistant-library').hidden) showAssistantHistory(true, false);
    search.hidden=!search.hidden;
    $('assistant-history-find').setAttribute('aria-expanded',String(!search.hidden));
    if (search.hidden) {search.value='';renderAssistantLinks();}
    else search.focus();
  };
  $('assistant-history-search').oninput = renderAssistantLinks;
  $('assistant-library').closest('.scout-sidebar').onkeydown = event => {
    if (event.key === 'Escape' && !$('assistant-library').hidden) {
      event.preventDefault();
      showAssistantHistory(false);
      $('assistant-history-toggle').focus();
    }
  };
  $('assistant-new').append(outlineIcon('plus'));
  $('assistant-new').onclick = () => openAssistantThread(null);
  $('assistant-tabs').onkeydown = event => {
    if (event.target.getAttribute('role') !== 'tab') return;
    const tabs = [...assistantOpenTabs];
    const index = tabs.indexOf(assistantThreadId);
    const next = {ArrowLeft:tabs[(index+tabs.length-1)%tabs.length],ArrowRight:tabs[(index+1)%tabs.length],Home:tabs[0],End:tabs.at(-1)}[event.key];
    if (event.key !== 'Delete' && !next) return;
    event.preventDefault();
    if (event.key === 'Delete') closeAssistantTab(assistantThreadId);
    else openAssistantThread(next,true);
  };
  $('assistant-close').append(outlineIcon('close'));
  $('assistant').append(outlineIcon('scout'));
  $('assistant-model-trigger').prepend(outlineIcon('scout'));
  $('assistant-effort-brand').prepend(outlineIcon('scout'));
  $('assistant-add-icon').append(outlineIcon('plus'));
  $('assistant-projects').prepend(outlineIcon('project'));
  $('assistant-document-context').prepend(outlineIcon('documentSearch'));
  $('assistant-mic').append(outlineIcon('microphone'));
  $('assistant-send').append(outlineIcon('send'));
  $('assistant-stop').append(outlineIcon('stop'));
  $('assistant-stop').onclick=()=>{const r=assistantRequests.get(assistantThreadId);if(r && !r.committing)r.abort();};
  $('assistant').onclick = () => toggleAssistant($('assistant-panel').inert);
  $('assistant-close').onclick = () => toggleAssistant(false);
  $('assistant-mic').onclick = startAssistantDictation;
  $('assistant-context-menu').onchange = event => {
    setWorkspacePreference('assistantContext',event.target.value);
  };
  $('assistant-context-menu').onclick = event => {
    if(event.target.name!=='assistant-reading-scope' || !event.detail)return;
    $('assistant-context-menu').open=false;
    $('assistant-document-context').focus();
  };
  $('assistant-model').onchange = () => {
    if ($('assistant-model').selectedOptions[0]?.dataset.settings !== undefined) {
      $('assistant-model-menu').open=false;
      applyWorkspacePreference('assistantModel');
      openWorkspaceSettings('assistant');
      return;
    }
    setWorkspacePreference('assistantModel',$('assistant-model').value);
    $('assistant-status').textContent = resolvedAssistantModel() === 'local' ? '' : 'Sending shares the selected context and conversation with the configured provider.';
  };
  document.addEventListener('click',event=>{
    const openMenu=$('assistant-form').querySelector('details[open]');
    if(openMenu && !openMenu.contains(event.target))openMenu.open=false;
  });
  document.addEventListener('pointerdown',event=>{
    const picker=$('assistant-attach-dialog');
    if(picker.open && !picker.contains(event.target))picker.close();
  });
  $('assistant-form').onsubmit = event => {
    event.preventDefault();
    sendAssistantMessage($('assistant-prompt').value);
  };
  $('assistant-prompt').onkeydown = event => {
    if (event.key === 'Enter' && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      sendAssistantMessage($('assistant-prompt').value);
    }
  };
  $('assistant-file').onchange = async event => {
    const uploadThread = assistantThreadId;
    for (const file of [...event.target.files].slice(0, 4)) {
      const ext=file.name.split('.').pop().toLowerCase();
      const type=({docx:'Doc',odt:'Doc',pptx:'Slide',odp:'Slide',xlsx:'Sheet',ods:'Sheet'})[ext];
      if (file.size > (type ? 16*1024*1024 : 256*1024) || !type && !['txt','md','csv','tsv','json','log'].includes(ext)) {
        $('assistant-status').textContent = 'Choose an Office file up to 16 MB or a text file up to 256 KB.';
        continue;
      }
      try {
        let text,matrix;
        if(type==='Sheet') {
          const lib=await chartLibrary('workbook'),book=lib.read(await file.arrayBuffer(),{type:'array',sheetRows:10002});
          matrix=lib.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1,defval:'',blankrows:false});
          chartDataset(matrix);
          text=matrix.map(row=>row.join('\t')).join('\n');
        } else if(type) text=(await officeContext(file,type)).officeExcerpt;
        else text=await file.text();
        if (assistantThreadId !== uploadThread) break;
        if(!matrix && ext==='csv')matrix=parseCSV(text);
        if(!matrix && ext==='tsv')matrix=text.trim().split(/\r?\n/).map(row=>row.split('\t'));
        addAssistantAttachment(file.name,text,undefined,matrix);
      }
      catch { $('assistant-status').textContent = 'Could not read ' + file.name + '.'; }
    }
    event.target.value = '';
  };
  initializeAssistantAttachments();
  loadAssistantModels();
}

function openScoutPicker(title, content, triggerId='assistant-add-icon') {
  const dialog=$('assistant-attach-dialog');
  $(triggerId).closest('details').open=false;
  dialog.dataset.trigger=triggerId;
  $('assistant-attach-title').textContent = title;
  $('assistant-files').replaceChildren(...content);
  dialog.show();
  $('assistant-files').querySelector('input, textarea, button')?.focus({preventScroll:true});
}
function closeScoutPicker() {
  const dialog=$('assistant-attach-dialog');
  dialog.close();
  $(dialog.dataset.trigger).focus({preventScroll:true});
}
function chooseScoutProject(choice) {
  const tab=assistantThreadId;
  if(choice!==':new'){
    assistantProjects.set(tab,choice);
    refreshAssistantContext();
    $('assistant-project-menu').open=false;
    $('assistant-projects').focus();
    return;
  }
  const form=element('form');
  const name=field('Project name','input','',form);
  name.required=true;
  form.append(element('button','Create project'));
  form.onsubmit=event=>{
    event.preventDefault();
    const title=name.value.trim();
    if(!title)return name.focus();
    const project={...create('Project',title),parent:null};
    if(!save([...files,project]))return;
    assistantProjects.set(tab,project.id);
    refreshAssistantContext();
    closeScoutPicker();
  };
  openScoutPicker('New project',[form],'assistant-projects');
}

async function assistantMediaPreview(file) {
  if (file.size > 64*1024*1024) throw Error('Choose an image or video smaller than 64 MB.');
  const isVideo = file.type.startsWith('video/');
  if (!isVideo && !/^image\/(png|jpeg|webp|gif)$/.test(file.type)) throw Error('Choose a PNG, JPEG, WebP, GIF, or video file.');
  const media = isVideo ? document.createElement('video') : new Image();
  const url = URL.createObjectURL(file);
  try {
    await new Promise((resolve,reject)=>{
      const timer = setTimeout(()=>reject(Error('Timed out reading '+file.name+'.')),8000);
      const complete = callback => () => {clearTimeout(timer);callback();};
      media.onerror = complete(()=>reject(Error('Could not read '+file.name+'.')));
      media[isVideo?'onloadeddata':'onload'] = complete(resolve);
      media.src = url;
    });
    const width = isVideo ? media.videoWidth : media.naturalWidth;
    const height = isVideo ? media.videoHeight : media.naturalHeight;
    const canvas = document.createElement('canvas');
    const scale = Math.min(1,640/Math.max(width,height));
    canvas.width = Math.max(1,Math.round(width*scale));
    canvas.height = Math.max(1,Math.round(height*scale));
    const ctx = canvas.getContext('2d',{alpha:false});
    ctx.drawImage(media,0,0,canvas.width,canvas.height);
    for (const quality of [.8,.6,.4,.25]) {
      const image = canvas.toDataURL('image/jpeg',quality);
      if (image.length <= 65000) return image;
    }
    throw Error('Choose a smaller or simpler image.');
  } finally {
    media.removeAttribute('src');
    if (isVideo) media.load();
    URL.revokeObjectURL(url);
  }
}

function initializeAssistantAttachments() {
  const dialog = $('assistant-attach-dialog');
  dialog.querySelector('header button').onclick=closeScoutPicker;
  dialog.addEventListener('focusout',event=>{
    if(dialog.open && event.relatedTarget && !dialog.contains(event.relatedTarget))dialog.close();
  });
  const finish = () => { dialog.close(); $('assistant-prompt').focus(); };
  const commands = [
    ['assistant-attach','folder',()=>{
      const upload = button('Upload from device…',()=>{
        dialog.close();
        $('assistant-file').click();
      },'record-row');
      const entries = files.filter(file=>!file.trash && !file.assistantChat).map(file=>
        button(file.name+' · '+file.type,()=>{
          addAssistantAttachment(file.name,assistantFileText(file),file);
          finish();
        },'record-row'));
      openScoutPicker('Files and folders',[upload,...entries]);
    }],
    ['assistant-add-media','picture',()=>{
      $('assistant-add').open = false;
      $('assistant-media').click();
    }],
    ['assistant-add-reference','link',()=>{
      const form = element('form');
      const reference = field('Link or reference text','textarea','',form);
      reference.maxLength = 12000;
      reference.required = true;
      const add = element('button','Add reference','primary');
      add.type = 'submit';
      form.append(add);
      form.onsubmit = event=>{
        event.preventDefault();
        const text = reference.value.trim();
        if(!text)return;
        addAssistantAttachment(text.split('\n')[0].slice(0,80),text);
        finish();
      };
      openScoutPicker('References',[form]);
    }],
    ['assistant-add-plugin','plug',()=>{
      const installed = pluginApps.filter(app=>addedPlugins.has(app.name)).map(app=>
        button(app.name,()=>{
          addAssistantAttachment(app.name,app.name+' · '+app.description);
          finish();
        },'record-row'));
      const browse = button('Browse plugins',()=>{dialog.close();navigate('Plugins');},'record-row');
      openScoutPicker('Plugins',installed.length ? [...installed,browse] : [element('p','No plugins added yet.'),browse]);
    }]
  ];
  for (const [id,icon,handler] of commands) {
    $(id).prepend(outlineIcon(icon));
    $(id).onclick = handler;
  }
  $('assistant-media').onchange = async event=>{
    const tab = assistantThreadId;
    const selected = [...event.target.files].slice(0,4);
    event.target.value = '';
    for (const file of selected) {
      try {
        const image = await assistantMediaPreview(file);
        if(tab!==assistantThreadId)break;
        const caption = file.type.startsWith('video/') ? 'Preview frame from '+file.name : 'Image: '+file.name;
        addAssistantAttachment(file.name,caption,undefined,undefined,image);
      } catch (error) {
        if(tab===assistantThreadId)$('assistant-status').textContent = error.message;
      }
    }
  };
}
