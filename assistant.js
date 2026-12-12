let assistantAttachments = new Map();
const assistantUploadQueues = new WeakMap();
const scoutWorkspaceDragType = 'application/x-synchronous-workspace-file';
let scoutDraggedFile;
let assistantThreadId = crypto.randomUUID();
const assistantOpenTabs = new Set([assistantThreadId]);
const assistantNewTabs = new Set([assistantThreadId]);
const assistantRequests = new Map();
const assistantDrafts = new Map();
const assistantProjects = new Map();
const assistantDraftParents = new Map();
const assistantContextLimit = 36000;
const scoutOfficeUploads={docx:'Doc',odt:'Doc',pptx:'Slide',odp:'Slide',xlsx:'Sheet',ods:'Sheet'};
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
  renderAssistantContextTabs(project,mode,detail);
}

function assistantConversation(id = assistantThreadId) {
  return files.find(file => file.id === id && file.assistantChat && !file.trash);
}

const collapsedAssistantHistorySections = new Set();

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
  const priorOpen = new Map([...list.querySelectorAll('details[data-container]')].map(node=>[node.dataset.container,node.open]));
  const sections = [];
  function section(title) {
    const disclosure = element('details','','scout-history-section');
    disclosure.open = Boolean(query) || !collapsedAssistantHistorySections.has(title);
    const summary = element('summary',title);
    const group = element('div');
    if (!query) disclosure.addEventListener('toggle', () => {
      if (disclosure.open) collapsedAssistantHistorySections.delete(title);
      else collapsedAssistantHistorySections.add(title);
    });
    disclosure.append(summary,group);
    sections.push(disclosure);
    return group;
  }
  let allChatsSection;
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
      allChatsSection.open = true;
      allChatsSection.querySelector('summary').focus();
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
    allChatsSection = chats.parentElement;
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
  if (!active) {
    $('assistant-chat').removeAttribute('aria-labelledby');
    return;
  }
  $('assistant-chat').setAttribute('aria-labelledby',active.id);
  if (focusedTab) active.focus({preventScroll:true});
  const group = active.closest('.assistant-tab');
  if (group.offsetLeft < bar.scrollLeft) bar.scrollLeft = group.offsetLeft;
  if (group.offsetLeft + group.offsetWidth > bar.scrollLeft + bar.clientWidth)
    bar.scrollLeft = group.offsetLeft + group.offsetWidth - bar.clientWidth;
}

async function closeAssistantTab(id) {
  const draft = id === assistantThreadId ? {prompt:$('assistant-prompt').value,attachments:assistantAttachments} : assistantDrafts.get(id);
  if (assistantNewTabs.has(id) && (draft?.prompt.trim() || draft?.attachments.size || assistantUploadQueues.has(draft?.attachments)) &&
      !await workspaceConfirm('Discard this unsent chat?', 'Discard')) return;
  if (!assistantOpenTabs.has(id)) return;
  const tabs = [...assistantOpenTabs];
  const replacement = tabs[tabs.indexOf(id)+1] || tabs[tabs.indexOf(id)-1];
  assistantOpenTabs.delete(id);
  if (!assistantOpenTabs.size) {
    toggleAssistant(false);
    renderAssistantTabs();
  }
  else if (id === assistantThreadId) openAssistantThread(replacement, true);
  else renderAssistantTabs();
  if (assistantNewTabs.delete(id)) {
    assistantDrafts.delete(id);
    assistantDraftParents.delete(id);
    if (id === assistantThreadId) {
      $('assistant-prompt').value = '';
      assistantAttachments=new Map();
    }
  }
}

function appendScoutText(paragraph,text) {
  let offset=0;
  // Build DOM nodes so markup from a reply can never become executable HTML.
  for(const match of text.matchAll(/^```[^\n]*\n([\s\S]*?)^```[ \t]*$|`([^`\n]+)`|\*\*(?=\S)([^\n]+?)\*\*/gm)){
    paragraph.append(text.slice(offset,match.index));
    paragraph.append(element(match[3]===undefined?'code':'strong',match[1] ?? match[2] ?? match[3]));
    offset=match.index+match[0].length;
  }
  paragraph.append(text.slice(offset));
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
      if (role === 'user') entry.setAttribute('aria-label','You');
      else entry.append(element('strong','Scout'));
      const paragraph=element('p','');
      const body=typeof message.text==='string'?message.text:'';
      let offset=0;
      for(const [index,cite] of (Array.isArray(message.webCitations)?message.webCitations:[]).entries()){
        if(!cite || typeof cite.url!=='string' || !/^https?:\/\//i.test(cite.url))continue;
        const end=Number.isInteger(cite.after)?Math.min(body.length,Math.max(offset,cite.after)):body.length;
        const before=Number.isInteger(cite.before) && cite.before>=offset && cite.before<=end?cite.before:end;
        if(role==='assistant')appendScoutText(paragraph,body.slice(offset,before));
        else paragraph.append(body.slice(offset,before));
        const link=element('a','['+(index+1)+']','scout-web-citation');
        link.href=cite.url;link.target='_blank';link.rel='noopener noreferrer';
        link.title=cite.title || cite.url;link.setAttribute('aria-label','Source '+(index+1)+': '+link.title);
        paragraph.append(link);
        offset=end;
      }
      if(role==='assistant')appendScoutText(paragraph,body.slice(offset));
      else paragraph.append(body.slice(offset));
      entry.append(paragraph);
      if(/^[0-9a-f-]{36}$/.test(message.sharedFileId)){
        const url=new URL(location.pathname,location.origin);url.searchParams.set('sharedFile',message.sharedFileId);
        const link=element('a','Open restricted link','assistant-file-link');link.href=url.href;entry.append(link);
      }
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
            openWorkspaceFile(current);
          },'assistant-file-link');
          const icon=link.record ? (target.type==='meeting'?'video':target.type==='event'?'calendar':'draft') : types[target.type]?.[0];
          if(icon)open.prepend(workspaceAppIcon(icon));
          entry.append(open);
          if(target.type==='draft' && ['gmail','outlook'].includes(link.mailbox)){
            entry.append(button('Review in '+cloudApps[link.mailbox],()=>{
              composeCloudMail(link.mailbox,{to:target.recipient,subject:target.title,body:target.body},render);
            },'assistant-file-link'));
          }
        }
      }
      if(detail.length) entry.append(element('small',detail.join(' · '),'assistant-message-source'));
      return entry;
    }));
    history.scrollTop = history.scrollHeight;
  }
  const busy=assistantRequests.has(assistantThreadId);
  renderAssistantProgress(history,assistantRequests.get(assistantThreadId));
  $('assistant-send').disabled=busy || assistantUploadQueues.has(assistantAttachments);
  $('assistant-send').hidden=busy;
  $('assistant-stop').hidden=!busy;
  $('assistant-stop').disabled=busy && assistantRequests.get(assistantThreadId).committing===true;
}

function isScoutResumePrompt(text) {
  const words=String(text ?? '').toLowerCase().trim().replace(/[.!?]+$/,'').replace(/\s+/g,' ');
  return /^(?:please )?(?:try again|continue|continue where you left off|retry|redo)$/.test(words) ||
    /^(?:please )?(?:finish|finsh|finh{1,3}|complete|retry|redo|continue|resume) (?:(?:the|my|this|that|previous|above|last) )*(?:task|request|prompt)(?: (?:above|again|from above))?$/.test(words) ||
    /^(?:please )?(?:finish|complete|continue) (?:it|that|what i asked(?: above)?)$/.test(words);
}

function unfinishedScoutMessage(messages) {
  return messages.slice(messages.findLastIndex(message=>message.role==='assistant')+1)
    .findLast(message=>message.role==='user' && !isScoutResumePrompt(message.text));
}

function renderAssistantProgress(history,request) {
  let line=history.querySelector('.assistant-progress');
  const text=request?.progress;
  if(!text){
    line?.remove();
    return;
  }
  if(line?.textContent===text)return;
  const follow=history.scrollHeight-history.scrollTop-history.clientHeight<40;
  if(!line){
    line=element('div','','assistant-progress');
    line.setAttribute('role','status');
    line.setAttribute('aria-atomic','true');
    history.append(line);
  }
  line.textContent=text;
  if(follow)history.scrollTop=history.scrollHeight;
}

function setAssistantProgress(request,text) {
  if(request.progress===text)return;
  request.progress=text;
  if(assistantRequests.get(assistantThreadId)===request)renderAssistantProgress($('assistant-thread'),request);
}

function openAssistantThread(id, focusTab = false, container = null) {
  workspaceNavigation.remember();
  if (id && !assistantNewTabs.has(id) && !assistantConversation(id)) return;
  if (id && assistantConversation(id)) libraryPreviews.recordOpen(id);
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
    assistantDrafts.set(assistantThreadId,{prompt:$('assistant-prompt').value,attachments:assistantAttachments});
    const draft = assistantDrafts.get(id);
    assistantThreadId = id;
    assistantRecognition?.abort();
    assistantAttachments = draft?.attachments || new Map();
    refreshAssistantContext();
    $('assistant-prompt').value = draft?.prompt || '';
    $('assistant-status').textContent = '';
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

function localAssistantReply(prompt, scope, attachments) {
  const message = prompt.toLowerCase().replace(/[.!?,'’…\s]+$/u,'');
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
    throw Error('Scout needs a connected model to answer. Check Settings → Assistant.');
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

function scoutPivotPlan(prompt, sources) {
  if(!/^(?:(?:please|can you|could you)\s+)*(?:build|create|make|generate|insert|add)\b/i.test(prompt) ||
      !/\bpivot\s*(?:table|chart)/i.test(prompt) || !/\bcharts?\b/i.test(prompt))return;
  if(sources.length!==1 || !sources[0].matrix)
    throw Error('Attach one CSV or worksheet with a header row for the pivot charts.');
  const matrix=sources[0].matrix,headers=matrix[0]?.map(v=>String(v).trim());
  if(!headers?.length || headers.some(h=>!h) || new Set(headers.map(h=>h.toLowerCase())).size!==headers.length ||
      matrix.length<2 || matrix.length>10001 || headers.length>128 || matrix.some(row=>row.length!==headers.length))
    throw Error('Use a rectangular table with unique headers, up to 128 columns and 10,000 data rows.');
  const field=s=>headers.findIndex(h=>h.toLowerCase()===s.trim().replace(/^["“]|["”]$/g,'').toLowerCase());
  const group=prompt.match(/\bgroup(?:ed)? by\s+(.+?)(?=\s+and\s+(?:sum|aggregate)|[,.;\n]|$)/i);
  const sum=prompt.match(/\bsum\s+(.+?)(?=[.;\n]|$)/i);
  const dimension=group?field(group[1]):0;
  const measures=sum?sum[1].split(/\s*,\s*|\s+and\s+/i).filter(Boolean).map(field):headers.map((_,i)=>i).filter(i=>i!==dimension);
  if(dimension<0 || !measures.length || measures.includes(-1) || measures.includes(dimension) || new Set(measures).size!==measures.length)
    throw Error('Name a grouping column and the columns to sum using their exact headers.');
  if(/\b(?:average|median|count|minimum|maximum)\b/i.test(prompt))throw Error('This pivot chart action supports sums. Specify the columns to sum.');
  let chartWords=prompt.replace(/\bcolumn[ -]+(?:and|with)[ -]+line(?:\s+combination)?\b/gi,'combination');
  // Match chart names in the request, keeping the source header and update clauses separate.
  const typeClause=chartWords.match(/\b(?:create|add|insert|include|make|build)\s+([^.;\n]*?)\bcharts?\b/gi)?.at(-1) || chartWords;
  const families={Column:'Column',Bar:'Bar',Line:'Line',Pie:'Pie',Area:'Area',Radar:'NetLine',Combination:'ColumnWithLine',Scatter:'ScatterSymbol',Bubble:'Bubble',Stock:'StockLowHighClose'};
  const all=/\b(?:all|every)\s+(?:chart\s+(?:types|families)|(?:pivot\s*)?charts)\b/i.test(chartWords);
  const types=Object.keys(families).filter(n=>all || new RegExp('\\b'+n+'\\b','i').test(typeClause));
  if(!types.length)throw Error('Specify a chart type, for example pie, column, scatter, or all chart types.');
  if(types.includes('Stock') && (measures.length!==3 || !['high','low','close'].every(k=>measures.includes(field(k)))))throw Error('For a high–low–close stock chart, select the three measures High, Low and Close.');
  if(types.includes('Bubble') && measures.length<2)throw Error('A bubble chart needs a height measure and a size measure.');
  if(types.includes('Combination') && measures.length<2)throw Error('A combination chart needs at least two measures.');
  const decimal=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
  const rows=matrix.slice(1).map((r,i)=>r.map((raw,c)=>{
    const value=String(raw??'').trim();
    if(measures.includes(c) && value!=='' && (!decimal.test(value) || !Number.isFinite(Number(value))))throw Error('Expected a number in '+headers[c]+' on row '+(i+2)+'.');
    return decimal.test(value) && Number.isFinite(Number(value)) && (measures.includes(c) || !/^[+-]?0\d/.test(value))?Number(value):String(raw??'');
  }));
  const match=prompt.match(/\b(?:change|update|set)\s+(?:the\s+)?first\s+(.+?)\s+from\s+([-+\d.e]+)\s+to\s+([-+\d]+(?:\.\d+)?)/i);
  let change;
  if(match){
    const column=field(match[1]),from=Number(match[2]),to=Number(match[3]);
    if(!measures.includes(column) || !Number.isFinite(to) || rows[0][column]!==from)throw Error('The requested starting value does not match the first row of the selected measure.');
    change={column,from,to};
  }else if(/\b(?:change|update|set)\b/i.test(prompt))throw Error('Specify the source edit as “change the first High from 125 to 175”, using your field and values.');
  return {headers,rows,dimension,measures,types:types.map(n=>[n,families[n]]),change,download:/\b(?:export|download)\b/i.test(prompt)};
}

function assistantArtifactType(prompt) {
  const command=prompt.match(/^(?:(?:please|(?:can|could|would) (?:you|u)|help me)\s+)*(?:create|make|build|generate|draft|turn|convert|combine|merge|transform|prepare|write|put together)\b(?:\s+me\b)?(.+)/i);
  if (!command) return null;
  const request=command[1].split(/\b(?:into|as)\s+(?:an?\s+)?/i).at(-1).split(/\b(?:from|based on|using)\b/i)[0];
  if(/^\s*(?:an? |some |new )*(?:tasks?|projects?|folders?|events?|meetings?|emails?)\b/i.test(request))return null;
  const match=request.match(/\b(presentations?|slide deck|deck|slides|powerpoints?|document|doc|brief|memo|note|report|dashboard|charts?|form|survey|questionnaire|spreadsheet|workbook|sheet)\b/i);
  if (!match) return null;
  const name=match[0].toLowerCase();
  if (/presentation|deck|slides|powerpoint/.test(name)) return 'Slide';
  if (name==='report' && assistantGuestMode) return 'Doc';
  if (/report|dashboard|chart/.test(name)) return 'Chart';
  if (/form|survey|questionnaire/.test(name)) return 'Form';
  if (/spreadsheet|workbook|sheet/.test(name)) return 'Sheet';
  return name==='note'?'Note':'Doc';
}
function assistantSourceActivity(sources) {
  const files=sources.filter(source=>!source.plugin);
  const plugins=sources.filter(source=>source.plugin).map(source=>source.name);
  const fileLabel=files.length>2 ? files[0].name+' and '+(files.length-1)+' more files' :
    files.map(source=>source.name).join(' and ');
  if(!plugins.length)return files.length ? 'Reading '+fileLabel : '';
  const references=plugins.join(', ')+(plugins.length===1?' reference':' references');
  return 'Using '+references+(files.length?' with '+fileLabel:'');
}

async function assistantSources(prompt,scope,attached,request) {
  const sources=[...attached];
  function include(file) {
    if (!sources.some(source=>source.file?.id===file.id)) sources.push({name:file.name,file});
  }
  if (scope && scope.mode!=='page' && !sources.length) {
    const matching=(scope.items || []).filter(f=>f.id!==scope.item?.id && !f.trash && !f.assistantChat && !isContainer(f) && prompt.toLowerCase().includes(f.name.toLowerCase()));
    for (const file of matching.slice(0,4)) include(file);
  }
  if (scope?.item && !sources.length) {include(scope.item);sources[0].liveEdits=Boolean(activeEditor?.dirty());}
  if(sources.length)setAssistantProgress(request,assistantSourceActivity(sources));
  for (const source of sources) {
    if(source.file && source.text==null)source.text=assistantFileText(source.file);
    if (!source.text && source.file?.officeBlob) {
      setAssistantProgress(request,'Reading '+source.name);
      const preview=await officeContext(await savedOfficeBlob(source.file),source.file.type);
      source.text=preview.officeExcerpt || '';
    }
    if(source.file?.type==='Sheet' && source.file.officeBlob && !source.liveEdits){
      const blob=await savedOfficeBlob(source.file);
      if(blob.size<=12*1024*1024){
        try{source.text=await scoutWorkbookExcerpt(blob);}
        catch(error){if(!source.text)throw error;}
      }
    }
  }
  return sources;
}
function assistantSampleFinancialReport() {
  const months=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const revenue=[84000,91000,95000,98000,104000,108000,106000,114000,121000,126000,132000,143000];
  const expenses=[69000,72000,75000,78000,80000,83000,85000,87000,91000,94000,97000,101000];
  let cash=92000,netAssets=190000;
  const matrix=[['Month','Revenue','Expenses','Operating profit','Revenue budget','Revenue forecast','Income tax','Net income',
    'Operating cash flow','Investing cash flow','Financing cash flow','Net cash movement','Closing cash','Total assets','Total liabilities','Total equity'],
    ...months.map((month,i)=>{
      const profit=revenue[i]-expenses[i],tax=Math.round(profit*.24),netIncome=profit-tax;
      const depreciation=2400,workingCapital=1700+i*100,capex=5200+(i%3)*1100;
      const operatingCash=netIncome+depreciation-workingCapital,investingCash=-capex,financingCash=-1800;
      const cashMovement=operatingCash+investingCash+financingCash;
      cash+=cashMovement;
      netAssets+=workingCapital+capex-depreciation;
      const assets=cash+netAssets,liabilities=112000-(i+1)*1800;
      return [month,revenue[i],expenses[i],profit,85000+i*5000,Math.round(revenue[i]*1.075),tax,netIncome,
        operatingCash,investingCash,financingCash,cashMovement,cash,assets,liabilities,assets-liabilities];
    })];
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
  for(const [name,metrics] of [
    ['Revenue forecast',['Revenue','Revenue budget','Revenue forecast']],
    ['Income statement',['Revenue','Expenses','Operating profit','Income tax','Net income']],
    ['Balance sheet',['Total assets','Total liabilities','Total equity','Closing cash']],
    ['Cash flow',['Operating cash flow','Investing cash flow','Financing cash flow','Net cash movement','Closing cash']]
  ]){
    const detail=newChartPage(name);
    for(const metric of metrics)detail.visuals.push({...newReportVisual(report,'line'),title:metric,x:'Month',y:metric,format:'USD'});
    report.pages.push(detail);
  }
  return report;
}

function scoutReportWorkbook(report) {
  const worksheets=[],names=new Set(),measures=new Set(chartMeasures(report));
  function addSheet(name,columns,sourceRows) {
    const base=name.replace(/[\[\]:*?\/\\]/g,' ').trim().slice(0,31) || 'Sheet';
    let tab=base,suffix=2;
    while(names.has(tab.toLowerCase())){
      const ending=' '+suffix++;
      tab=base.slice(0,31-ending.length)+ending;
    }
    names.add(tab.toLowerCase());
    const indices=columns.map(name=>report.columns.indexOf(name));
    const rows=[columns,...sourceRows.map(row=>indices.map((index,i)=>{
      const value=row[index] ?? '';
      const number=measures.has(columns[i]) ? chartNumber(value) : null;
      return number===null ? String(value) : String(number);
    }))];
    const literalCells={};
    rows.forEach((row,r)=>row.forEach((value,c)=>{
      if(r===0 || !measures.has(columns[c]) || value.startsWith('='))literalCells[columnName(c)+(r+1)]=value;
    }));
    worksheets.push({name:tab,rows,literalCells});
  }
  addSheet('Source data',report.columns,report.rows);
  for(const page of report.pages){
    const fields=new Set(page.visuals.flatMap(visual=>[visual.x,visual.y,visual.series,visual.secondary]));
    const columns=report.columns.filter(name=>fields.has(name));
    addSheet(page.name,columns.length ? columns : report.columns,chartFilteredRows(report,page));
  }
  return {worksheets};
}

// Build a reconciled project from a named or attached table. Its generated files share one save.
async function scoutDataProject(prompt,source,parent,thread,request){
  if(!assistantActionsEnabled())throw Error('Enable workspace actions to build the project.');
  const priorSource=source.file,sourceName=source.name;
  const named=prompt.match(/\bproject(?:\s+(?:called|named))?\s+["“]([^"”]+)["”]/i);
  const title=(named?.[1] || sourceName.replace(/\.csv$/i,'')+' review').trim();
  const parentId=parent || null;
  const prior=files.find(f=>!f.trash && f.type==='Project' && f.parent===parentId && f.name===title);
  if(prior && (!prior.scoutData || prior.scoutData.source!==(priorSource?.id || sourceName)))throw Error('Choose a new project name so existing work is preserved.');
  let matrix=source.matrix,tab;
  if(!matrix && priorSource?.type==='Sheet'){
    if(activeEditor?.readFile?.()?.id===priorSource.id && activeEditor.dirty())throw Error('Save the source worksheet before building the project.');
    const workbook=await chartWorkbook(priorSource);
    tab=prompt.match(/(?:worksheet|tab)\s+["“]([^"”]+)["”]/i)?.[1] || prior?.scoutData.tab || workbook.names[0];
    if(!workbook.names.includes(tab))throw Error('The requested source tab is unavailable.');
    matrix=workbook.read(tab);
  }
  if(!matrix?.length)throw Error('Attach a CSV or a saved worksheet with headings and data.');
  const {columns,rows}=chartDataset(matrix);
  const lower=prompt.toLowerCase(),quoted=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
  const group=columns.slice().sort((a,b)=>b.length-a.length).find(c=>new RegExp('\\bby\\s+["“]?'+quoted(c)+'(?=["”,.\\s]|$)','i').test(prompt)) || prior?.scoutData.group || columns.find((_,i)=>rows.some(r=>r[i] && chartNumber(r[i])===null));
  const candidates=columns.filter((c,i)=>c!==group && rows.some(r=>chartNumber(r[i])!==null));
  const metric=candidates.slice().sort((a,b)=>b.length-a.length).find(c=>lower.includes(c.toLowerCase())) || prior?.scoutData.metric || candidates[0];
  if(!columns.includes(group) || !columns.includes(metric))throw Error('Choose a category and numeric measure from the source. For example, ask for total Units by Station.');
  const g=columns.indexOf(group),m=columns.indexOf(metric),totals=new Map(),exceptions=[],accepted=[];
  for(const [i,row] of rows.entries()){
    const key=row[g].trim(),amount=chartNumber(row[m]);
    if(!key || amount===null){exceptions.push([i+1,row[g],row[m],!key?'Missing '+group:'Invalid '+metric]);continue;}
    const normalized=row.slice();normalized[g]=key;normalized[m]=amount;accepted.push(normalized);
    const entry=totals.get(key) || {amount:0,count:0};entry.amount+=amount;entry.count++;totals.set(key,entry);
  }
  if(!accepted.length)throw Error('No rows have both a category and a numeric measure.');
  const breakdown=[...totals].map(([key,v])=>[key,v.amount,v.count]).sort((a,b)=>b[1]-a[1]);
  const total=breakdown.reduce((sum,r)=>sum+r[1],0),fmt=n=>new Intl.NumberFormat(undefined,{maximumFractionDigits:4}).format(n);
  const summary=fmt(total)+' total '+metric+' from '+fmt(accepted.length)+' of '+fmt(rows.length)+' nonblank records. '+fmt(exceptions.length)+' need review.';
  const evidence=[[group,metric,'Records'],...breakdown],examples=breakdown.slice(0,8);
  const project=prior || {...create('Project',title),parent:parentId};
  const fingerprint=await queryRowsHash([columns,...rows,...[[group,metric]]]);
  const previous=prior?.scoutData,outputs=[];
  const linkReply=message=>{
    const links=[project,...outputs].map(({id,name})=>({id,name}));
    if(!writeAssistantMessage(assistantConversation(thread),'assistant',message,{links}))throw Error('The project was saved. Reopen it from Projects.');
  };
  if(previous){
    for(const item of previous.outputs){
      const f=files.find(v=>v.id===item.id && !v.trash && v.parent===project.id);
      if(!f || f.updated!==item.updated || (activeEditor?.readFile?.()?.id===f.id && activeEditor.dirty()))throw Error('A project output has manual edits or was moved. Use a new project name to preserve those changes.');
      outputs.push(f);
    }
    if(previous.fingerprint===fingerprint){linkReply('The saved project already matches this source. '+summary);return;}
  }
  function asset(index,type,name,content){
    const f=outputs[index] || {...create(type,name),parent:project.id};
    return outputs[index]={...f,content,updated:Date.now()};
  }
  const book=asset(0,'Sheet',title+' · Analysis',{worksheets:[
    {name:'Accepted',rows:[columns,...accepted]}, {name:'Summary',rows:evidence},
    {name:'Exceptions',rows:[['Source record',group,metric,'Reason'],...exceptions]}]});
  for(const sheet of book.content.worksheets){
    // Preserve identifiers and literal strings from CSV when building the native workbook.
    sheet.literalCells={};
    for(const [r,row] of sheet.rows.entries())for(const [c,value] of row.entries()){
      if(typeof value==='string' && (value.startsWith('=') || /^-?[0-9.]+$/.test(value)))sheet.literalCells[columnName(c)+(r+1)]=value;
    }
  }
  const report=Object.assign(newChartReport(),chartDataset([columns,...accepted]),{source:{name:book.name,sheetId:book.id,tab:'Accepted',stamp:String(book.updated)},refreshSeconds:60});
  report.pages[0].name='Overview';
  for(const [kind,aggregate,y,label] of [['kpi','Sum',metric,'Total '+metric],['column','Sum',metric,metric+' by '+group],['bar','Count','','Contributing records by '+group]]){
    report.pages[0].visuals.push({...newReportVisual(report,kind),x:group,y,aggregate,title:label});
  }
  asset(1,'Chart',title+' · Dashboard',report);
  const table=[evidence[0],...examples].map(r=>'<tr>'+r.map(v=>'<td>'+xml(String(v))+'</td>').join('')+'</tr>').join('');
  const doc=asset(2,'Doc',title+' · Findings',{chapterPages:true,html:'<h1>'+xml(title)+'</h1><p>'+xml(summary)+'</p><h2>Largest groups</h2><table>'+table+'</table><h1>Reconciliation</h1><p>'+xml(sourceName+(tab?' / '+tab:''))+'</p><p>'+xml('Accepted and exception records together account for all '+rows.length+' nonblank records. The Exceptions worksheet lists each rejected record and reason.')+'</p>'});
  doc.documentPageColor='000000';
  const style={background:'000000',color:'F5F5F5',accent:'BDBDBD',font:'Arial'};
  const chart={kind:'column',title:metric+' by '+group,matrix:[[group,metric],...examples.map(([k,v])=>[k,v])],colors:['#B2C8E0'],format:'Number'};
  asset(3,'Slide',title+' · Review',[[title,summary,'cover','',style],[chart.title,'','standard','',{...style,composition:[{kind:'chart',name:chart.title,x:38,y:38,w:880,h:450,chart}],speakerNotes:'Largest eight groups by '+metric}],
    ['Data quality',accepted.length+' accepted\n'+exceptions.length+' require review\nSource: '+sourceName,'standard','',style]]);
  request.signal.throwIfAborted();
  if(!assistantConversation(thread) || !assistantActionsEnabled())throw Error('The project request is no longer active.');
  if(priorSource && files.find(v=>v.id===priorSource.id)?.updated!==priorSource.updated)throw Error('The source changed during the build. Run the request again.');
  if(prior && files.find(f=>f.id===prior.id)?.updated!==prior.updated)throw Error('The project changed during the build. Run the request again.');
  const ids=new Set(outputs.map(f=>f.id)),updated={...project,updated:Date.now(),scoutData:{source:priorSource?.id || sourceName,tab,group,metric,fingerprint,outputs:outputs.map(({id,updated})=>({id,updated}))}};
  request.committing=true;
  if(!save([...files.filter(f=>f.id!==project.id && !ids.has(f.id)),updated,...outputs]))throw Error('The workspace could not save the project.');
  linkReply((prior?'Updated':'Built')+' the workbook, dashboard, findings and review deck. '+summary);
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
  const fileTargets=new Map();
  const included=new Map();
  let manifestLength=0;
  // A chat can refer back to its own file links even after its current page changes.
  const receipts=scope?.mode==='page' && !scope.parent && !selection
    ? (request.thread?.content || []).filter(m=>m.role==='assistant').flatMap(m=>(m.links || []).filter(l=>!l.record).map(l=>l.id)).reverse() : [];
  const records=new Map(files.filter(f=>!f.trash).map(f=>[f.id,f]));
  for (const f of [...sources.map(s=>s.file),!selection && scope?.item,...receipts.map(id=>records.get(id)),...visible]) {
    if(!f || included.has(f.id) || !records.has(f.id))continue;
    const row={id:f.id,type:f.type,name:f.name};
    manifestLength+=JSON.stringify(row).length+1;
    if(manifestLength>12000)break;
    included.set(f.id,row);
    if(scoutEditableOfficeFile(records.get(f.id)))fileTargets.set(f.id,records.get(f.id));
  }
  const allowActions=assistantActionsEnabled();
  const savedInstructions = savedAssistantInstructions();
  const manualEffort = currentAssistantEffort();
  const reasoningEffort = workspacePreference('assistantEffortAuto')==='true' ? undefined : manualEffort;
  const timeZone=Intl.DateTimeFormat().resolvedOptions().timeZone;
  let clockZones;
  let webResearch='';
  const appSources=new Map();
  for(const source of sources){
    const key=source.plugin && pluginAccountKeys.get(source.name);
    if(key && Object.hasOwn(cloudApps,key))appSources.set(key,source);
  }
  if(appSources.size){
    await refreshPluginAccounts();
    request.signal.throwIfAborted();
    for(const key of appSources.keys())if(!pluginAccounts[key]?.connected)appSources.delete(key);
  }
  async function query(allowRead,webQuery){
    const usedSources=[];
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
      if(item.text || source.image)usedSources.push(source);
    }
    const activity=(webQuery?'Searching the web':clockZones?'Checking the time':'') || assistantSourceActivity(usedSources) ||
      (selection ? 'Reviewing the selection' : '');
    setAssistantProgress(request,activity);
    const timeout=setTimeout(()=>request.abort(new DOMException('The model request timed out.','TimeoutError')),webQuery ? 55000 : reasoningEffort ? 95000 : 45000);
    const thinking=activity ? null : setTimeout(()=>setAssistantProgress(request,'Thinking'),220);
    try {
      const payload={timeZone,clockFollowup:true,clockZones,webQuery,webResearch:webResearch || undefined,...(webQuery ?
        {model,messages:[{role:'user',content:webQuery}],context:''} :
        {model,reasoningEffort,artifactType,allowActions,allowRead,allowFileEdit:!selection && fileTargets.size>0,selectionKind:selection?.kind,messages:[...history],context:JSON.stringify(context),connectedApps:[...appSources.keys()],
          images:sources.filter(source=>source.image).map(source=>source.image)})};
      let bytes=new Blob([JSON.stringify(payload)]).size;
      while(bytes>512000 && payload.messages.length>1){
        bytes-=new Blob([JSON.stringify(payload.messages.shift())]).size+1;
      }
      const response=await fetch(scoutEndpoint(),{method:'POST',headers:{'Content-Type':'application/json'},
        body:JSON.stringify(payload),
        signal:request.signal});
      const result=await response.json();
      if(!response.ok)throw Object.assign(Error(result.error || 'The model request failed.'),{status:response.status});
      if((result.actions || result.draft) && !allowActions && !artifactType)throw Error('Ask Scout directly to make this change.');
      return result;
    }finally{
      clearTimeout(thinking);
      clearTimeout(timeout);
      setAssistantProgress(request,'');
    }
  }
  const readIds=new Set(sources.filter(source=>source.file).map(source=>source.file.id));
  let result;
  for(let remaining=3;;){
    const canRead=remaining>0 && [...included.keys()].some(id=>!readIds.has(id));
    result=await query(canRead);
    if(result.appSearch){
      const {app,query:term}=result.appSearch;
      const source=appSources.get(app);
      if(!source || typeof term!=='string')throw Error('That app is outside the selected context.');
      setAssistantProgress(request,'Searching '+source.name);
      const {items}=await accountRequest(app,'list?'+new URLSearchParams({q:term}),undefined,request.signal);
      let matches;
      if(driveService(app))matches=items.slice(0,15).map(({name,folder,updated,web})=>({name,folder,updated,web}));
      else{
        matches=await Promise.all(items.slice(0,5).map(async item=>{
          const mail=await accountRequest(app,'message?id='+encodeURIComponent(item.id),undefined,request.signal);
          return {subject:mail.subject,from:mail.from,date:mail.date,body:plainMail(mail).slice(0,1800)};
        }));
      }
      request.signal.throwIfAborted();
      source.text=JSON.stringify({provider:source.name,query:term,matches});
      appSources.delete(app);
      continue;
    }
    if(result.clockZones && !clockZones){
      clockZones=result.clockZones;
      continue;
    }
    if(result.webQuery && !webResearch){
      const answer=await query(false,result.webQuery);
      request.signal.throwIfAborted();
      if(!result.continueTask && !artifactType && !selection)return answer;
      webResearch=answer.text+'\n'+answer.webCitations.map(cite=>cite.title+' '+cite.url).join('\n');
      request.webCitations=answer.webCitations.map(({url,title})=>({url,title}));
      continue;
    }
    if(result.fileEdit){
      const file=fileTargets.get(result.fileEdit.fileId);
      if(!allowActions || selection || !file || !result.fileEdit.edit)throw Error('Select an editable document or sheet in this conversation.');
      return {...result,fileEdit:{file,edit:result.fileEdit.edit}};
    }
    if(!result.readFiles)break;
    if(!canRead || result.readFiles.every(id=>readIds.has(id)))throw Error('Scout could not find more files to read in the selected context.');
    remaining--;
    for(const id of new Set(result.readFiles)){
      if(!included.has(id))throw Error('That file is outside the selected context.');
      const file=files.find(f=>f.id===id && !f.trash);
      if(!file)throw Error('A requested file is no longer available.');
      if(scope?.readRoot){
        const parent=files.find(f=>f.id===scope.readRoot && !f.trash);
        if(!parent || !fileTree(parent).some(f=>f.id===id))throw Error('A requested file moved outside the selected folder.');
      }
      if(!readIds.has(id)){
        const source=(await assistantSources('',null,[{name:file.name,file}],request))[0];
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
  try {
    if(value.trim() && workspaceStaticPreview && workspacePreference('assistantModel')===':auto' && resolvedAssistantModel()==='local'){
      await loadAssistantModels();
      if(assistantThreadId!==thread || $('assistant-panel').inert) return;
    }
    await runAssistantMessage(value);
  }
  catch(error){
    if(assistantThreadId===thread)$('assistant-status').textContent=scoutErrorMessage(error);
  }
}

async function runAssistantMessage(value) {
  if(assistantUploadQueues.has(assistantAttachments))return;
  const submittedPrompt = value.trim();
  const conversation=assistantConversation();
  const priorMessages=conversation?.content || [];
  const unfinished=isScoutResumePrompt(submittedPrompt) ? unfinishedScoutMessage(priorMessages) : null;
  const prompt=unfinished?.text || submittedPrompt;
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
  if(unfinished?.sources?.length && !attached.length){
    for(const source of unfinished.sources){
      const file=source.fileId && files.find(file=>file.id===source.fileId && !file.trash);
      if(source.reattach || (source.fileId && !file)){
        $('assistant-status').textContent='Reattach '+source.name+' before retrying.';
        return;
      }
      attached.push({...source,key:file?.id || 'upload:'+source.name,file,text:file ? assistantFileText(file) : source.text});
    }
  }
  if(useSelection && attached.length){
    $('assistant-status').textContent='Remove the attachments to work on the Office selection.';
    return;
  }
  const selectedScope=assistantProjects.get(assistantThreadId) || 'current';
  const model=resolvedAssistantModel();
  const sheetFollowup=/^(?:(?:please|(?:can|could|would) (?:you|u))\s+)*(?:build|create|make|put|convert|export|move|do|rebuild)\s+(?:it|that|this|(?:the |that |this )?(?:dashboard|report))\s+(?:in|on|as|to|into)\s+(?:(?:a|an|the|google|synchronous|new)\s+)*(?:sheets?|spreadsheet|workbook|excel)(?:\s+(?:with|w\/?)\s+(?:multi[- ]?page|(?:multiple|separate|different)\s+(?:pages|tabs|worksheets|sheets)))?(?:\s+(?:instead|please))?[.!?]*$/i.test(prompt);
  const receipt=sheetFollowup && !useSelection && !attached.length &&
    priorMessages.findLast(message=>message.role==='assistant' && message.links?.some(link=>!link.record));
  const priorReports=(receipt?.links || []).filter(link=>!link.record).map(link=>
    files.find(file=>file.id===link.id && file.type==='Chart' && !file.trash)).filter(Boolean);
  const priorReport=priorReports.length===1 ? priorReports[0] : null;
  if(!priorReport && !useSelection && !attached.length && scope && scope.mode!=='page' && /\b(it|them|that|those|attached|previous|same)\b/i.test(prompt)){
    const receipt=conversation?.content.at(-1);
    if(model==='local' && !scope.item && receipt?.role==='assistant' && !/\b(attached|previous|same)\b/i.test(prompt)){
      for(const link of (receipt.links || []).filter(l=>!l.record).slice(-4)){
        const file=scope?.items?.find(f=>f.id===link.id && !f.trash);
        if(file)attached.push({key:file.id,name:file.name,file,text:assistantFileText(file)});
      }
    }
    const previous=conversation?.content.findLast(m=>m.role==='user' && m.scopeId===selectedScope && m.sources?.length);
    for(const source of attached.length?[]:(previous?.sources || [])) {
      if(source.fileId) {
        const file=scope.items?.find(f=>f.id===source.fileId && !f.trash);
        if(file && model==='local')attached.push({key:file.id,name:file.name,file,text:assistantFileText(file)});
      } else if(!source.reattach) attached.push({key:'upload:'+source.name,name:source.name,text:source.text,matrix:source.matrix,fileType:source.fileType,plugin:source.plugin});
      else if(model==='local'){ $('assistant-status').textContent='Reattach '+source.name+' to use its full dataset again.';return; }
    }
  }
  const attachments = attached.map(source=>[source.name,source.text]);
  let artifactType = assistantArtifactType(prompt);
  const sampleFinancialDashboard = model==='local' && !useSelection && !attached.length &&
    /^(?:(?:please|(?:can|could|would) (?:you|u)|help me)\s+)*(?:build|create|make|generate)(?: me)? (?:an? )?(?:(?:entire|full|complete) )?(?:mock|sample|demo) (?:financial|finance) dash?b(?:oa|ao)rd\b/i.test(prompt.replace(/\s+/g,' '));
  if(sampleFinancialDashboard)artifactType='Chart';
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
  request.thread=thread;
  assistantRequests.set(id,request);
  if (!writeAssistantMessage(thread,'user',submittedPrompt,{scopeId:selectedScope,contextLabel:scope?.label || '',attachmentNames:attachments.map(([name])=>name),
    sources:attached.map(s=>s.file?{name:s.name,fileId:s.file.id}:s.image || s.matrix && JSON.stringify(s.matrix).length>24000?{name:s.name,reattach:true}:{name:s.name,text:s.text,matrix:s.matrix,fileType:s.fileType,plugin:s.plugin})})) {
    assistantRequests.delete(id);
    syncAssistantConversation();
    return;
  }
  assistantNewTabs.delete(id);
  assistantDraftParents.delete(id);
  const history=assistantConversation(id).content.slice(-80).map((message,index,messages)=>{
    let text=messageText(message);
    if(index<messages.length-1 && message.attachmentNames?.length)text+='\nAttached: '+message.attachmentNames.join(', ');
    return {role:message.role==='assistant'?'assistant':'user',content:text.slice(0,12000)};
  });
  if(unfinished)history.at(-1).content=prompt;
  $('assistant-prompt').value = '';
  assistantAttachments.clear();
  refreshAssistantContext();
  $('assistant-status').textContent = '';
  let committed=false;
  try {
    const actionsEnabled=assistantActionsEnabled();
    if(priorReport){
      if(!actionsEnabled)throw Error('Enable workspace actions in Settings to create a spreadsheet.');
      const source=priorReport,report=source.content;
      if(!report?.columns?.length || !report?.rows?.length)throw Error('This dashboard has no saved data to put in Sheets.');
      setAssistantProgress(request,'Building the spreadsheet');
      request.signal.throwIfAborted();
      request.committing=true;
      request.artifactId=crypto.randomUUID();
      syncAssistantConversation();
      const content=scoutReportWorkbook(report);
      const file={...create('Sheet',source.name+' Workbook',content),id:request.artifactId,parent};
      if(!save([...files,file]))throw Error('Could not save the spreadsheet.');
      committed=true;
      if(!writeAssistantMessage(assistantConversation(id),'assistant',
        'Created '+file.name+' with the source data and a worksheet for each dashboard page.',
        {links:[{id:file.id,name:file.name}]}))throw Error('The spreadsheet was saved. Open it from Sheets.');
      if(window.betaAccount)await betaFlush();
      return;
    }
    if(!useSelection && /\b(?:build|create|make|refresh|update|rebuild)\s+(?:(?!from\b|into\b|in\b|for\b|with\b)[\w-]+\s+){0,5}project\b/i.test(prompt)){
      const sources=(await assistantSources(prompt,scope,attached,request)).filter(s=>s.matrix || s.file?.type==='Sheet');
      if(sources.length>1)throw Error('Choose one source worksheet or CSV for the project.');
      if(sources.length){
        setAssistantProgress(request,'Building the project from '+sources[0].name);
        await scoutDataProject(prompt,sources[0],parent,id,request);
        if(assistantThreadId===id)$('assistant-status').textContent='';
        return;
      }
    }
    if(!useSelection && !attached.length && scoutFinanceIntent(prompt)){
      setAssistantProgress(request,'Building the financial project');
      await buildScoutFinanceProject(prompt,parent,id,request);
      if(assistantThreadId===id)$('assistant-status').textContent='';
      return;
    }
    const grant=scoutGrantCommand(prompt);
    const chartDeck=artifactType==='Slide' && /\bcharts?\b/i.test(prompt);
    if(chartDeck && !useSelection && contextEditor?.type==='Sheet' && scope?.item?.type==='Sheet' && !attached.length){
      if(!actionsEnabled)throw Error('Enable workspace actions in Settings to create a presentation.');
      const current=contextEditor.readFile();
      setAssistantProgress(request,'Reading charts in '+current.name);
      const source=contextEditor.dirty() || !current.officeBlob?await contextEditor.saveForInsertion():current;
      if(source.officeExtension==='xlsx'){
        const worksheet=prompt.match(/(?:tab|worksheet)\s+["“]([^"”]+)["”]/i)?.[1];
        const visuals=await workbookSlideCharts(await savedOfficeBlob(source),worksheet);
        if(visuals.length){
          setAssistantProgress(request,'Creating the slide deck');
          request.signal.throwIfAborted();
          if(!assistantConversation(id) || !assistantActionsEnabled())return;
          request.committing=true;request.artifactId=crypto.randomUUID();syncAssistantConversation();
          const name=source.name+' chart review', subtitle=visuals.length+' editable '+(visuals.length===1?'chart':'charts')+' from '+(worksheet || source.name);
          const record={...create('Slide',name,[[name,subtitle,'cover','',{background:'#000000',color:'#F3F3F3'}]]),id:request.artifactId,parent};
          const deck=await saveReportArtifact(record,undefined,visuals);
          committed=true;
          if(/\b(export|download)\b/i.test(prompt))downloadFile(deck.name+'.pptx',officeMime+nativeExport.Slide[2],await savedOfficeBlob(deck));
          const reply='Created “'+name+'” with a cover and '+visuals.length+' editable chart '+(visuals.length===1?'slide':'slides')+'.';
          if(!writeAssistantMessage(assistantConversation(id),'assistant',reply,{links:[{id:deck.id,name:deck.name}]}))throw Error('Could not save the reply.');
          if(assistantThreadId===id)$('assistant-status').textContent='';
          return;
        }
      }
    }
    const pivotPlan=!chartDeck && !useSelection && contextEditor?.type==='Sheet' && scoutPivotPlan(prompt,attached);
    if(pivotPlan){
      setAssistantProgress(request,'Building pivot charts');
      if(!actionsEnabled || !contextEditor.buildScoutPivot)throw Error('Enable workspace actions and open the workbook for editing to build pivot charts.');
      request.signal.throwIfAborted();
      request.committing=true;syncAssistantConversation();
      const {file,result}=await contextEditor.buildScoutPivot(pivotPlan);
      committed=true;
      const change=pivotPlan.change;
      const totals=change?' The '+pivotPlan.headers[change.column]+' total changed from '+result.before+' to '+result.after+'.':'';
      const reply='Built '+result.count+' pivot '+(result.count===1?'chart':'charts')+' in “'+file.name+'” and refreshed the PivotTable.'+totals+(pivotPlan.download?' Exported the XLSX workbook.':'');
      if(!writeAssistantMessage(assistantConversation(id),'assistant',reply,{links:[{id:file.id,name:file.name}]}))throw Error('Could not save the reply.');
      if(assistantThreadId===id)$('assistant-status').textContent='';
      return;
    }
    if(!useSelection && boardPackIntent(prompt)){
      await runScoutBoard({scope,attached,prompt,request,id,grant});
      return;
    }
    if(!useSelection && grant){
      await runScoutGrant(grant,scope,attached,request,id);
      return;
    }
    if(useSelection){
      if(!contextEditor?.readScoutSelection)throw Error('Open a supported Office editor and select the content you want Scout to work on.');
      setAssistantProgress(request,'Reading the selection');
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
      if(!writeAssistantMessage(assistantConversation(id) || latest,'assistant',reply,request.webCitations?{webCitations:request.webCitations}:{}))throw Error('Could not save the reply.');
      if(assistantThreadId===id)$('assistant-status').textContent='';
      return;
    }
    let localActions;
    try{
      if(model==='local' || !artifactType || /^\s*(?:(?:please|(?:can|could|would) (?:you|u))\s+)*(?:create|make|add)\s+(?:(?:me|a|an|new)\s+)*(?:blank|empty)\b/i.test(prompt)){
        localActions=assistantLocalActions(prompt);
        if(model!=='local' && localActions?.some(a=>a.action==='append_note') && !/\bto (?:the |a )?note\b/i.test(prompt))localActions=null;
      }
    }catch(error){if(model==='local')throw error;}
    if(localActions)artifactType=null;
    if(!actionsEnabled && (localActions || artifactType))throw Error('Enable workspace actions in Settings to make this change.');
    let chartSource;
    if (!sampleFinancialDashboard && ['Slide','Chart'].includes(artifactType) && !attached.length &&
        scope?.item?.type==='Sheet' && contextEditor?.readChartWorksheet) {
      setAssistantProgress(request,'Reading '+scope.item.name);
      const worksheet=prompt.match(/(?:tab|worksheet)\s+["“]([^"”]+)["”]/i)?.[1];
      const {matrix,tab}=await contextEditor.readChartWorksheet(request.signal,worksheet);
      const text=tab+'\n'+matrix.map(row=>row.join('\t')).join('\n').slice(0,12000);
      chartSource={file:scope.item,name:scope.item.name,text,matrix,tab};
      scope={...scope,text:[scope.parent ? scope.text : '',text].filter(Boolean).join('\n')};
    } else if (!sampleFinancialDashboard && scope?.item && contextEditor?.requestContext) {
      setAssistantProgress(request,'Reading '+scope.item.name);
      await contextEditor.requestContext();
      if (contextEditor === activeEditor) scope = assistantScope(selectedScope,readingMode);
    }
    let sources=attached;
    if(chartSource)sources=[chartSource];
    else if(!sampleFinancialDashboard && (artifactType || model!=='local')){
      sources=await assistantSources(prompt,scope,attached,request);
    }
    request.signal.throwIfAborted();
    let reply, draft, artifact, actions=localActions;
    if (model !== 'local' && !localActions && !sampleFinancialDashboard) {
      const result=await assistantModelReply({model,artifactType,history,scope,sources,request});
      if(result.fileEdit){
        const {file,edit}=result.fileEdit;
        request.signal.throwIfAborted();
        setAssistantProgress(request,'Editing '+file.name);
        const readRoot=attached.some(source=>source.file?.id===file.id)?null:scope?.readRoot;
        const updated=await scoutEditOfficeFile(file,edit,request,readRoot);
        committed=true;
        const latest=assistantConversation(id);
        if(!latest || !writeAssistantMessage(latest,'assistant','Updated “'+updated.name+'”.',{links:[{id:updated.id,name:updated.name}]}))
          throw Error('The file was saved, but the chat receipt could not be saved.');
        if(window.betaAccount)await betaFlush();
        return;
      }
      if(result.webCitations)request.webCitations=result.webCitations;
      reply=result.text;draft=result.draft;actions=result.actions;artifactType=draft?(result.artifactType || artifactType):null;
    }
    request.signal.throwIfAborted();
    if(!assistantConversation(id))return;
    if((actions || artifactType) && !assistantActionsEnabled())throw Error('Workspace actions are turned off in Settings.');
    if(actions) {
      const creation=actions.length===1 && ['write_file','create_file','create_note','create_folder','create_project'].includes(actions[0].action) ? actions[0] : null;
      setAssistantProgress(request,creation?'Creating '+creation.name:'Applying workspace changes');
      const attachMeetingRooms=workspaceHasServer && actions.some(action=>action.action==='schedule_meeting');
      if(attachMeetingRooms)await loadSynchronousMeetingOrigin(request.signal);
      request.signal.throwIfAborted();
      if(!assistantConversation(id))return;
      if(!assistantActionsEnabled())throw Error('Workspace actions are turned off in Settings.');
      const previous=conversation?.content.findLast(m=>m.role==='assistant' && m.links?.some(l=>!l.record));
      const last=previous?.links.filter(l=>!l.record).at(-1)?.id;
      const plan=prepareAssistantActions(actions,scope || (project ? {parent:project.id} : null),attached,last);
      const mailboxes=attached.filter(source=>source.plugin).map(source=>pluginAccountKeys.get(source.name))
        .filter(key=>['gmail','outlook'].includes(key) && pluginAccounts[key]?.connected);
      if(mailboxes.length===1){
        for(const link of plan.links){
          if(plan.records.some(record=>record.id===link.id && record.type==='draft'))link.mailbox=mailboxes[0];
        }
      }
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
      commitAssistantActions(plan,assistantConversation(id),request.webCitations);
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
      setAssistantProgress(request,sampleFinancialDashboard?'Building the financial dashboard':
        ({Doc:'Creating the document',Slide:'Creating the slide deck',Sheet:'Building the spreadsheet',Chart:'Building the chart',Form:'Creating the form',Note:'Writing the note'})[artifactType]);
      request.committing=true;syncAssistantConversation();
      request.artifactId=crypto.randomUUID();
      artifact=await assistantBuildArtifact(artifactType,prompt,sources,parent,draft,request.artifactId,sampleFinancialDashboard);
      reply='Created '+artifact.name+(sampleFinancialDashboard ? ' with 12 months of sample financial data and editable charts.' : '.');
    } else if(model==='local') reply=localAssistantReply(prompt,scope,attachments);
    const latest = assistantConversation(id);
    if (latest && !writeAssistantMessage(latest,'assistant',reply,{links:artifact?[{id:artifact.id,name:artifact.name}]:[],...(request.webCitations?{webCitations:request.webCitations}:{})})) throw Error('Could not save the reply.');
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
      if(assistantThreadId===id){
        const timedOut=request.signal.reason?.name==='TimeoutError';
        $('assistant-status').textContent=timedOut?'Scout timed out before replying.':'Stopped.';
        if(timedOut){
          $('assistant-prompt').value ||= prompt;
          for(const source of attached)assistantAttachments.set(source.key,source);
          refreshAssistantContext();
        }
      }
      return;
    }
    if (assistantThreadId === id) {
      $('assistant-status').textContent = error.name === 'TimeoutError' ? 'The model request timed out.' : message;
      $('assistant-prompt').value ||= prompt;
      for (const source of attached) assistantAttachments.set(source.key,source);
      refreshAssistantContext();
    } else assistantDrafts.set(id,{prompt,attachments:new Map(attached.map(s=>[s.key,s]))});
  } finally {
    assistantRequests.delete(id);
    syncAssistantConversation();
    if(request.nextPrompt && assistantThreadId===id && $('assistant-prompt').value.trim()===request.nextPrompt)
      sendAssistantMessage(request.nextPrompt);
  }
}

function renderAssistantContextTabs(project,mode,detail) {
  const strip=$('assistant-attachments');
  const tabs=[...assistantAttachments.values()].map(({key,name,file,fileType,matrix,image,plugin})=>({
    key,name,icon:types[file?.type || fileType]?.[0] || (plugin?'plug':image?'picture':matrix?'sheet':'doc')
  }));
  if(mode!=='off'){
    const name={selection:'Office selection',page:'This page only',folder:'Entire folder',workspace:'Entire workspace'}[mode];
    tabs.unshift({key:mode,name,icon:'documentSearch',detail,kind:'scope'});
  }
  if(project)tabs.unshift({key:project.id,name:project.name,icon:'project',kind:'project'});
  const signature=JSON.stringify(tabs);
  if(strip.dataset.signature===signature)return;
  strip.dataset.signature=signature;
  strip.hidden=!tabs.length;
  strip.replaceChildren(...tabs.map(({key,name,icon,detail,kind})=>{
    const tab=element('div','','assistant-context-tab');
    const label=element('span',name);
    label.title=detail || name;
    const remove=button('',()=>{
      if(kind==='project')assistantProjects.set(assistantThreadId,'current');
      else if(kind==='scope')setWorkspacePreference('assistantContext','off');
      else assistantAttachments.delete(key);
      refreshAssistantContext();
      $('assistant-prompt').focus({preventScroll:true});
    },'assistant-context-remove');
    const description=kind==='scope'?'Clear reading scope':(kind==='project'?'Clear project ':'Remove attachment ')+name;
    remove.setAttribute('aria-label',description);
    remove.title=description;
    remove.append(outlineIcon('close'));
    tab.append(workspaceAppIcon(icon),label,remove);
    return tab;
  }));
}
function addAssistantAttachment(name, text, {file,matrix,image,plugin,fileType}={}, target=assistantAttachments) {
  const key=file?.id || 'upload:'+name;
  let notice='';
  if(target.size>=4 && !target.has(key)){
    notice='Attach up to four files per message.';
  }else{
    target.set(key,{key,name,text:text.slice(0,12000),file,matrix,image,plugin,fileType});
    if(text.length>12000)notice='Attached the first 12,000 characters of '+name+'.';
    if(target===assistantAttachments)refreshAssistantContext();
  }
  if(notice && target===assistantAttachments)$('assistant-status').textContent=notice;
  return notice;
}

function toggleAssistant(open) {
  $('assistant-panel').inert = !open;
  document.body.classList.add('assistant-motion');
  document.body.classList.toggle('assistant-open', open);
  $('assistant').setAttribute('aria-expanded', String(open));
  $('assistant').setAttribute('aria-label',open ? 'Close Scout' : 'Scout');
  $('assistant').title=open ? 'Close Scout' : 'Scout';
  if (compactScoutLayout.matches) {
    if (open) setSidebarCollapsed(true);
    else restoreSidebar();
  }
  if (open) {
    syncAssistantConversation();
    refreshAssistantContext();
    if(workspaceStaticPreview) void loadAssistantModels();
    if(assistantReadingMode()!=='selection' && assistantScope(undefined,undefined,false)?.item)
      activeEditor?.requestContext?.()?.catch(e=>{$('assistant-status').textContent=scoutErrorMessage(e);});
    $('assistant-prompt').focus({preventScroll:true});
  } else {
    $('assistant-panel').classList.remove('scout-drop-active');
    $('assistant-form').querySelector('details[open]')?.removeAttribute('open');
    $('assistant-attach-dialog').close();
    showAssistantHistory(false);
    assistantRecognition?.stop();
    $('assistant').focus({preventScroll:true});
  }
  workspaceNavigation.changed();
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
  $('assistant-library-new').prepend(creationIcon('scout'));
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
  $('assistant').append(outlineIcon('scout'));
  $('assistant-model-trigger').prepend(outlineIcon('brain'));
  $('assistant-add-icon').append(outlineIcon('plus'));
  $('assistant-projects').prepend(outlineIcon('project'));
  $('assistant-document-context').prepend(outlineIcon('documentSearch'));
  $('assistant-mic').append(outlineIcon('microphone'));
  $('assistant-send').append(outlineIcon('send'));
  $('assistant-stop').append(outlineIcon('stop'));
  $('assistant-stop').onclick=()=>{const r=assistantRequests.get(assistantThreadId);if(r && !r.committing)r.abort();};
  $('assistant').onclick = () => toggleAssistant($('assistant-panel').inert);
  $('assistant-mic').onclick = startAssistantDictation;
  $('assistant-context-menu').onchange = event => {
    setWorkspacePreference('assistantContext',event.target.value);
  };
  $('assistant-context-menu').onclick = event => {
    if(event.target.name!=='assistant-reading-scope' || !event.detail)return;
    $('assistant-context-menu').open=false;
    $('assistant-document-context').focus();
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

async function readScoutUpload(file) {
  if(/^(image|video)\//.test(file.type)){
    const image=await assistantMediaPreview(file);
    const text=file.type.startsWith('video/')?'Preview frame from '+file.name:'Image: '+file.name;
    return {image,text};
  }
  const ext=file.name.split('.').pop().toLowerCase();
  const type=Object.hasOwn(scoutOfficeUploads,ext)?scoutOfficeUploads[ext]:undefined;
  const portable=ext==='sync' || ext==='syncfile';
  if(!type && !portable && !['txt','md','csv','tsv','json','log'].includes(ext))
    throw Error(file.name+' has an unsupported file type.');
  if(file.size>(type || portable ? 16*1024*1024 : 256*1024))
    throw Error(file.name+' exceeds the '+(type || portable?'16 MB':'256 KB')+' attachment limit.');
  let text,matrix,fileType=type,blob=file,record;
  if(portable){
    const {manifest,blocks}=await inspectArchive(file);
    if(manifest.kind!=='synchronous-file' || manifest.files.length!==1)throw Error('Choose an exported Synchronous file.');
    record=manifest.files[0];
    fileType=record.type;
    blob=blocks.get(record.officeBlob)?.blob;
  }
  if(fileType==='Sheet' && blob) {
    const lib=await chartLibrary('workbook'),book=lib.read(await blob.arrayBuffer(),{type:'array',sheetRows:10002});
    matrix=lib.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1,defval:'',blankrows:false});
    chartDataset(matrix);
    text=matrix.map(row=>row.join('\t')).join('\n');
  } else if(record?.type==='Sheet'){
    matrix=workbookSheets(record.content)[0].rows;
    text=matrix.map(row=>row.join('\t')).join('\n');
  } else if(fileType && blob) text=(await officeContext(blob,fileType)).officeExcerpt;
  else if(record) text=assistantFileText(record);
  else text=await file.text();
  if(!matrix && ext==='csv')matrix=parseCSV(text);
  if(!matrix && ext==='tsv')matrix=text.trim().split(/\r?\n/).map(row=>row.split('\t'));
  return {text,matrix,fileType};
}

async function attachScoutUploads(selection) {
  if(!selection.length)return;
  const target=assistantAttachments;
  const pending=assistantUploadQueues.get(target);
  if(pending){pending.push(...selection);return;}
  const queue=Array.from(selection);
  assistantUploadQueues.set(target,queue);
  const notices=new Set();
  syncAssistantConversation();
  try{
    for(const file of queue){
      if(target.size>=4 && !target.has('upload:'+file.name)){
        notices.add('Attach up to four files per message.');
        continue;
      }
      if(target===assistantAttachments)$('assistant-status').textContent='Reading '+file.name+'…';
      try{
        const source=await readScoutUpload(file);
        const notice=addAssistantAttachment(file.name,source.text,source,target);
        if(notice)notices.add(notice);
      }catch(error){
        notices.add(error instanceof Error && !internalScoutError(error)?error.message:'Could not read '+file.name+'.');
      }
    }
  }finally{
    assistantUploadQueues.delete(target);
    if(target===assistantAttachments){
      $('assistant-status').textContent=[...notices].join(' ');
      syncAssistantConversation();
    }
  }
}

function enableScoutFileDrag(node,file) {
  if(!file || file.trash || file.assistantChat || file.sharedDocument)return;
  node.draggable=true;
  node.addEventListener('dragstart',event=>{
    scoutDraggedFile=file.id;
    event.dataTransfer.setData(scoutWorkspaceDragType,file.id);
    event.dataTransfer.effectAllowed='copy';
  });
  node.addEventListener('dragend',()=>{
    scoutDraggedFile=undefined;
    $('assistant-panel').classList.remove('scout-drop-active');
  });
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
      const entries = files.filter(file=>!file.trash && !file.assistantChat).map(file=>{
        const row=button('',()=>{
          addAssistantAttachment(file.name,assistantFileText(file),{file});
          finish();
        },'record-row scout-file-picker-row');
        row.append(workspaceAppIcon(types[file.type]?.[0] || 'doc'),element('span',file.name+' · '+file.type));
        return row;
      });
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
          attachScoutPlugin(app);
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
  for(const input of [$('assistant-file'),$('assistant-media')]){
    input.onchange=()=>{
      const selection=Array.from(input.files);
      input.value='';
      attachScoutUploads(selection);
    };
  }
  const panel=$('assistant-panel');
  const acceptsDrop=transfer=>transfer && (transfer.types.includes('Files') ||
    (scoutDraggedFile && transfer.types.includes(scoutWorkspaceDragType)));
  panel.ondragenter=panel.ondragover=event=>{
    if(!acceptsDrop(event.dataTransfer))return;
    event.preventDefault();
    event.dataTransfer.dropEffect='copy';
    panel.classList.add('scout-drop-active');
  };
  panel.ondragleave=event=>{
    if(!panel.contains(event.relatedTarget))panel.classList.remove('scout-drop-active');
  };
  panel.ondrop=event=>{
    panel.classList.remove('scout-drop-active');
    const transfer=event.dataTransfer;
    if(!acceptsDrop(transfer))return;
    event.preventDefault();
    if(transfer.types.includes('Files')){
      const dropped=Array.from(transfer.files);
      if(dropped.length)attachScoutUploads(dropped);
      else $('assistant-status').textContent='Drop individual files to attach them.';
    }else if(transfer.getData(scoutWorkspaceDragType)===scoutDraggedFile){
      const file=files.find(f=>f.id===scoutDraggedFile && !f.trash && !f.assistantChat && !f.sharedDocument);
      if(file)addAssistantAttachment(file.name,assistantFileText(file),{file});
    }
    $('assistant-prompt').focus({preventScroll:true});
  };
}
