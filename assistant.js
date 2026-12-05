const assistantAttachments = new Map();
let assistantThreadId = null;
const assistantRequests = new Set();
const assistantDrafts = new Map();
const assistantContextLimit = 36000;
let assistantRecognition;

function assistantFileText(file) {
  if (file.officeExtension) return file.officeExcerpt || '';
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

function assistantScope() {
  const item = activeEditor?.readFile();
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
    if (file.trash) return false;
    if (view === 'Starred') return file.starred;
    if (view === 'Recent' || (view === 'Home' && !current)) return true;
    if (current) return file.parent === current.id;
    return types[file.type][1] === view;
  }).sort((a, b) => b.updated - a.updated);
  return { label, text: items.map(file => file.name + ' · ' + file.type).join('\n') };
}

function refreshAssistantContext() {
  if ($('assistant-panel').hidden) return;
  const { item, label } = assistantScope();
  $('assistant-context').textContent = 'Context · ' + label;
  $('assistant-tools').replaceChildren();
  if (!$('assistant-use-context').checked || $('assistant-model').value !== 'local') return;
  if (item?.type === 'Sheet' && (!item.officeExtension || item.officeSheetPreview)) {
    $('assistant-tools').append(button('Summarize sheet', () => sendAssistantMessage('Summarize this sheet')),
      button('Create slide draft', () => createAssistantDeck(item)));
  } else {
    $('assistant-tools').append(button('Summarize ' + (item ? 'file' : 'page'), () => sendAssistantMessage('Summarize this ' + (item ? 'file' : 'page'))));
  }
}

function createAssistantDeck(source) {
  if (activeEditor?.dirty() || activeEditor?.isNew()) {
    $('assistant-status').textContent = 'Save this sheet before creating a linked deck.';
    return;
  }
  const sheet = files.find(file => file.id === source.id && !file.trash);
  if (!sheet) return;
  const summary = analyze(source);
  const draft = create('Slide', sheet.name + ' review', [[sheet.name, summary.shape], ['Changes across columns 2 and 3', summary.body]]);
  draft.source = { id: sheet.id, updated: sheet.updated };
  openWorkspaceFile(draft, true);
}

function assistantConversation(id = assistantThreadId) {
  return files.find(file => file.id === id && file.assistantChat && !file.trash);
}

function renderAssistantLinks(nav) {
  const threads = files.filter(file => file.assistantChat && !file.trash).sort((a,b) => b.updated-a.updated);
  if (!threads.length) return;
  const list = element('div','','assistant-history');
  list.setAttribute('role','group');
  list.setAttribute('aria-label','Assistant conversations');
  for (const thread of threads) {
    const link = button(thread.name, () => openAssistantThread(thread.id));
    link.title = thread.name;
    link.dataset.thread = thread.id;
    link.setAttribute('aria-label','Resume '+thread.name);
    if (thread.id === assistantThreadId && !$('assistant-panel').hidden) link.setAttribute('aria-current','true');
    list.append(link);
  }
  nav.append(list);
}

function syncAssistantConversation() {
  if ($('assistant-panel').hidden) return;
  const thread = assistantConversation();
  if (!thread && assistantThreadId) assistantThreadId = null;
  $('assistant-title').textContent = thread?.name || 'Assistant';
  const history = $('assistant-thread');
  const messages = thread?.content || [];
  const signature = JSON.stringify([assistantThreadId,messages]);
  if (history._signature !== signature) {
    history._signature = signature;
    history.replaceChildren(...messages.map(message => {
      const role = message.role === 'assistant' ? 'assistant' : 'user';
      const entry = element('article','','assistant-message assistant-'+role);
      entry.append(element('strong',role === 'user' ? 'You' : 'Assistant'),element('p',messageText(message)));
      const detail=[message.contextLabel,...(Array.isArray(message.attachmentNames)?message.attachmentNames:[])].filter(Boolean);
      if(detail.length) entry.append(element('small',detail.join(' · '),'assistant-message-source'));
      return entry;
    }));
    history.scrollTop = history.scrollHeight;
  }
  $('assistant-send').disabled = assistantRequests.has(assistantThreadId);
}

function openAssistantThread(id) {
  if (id && !assistantConversation(id)) return;
  if (id !== assistantThreadId || !id) {
    assistantDrafts.set(assistantThreadId,{prompt:$('assistant-prompt').value,attachments:[...assistantAttachments]});
    const draft = id && assistantDrafts.get(id);
    assistantThreadId = id;
    assistantRecognition?.abort();
    assistantAttachments.clear();
    for (const [key,value] of draft?.attachments || []) assistantAttachments.set(key,value);
    renderAssistantAttachments();
    $('assistant-prompt').value = draft?.prompt || '';
    $('assistant-status').textContent = assistantRequests.has(id) ? 'Waiting for the model…' : '';
  }
  toggleAssistant(true);
}

function writeAssistantMessage(thread, role, text, details = {}) {
  const message = {id:crypto.randomUUID(),role,text,links:[],at:Date.now(),...details};
  const updated = {...thread,updated:Date.now(),content:[...thread.content,message]};
  return save(files.some(f=>f.id===thread.id) ? files.map(f=>f.id===thread.id ? updated : f) : [...files,updated]);
}

function localAssistantReply(prompt, scope, attachments) {
  if (!/\b(summari[sz]e|summary|overview|list|count)\b/i.test(prompt)) {
    return 'Local tools can summarize the current file or page and list attached content. Choose a configured model for open-ended questions.';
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

async function sendAssistantMessage(value) {
  const prompt = value.trim();
  if (!prompt || assistantRequests.has(assistantThreadId)) return;
  if (prompt.length > 4000) {
    $('assistant-status').textContent = 'Use a message of 4,000 characters or fewer.';
    return;
  }
  const contextEditor = activeEditor;
  const useContext = $('assistant-use-context').checked;
  let scope = useContext ? assistantScope() : null;
  const attachments = [...assistantAttachments];
  const model = $('assistant-model').value;
  const thread = assistantConversation() || {...create('Chat',prompt.replace(/\s+/g,' ').slice(0,80)),assistantChat:true,parent:null};
  const id = thread.id;
  assistantThreadId = id;
  assistantRequests.add(id);
  if (!writeAssistantMessage(thread,'user',prompt,{contextLabel:scope?.label || '',attachmentNames:attachments.map(([name])=>name)})) {
    assistantRequests.delete(id);
    if (!assistantConversation(id)) assistantThreadId = null;
    syncAssistantConversation();
    return;
  }
  const history = assistantConversation(id).content.slice(-12).map(m=>({role:m.role === 'assistant'?'assistant':'user',content:messageText(m)}));
  $('assistant-prompt').value = '';
  assistantAttachments.clear();
  renderAssistantAttachments();
  $('assistant-status').textContent = model==='local' ? '' : 'Waiting for the model…';
  try {
    if (useContext && contextEditor?.requestContext) {
      await contextEditor.requestContext();
      if (contextEditor === activeEditor) scope = assistantScope();
    }
    let reply;
    if (model === 'local') reply = localAssistantReply(prompt,scope,attachments);
    else {
      const context = JSON.stringify({
        page: scope && { name: scope.label, text: scope.text.slice(0, assistantContextLimit) },
        attachments: attachments.map(([name, text]) => ({ name, text: text.slice(0, 12000) }))
      });
      const response = await fetch('/api/assistant', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ model, messages: history, context: context.slice(0, 65000) }),
        signal: AbortSignal.timeout(45000)
      });
      const result = await response.json();
      if (!response.ok || !result.text) throw new Error(result.error || 'The model returned no response.');
      reply = result.text;
    }
    const latest = assistantConversation(id);
    if (latest && !writeAssistantMessage(latest,'assistant',reply)) throw Error('Could not save the reply.');
    if (assistantThreadId === id) $('assistant-status').textContent = '';
  } catch (error) {
    if (assistantThreadId === id) {
      $('assistant-status').textContent = error.name === 'TimeoutError' ? 'The model request timed out.' : error.message;
      $('assistant-prompt').value ||= prompt;
      for (const [key,text] of attachments) if (!assistantAttachments.has(key)) assistantAttachments.set(key,text);
      renderAssistantAttachments();
    } else assistantDrafts.set(id,{prompt,attachments});
  } finally {
    assistantRequests.delete(id);
    syncAssistantConversation();
  }
}

function renderAssistantAttachments() {
  $('assistant-attachments').replaceChildren(...[...assistantAttachments.keys()].map(name => {
    const remove = button(name + ' ×', () => {
      assistantAttachments.delete(name);
      renderAssistantAttachments();
    });
    remove.setAttribute('aria-label', 'Remove attachment ' + name);
    return remove;
  }));
}
function addAssistantAttachment(name, text) {
  if (assistantAttachments.size >= 4 && !assistantAttachments.has(name)) {
    $('assistant-status').textContent = 'Attach up to four files per message.';
    return;
  }
  assistantAttachments.set(name, text.slice(0, 12000));
  if (text.length > 12000) $('assistant-status').textContent = 'Attached the first 12,000 characters of ' + name + '.';
  renderAssistantAttachments();
}

function toggleAssistant(open) {
  $('assistant-panel').hidden = !open;
  document.body.classList.toggle('assistant-open', open);
  $('assistant').setAttribute('aria-expanded', String(open));
  for (const link of $('nav').querySelectorAll('.assistant-history button')) {
    if (open && link.dataset.thread === assistantThreadId) link.setAttribute('aria-current','true');
    else link.removeAttribute('aria-current');
  }
  if (open) {
    syncAssistantConversation();
    activeEditor?.requestContext?.()?.catch(e=>{$('assistant-status').textContent=e.message;});
    refreshAssistantContext();
    $('assistant-prompt').focus();
  } else {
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
  $('assistant-new').append(outlineIcon('plus'));
  $('assistant-new').onclick = () => openAssistantThread(null);
  $('assistant-close').append(outlineIcon('close'));
  $('assistant-add-icon').append(outlineIcon('plus'));
  $('assistant-mic').append(outlineIcon('microphone'));
  $('assistant-send').append(outlineIcon('send'));
  $('assistant').onclick = () => toggleAssistant($('assistant-panel').hidden);
  $('assistant-close').onclick = () => toggleAssistant(false);
  $('assistant-mic').onclick = startAssistantDictation;
  $('assistant-use-context').onchange = refreshAssistantContext;
  $('assistant-model').onchange = () => {
    refreshAssistantContext();
    $('assistant-status').textContent = $('assistant-model').value === 'local' ? '' : 'Sending shares the selected context and conversation with the configured provider.';
  };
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
  $('assistant-upload').onclick = () => {
    $('assistant-add').open = false;
    $('assistant-file').click();
  };
  $('assistant-file').onchange = async event => {
    const uploadThread = assistantThreadId;
    for (const file of [...event.target.files].slice(0, 4)) {
      if (file.size > 256 * 1024 || !/\.(?:txt|md|csv|tsv|json|log)$/i.test(file.name)) {
        $('assistant-status').textContent = 'Choose a text, Markdown, CSV, TSV, JSON, or log file up to 256 KB.';
        continue;
      }
      try {
        const text = await file.text();
        if (assistantThreadId !== uploadThread) break;
        addAssistantAttachment(file.name, text);
      }
      catch { $('assistant-status').textContent = 'Could not read ' + file.name + '.'; }
    }
    event.target.value = '';
  };
  $('assistant-attach').onclick = () => {
    $('assistant-add').open = false;
    const dialog = $('assistant-attach-dialog');
    $('assistant-files').replaceChildren(...files.filter(file => !file.trash).map(file =>
      button(file.name + ' · ' + file.type, () => {
        addAssistantAttachment(file.name, assistantFileText(file));
        dialog.close();
        $('assistant-prompt').focus();
      }, 'record-row')));
    dialog.showModal();
  };
  if (location.protocol !== 'file:') {
    fetch('/api/assistant/models').then(response => response.ok ? response.json() : null).then(result => {
      for (const model of result?.models ?? []) {
        const option = element('option', model);
        option.value = model;
        $('assistant-model').append(option);
      }
    }).catch(() => {});
  }
}
