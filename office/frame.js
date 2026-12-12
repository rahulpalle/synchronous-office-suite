// Each document gets a separate engine, virtual filesystem and host message port.
const canvas = document.getElementById('qtcanvas');
const asset = name => new URL(name, location.href).href;
const runtimeScript = document.currentScript.dataset.runtime || 'runtime/soffice.js';
const runtimeAssets={
  'soffice.wasm':document.currentScript.dataset.wasm || 'soffice.dark.wasm?v=a60a5a364364',
  'soffice.data':document.currentScript.dataset.data || 'soffice.data'
};
let host;
let officeThread;
const startupDownloads=new AbortController();
let editorReleased=false;
let runtimeLease;
function releaseOfficeEngine(){
  if(editorReleased) return;
  editorReleased=true;
  startupDownloads.abort();
  runtimeLease?.release();
  officeThread?.close?.();
  window.PThread?.terminateAllThreads?.();
}
window.addEventListener('pagehide',event=>{if(!event.persisted)releaseOfficeEngine();});
let documentName;
let interfaceFont;
let interfaceIcons;
let cellEditing = false;
let lookupCheckTimer;
function setCellEditing(next) {
  if (cellEditing === next) return;
  cellEditing = next;
  notify({ kind: 'cell-edit', active: next });
}
async function finishCellEdit() {
  if (!cellEditing) return;
  canvas.focus();
  for (const type of ['keydown','keyup']) canvas.dispatchEvent(new KeyboardEvent(type, {
    key:'Enter', code:'Enter', keyCode:13, which:13, bubbles:true, cancelable:true
  }));
  // Let Qt finish the edit before the UNO thread reads or switches the sheet.
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
}
let applyCommandState;
let updateNavigation;
let updateChoiceDialog;
function insertPicture() {
  const picker = document.createElement('input');
  picker.type = 'file';
  picker.accept = 'image/png,image/jpeg,image/webp';
  picker.onchange = async () => {
    try {
      const image = picker.files[0];
      if (!image) return;
      const extension = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/webp': 'webp' }[image.type];
      if (!extension) throw Error('Choose a PNG, JPEG or WebP image.');
      const filename = 'picture-' + crypto.randomUUID() + '.' + extension;
      FS.writeFile('/tmp/' + filename, new Uint8Array(await image.arrayBuffer()));
      officeThread.postMessage({ kind: 'insert-picture', filename });
    } catch (error) { notify({ kind: 'error', message: error.message }); }
  };
  picker.click();
}
window.chooseOfficePicture = insertPicture;
function pasteFeedback(message) { updateNavigation?.({kind:'view-feedback',message}); }
let officeClipboardToken, pendingClipboardWrite;
const drawingImports=new Map();
let canInterceptClipboardEcho=false;
const drawingMime='application/x-openoffice-drawing';
const webDrawingFormat='web '+drawingMime;
function copiedDrawingFormats(token){
  return new Promise(resolve=>{
    function finish(formats){
      clearTimeout(timer);
      officeThread.removeEventListener('message',receive);
      resolve(formats || {});
    }
    function receive({data}){
      if(data.kind==='clipboard-graphics' && data.token===token)finish(data);
    }
    const timer=setTimeout(()=>finish(),5000);
    officeThread.addEventListener('message',receive);
    officeThread.postMessage({kind:'clipboard-graphics',token});
  });
}
function identifyOfficeCopies(){
  const clipboard=navigator.clipboard;
  if(!clipboard?.writeText)return;
  // The workspace owns the clipboard operation even if focus moves from the
  // canvas to its Back or Save button while a drawing is being serialized.
  const systemClipboard=parent.navigator.clipboard || clipboard;
  const writeText=systemClipboard.writeText.bind(systemClipboard);
  // This engine publishes copies through writeText. Mark the copy within this editor
  // frame so an identical value copied from another app is pasted as a new value.
  async function publishCopy(text){
    // Draw and Impress echo an imported transferable to the OS. A Paste must
    // leave the original clipboard (including images and HTML) intact.
    for(const [id,plain] of drawingImports){
      if(text===plain){drawingImports.delete(id);return;}
    }
    if(!systemClipboard.write || !clipboard.read || typeof ClipboardItem==='undefined')return writeText(text);
    if(!/\.(docx?|odt|rtf|xlsx?|ods|pptx?|odp|odg)$/i.test(documentName || ''))return writeText(text);
    const token=crypto.randomUUID();
    const span=document.createElement('span');
    span.dataset.synchronousOfficeCopy=token;span.style.whiteSpace='pre-wrap';span.textContent=text;
    officeClipboardToken=token;
    try{
      const formats={
        'text/plain':new Blob([text],{type:'text/plain'}),
        'text/html':new Blob([span.outerHTML],{type:'text/html'})
      };
      let workspaceDrawing;
      if(/\.(pptx?|odp|odg)$/i.test(documentName)){
        const {png,drawing}=await copiedDrawingFormats(token);
        if(officeClipboardToken!==token)return;
        workspaceDrawing=drawing;
        if(png)formats['image/png']=new Blob([png],{type:'image/png'});
        if(drawing && (typeof ClipboardItem.supports!=='function' || ClipboardItem.supports(webDrawingFormat))){
          try {
            await systemClipboard.write([new ClipboardItem({...formats,[webDrawingFormat]:new Blob([drawing],{type:drawingMime})})]);
            return;
          }catch{
            // Browsers without web custom formats can still exchange the rendered picture.
            if(officeClipboardToken!==token)return;
          }
        }
      }
      await systemClipboard.write([new ClipboardItem(formats)]);
      if(workspaceDrawing && officeClipboardToken===token)parent.rememberOfficeDrawing?.(token,workspaceDrawing);
    }catch(error){
      if(officeClipboardToken===token)officeClipboardToken=undefined;
      if(!text)throw error;
      return writeText(text);
    }
  }
  try{
    Object.defineProperty(clipboard,'writeText',{configurable:true,value:text=>{
      const write=publishCopy(text).catch(()=>pasteFeedback('Clipboard access was denied. Use the system copy shortcut to try again.'));
      pendingClipboardWrite=write;
      write.then(()=>{if(pendingClipboardWrite===write)pendingClipboardWrite=undefined;});
      return write;
    }});
    canInterceptClipboardEcho=true;
  }catch{/* This browser uses the native plain-text clipboard path. */}
}
function sheetClipboardHtml(html) {
  // Use an inert fragment. Only static text, table structure and inline formatting go to Calc.
  const template=document.createElement('template');
  template.innerHTML=html;
  template.content.querySelectorAll('style,script,noscript,iframe,object,embed,link,meta,base,svg,math,template').forEach(el=>el.remove());
  const allowed=new Set('table thead tbody tfoot tr td th col colgroup br p div span font b strong i em u s sub sup ul ol li h1 h2 h3 h4 h5 h6'.split(' '));
  const properties=['color','background-color','font-family','font-size','font-weight','font-style','text-decoration','text-align','vertical-align','white-space'];
  for(const el of template.content.querySelectorAll('*')){
    if(!allowed.has(el.localName)){el.replaceWith(...el.childNodes);continue;}
    const style=el.style;
    const safeStyle=properties.map(key=>[key,style.getPropertyValue(key)])
      .filter(([,value])=>value && !/url\s*\(|var\s*\(|\\/i.test(value));
    for(const attr of Array.from(el.attributes)){
      if(['rowspan','colspan','span'].includes(attr.name) && /^[1-9]\d{0,3}$/.test(attr.value))continue;
      if(['align','valign','color','bgcolor','face','size'].includes(attr.name))continue;
      el.removeAttribute(attr.name);
    }
    for(const [key,value] of safeStyle)style.setProperty(key,value);
    // The native spreadsheet HTML filter understands structural formatting tags.
    if(!['table','thead','tbody','tfoot','tr','col','colgroup','br'].includes(el.localName)){
      const wrap=tag=>{const mark=document.createElement(tag);mark.append(...el.childNodes);el.append(mark);return mark;};
      if(style.fontWeight==='bold' || Number(style.fontWeight)>=600)wrap('b');
      if(style.fontStyle==='italic')wrap('i');
      if(style.textDecoration.includes('underline'))wrap('u');
      if(style.textDecoration.includes('line-through'))wrap('s');
      if(style.color || style.fontFamily){
        const font=wrap('font');
        if(style.color)font.setAttribute('color',style.color);
        if(style.fontFamily)font.setAttribute('face',style.fontFamily);
      }
      if(style.backgroundColor)el.setAttribute('bgcolor',style.backgroundColor);
      if(style.textAlign)el.setAttribute('align',style.textAlign);
      if(style.verticalAlign)el.setAttribute('valign',style.verticalAlign);
    }
  }
  if(!template.content.textContent.trim() && !template.content.querySelector('table'))return '';
  const body=template.content.querySelector('table') ? template.innerHTML : '<table><tr><td>'+template.innerHTML+'</td></tr></table>';
  return '<html><head><meta charset="UTF-8"></head><body>'+body+'</body></html>';
}
function sendClipboardContent(parts,plainOnly=false) {
  if(plainOnly)parts=parts.filter(part=>part.type==='text/plain');
  const htmlPart=parts.find(part=>part.type==='text/html');
  const drawing=/\.(pptx?|odp|odg)$/i.test(documentName);
  const marker=htmlPart?.data.match(/data-synchronous-office-copy="([a-f0-9-]{36})"/)?.[1];
  const internal=officeClipboardToken && marker===officeClipboardToken;
  if (internal && !plainOnly && /\.(pptx?|odp|odg)$/i.test(documentName)) {
    canvas.focus();
    officeThread.postMessage({kind:'paste-native-drawing'});
    return;
  }
  // The marker represents our private native selection. When another document
  // receives the copy, import the editable drawing, PNG or text instead of the marker.
  const vector=drawing && parts.find(part=>part.type===webDrawingFormat);
  const tabDrawing=drawing && !vector && marker && parent.copiedOfficeDrawing?.(marker);
  const picture=parts.find(part=>part.type==='image/png');
  if(vector)parts=[vector];
  else if(tabDrawing)parts=[{type:webDrawingFormat,data:tabDrawing}];
  else if(picture && htmlPart?.data.includes('data-synchronous-office-copy="'))parts=[picture];
  else if(internal){
    parts=parts.filter(part=>part!==htmlPart && (part.type!=='text/plain' || part.data.length));
  }
  if(/\.(xlsx?|ods)$/i.test(documentName || '')){
    const html=parts.find(part=>part.type==='text/html');
    if(html){html.data=sheetClipboardHtml(html.data);if(!html.data)parts=parts.filter(part=>part!==html);}
  }
  if(!parts.some(part=>part.data?.length)){
    pasteFeedback('The clipboard has no text, HTML or image to paste.');return;
  }
  canvas.focus();
  if(drawing && navigator.clipboard?.writeText && !canInterceptClipboardEcho){
    pasteFeedback('Clipboard access is unavailable in this editor.');return;
  }
  const importId=drawing ? crypto.randomUUID() : undefined;
  if(importId)drawingImports.set(importId,parts.find(part=>part.type==='text/plain')?.data || '');
  officeThread.postMessage({kind:'paste-content',parts,importId,preferNative:!drawing && !plainOnly && (!officeClipboardToken || !!internal)});
}
let pasteShortcut;
function drawingCopyInProgress(){
  if(pendingClipboardWrite && officeClipboardToken && /\.(pptx?|odp|odg)$/i.test(documentName))
    return {write:pendingClipboardWrite,token:officeClipboardToken};
}
function claimShortcut(request){
  if(request!==pasteShortcut || request.handled)return false;
  request.handled=true;
  setTimeout(()=>{if(pasteShortcut===request)pasteShortcut=undefined;},300);
  return true;
}
async function pasteFromBrowser(shortcut){
  // Ribbon buttons preserve the document selection on mousedown. A newly opened
  // editor can therefore still lack focus when its first action is Paste.
  canvas.focus({preventScroll:true});
  try {
    // A quick cut/paste can arrive while WebKit is still publishing the PNG.
    // Wait for that copy and paste its editable object directly into this file.
    const drawing=!shortcut?.plainOnly && (shortcut?.drawingCopy || drawingCopyInProgress());
    if(drawing) {
      await drawing.write;
      if(drawing.token===officeClipboardToken){
        if(!shortcut || claimShortcut(shortcut)){
          canvas.focus();
          officeThread.postMessage({kind:'paste-native-drawing'});
        }
        return;
      }
    }
    await pendingClipboardWrite;
    const parts=[];
    if(navigator.clipboard?.read){
      const items=await navigator.clipboard.read();
      const types=['text/html','text/plain','image/png'];
      if(/\.(pptx?|odp|odg)$/i.test(documentName))types.unshift(webDrawingFormat);
      const item=items.find(item=>item.types.some(type=>types.includes(type)));
      for(const type of item?.types || []){
        if(!types.includes(type))continue;
        const blob=await item.getType(type);
        parts.push({type,data:type.startsWith('text/')?await blob.text():new Uint8Array(await blob.arrayBuffer())});
      }
    }else if(navigator.clipboard?.readText){
      parts.push({type:'text/plain',data:await navigator.clipboard.readText()});
    }else throw Error('System clipboard is unavailable');
    if(!shortcut || claimShortcut(shortcut))sendClipboardContent(parts,shortcut?.plainOnly);
  } catch {
    if(shortcut && !claimShortcut(shortcut))return;
    pasteFeedback(shortcut?'Use Paste in your browser’s Edit menu or allow clipboard access.':'Use your system paste shortcut to paste from the clipboard.');
    canvas.focus();
  }
}
const hasActiveDocument=()=>/\.(docx?|odt|rtf|xlsx?|ods|pptx?|odp|odg)$/i.test(documentName || '') && !canvas.getAttribute('aria-label')?.endsWith(' dialog');
canvas.addEventListener('paste',async event=>{
  if(!hasActiveDocument() || !event.clipboardData)return;
  event.preventDefault();event.stopImmediatePropagation();
  const shortcut=pasteShortcut;
  if(pendingClipboardWrite || shortcut?.drawingCopy){pasteFromBrowser(shortcut);return;}
  const data=event.clipboardData;
  const parts=['text/html','text/plain'].filter(type=>data.types.includes(type)).map(type=>({type,data:data.getData(type)}));
  const image=Array.from(data.files).find(file=>file.type==='image/png');
  if(image)parts.push({type:image.type,data:new Uint8Array(await image.arrayBuffer())});
  // Trusted paste events expose standard flavors. Read the matching custom
  // format when present to retain editable objects between two drawings.
  const marker=parts.find(part=>part.type==='text/html')?.data.match(/data-synchronous-office-copy="([a-f0-9-]{36})"/)?.[1];
  if(!shortcut?.plainOnly && marker && marker!==officeClipboardToken && /\.(pptx?|odp|odg)$/i.test(documentName) && navigator.clipboard?.read){
    try {
      const [item]=await navigator.clipboard.read();
      if(item?.types.includes(webDrawingFormat) && item.types.includes('text/html') &&
        (await (await item.getType('text/html')).text()).includes(marker)){
        parts.push({type:webDrawingFormat,data:new Uint8Array(await (await item.getType(webDrawingFormat)).arrayBuffer())});
      }
    }catch{/* Use the image delivered with the paste event when reads are restricted. */}
  }
  if(shortcut && !claimShortcut(shortcut))return;
  sendClipboardContent(parts,shortcut?.plainOnly);
},true);
function chooseReviewFile(moduleName, id, generation) {
  const extensions=moduleName==='swriter' ? ['docx','odt','doc','rtf'] : ['xlsx','ods','xls'];
  const picker=document.createElement('input');
  picker.type='file';
  picker.accept=extensions.map(ext=>'.'+ext).join(',');
  picker.onchange=async()=>{
    const file=picker.files[0];
    if(!file)return;
    try {
      const ext=file.name.split('.').pop().toLowerCase();
      if(!extensions.includes(ext))throw Error('Choose a '+(moduleName==='swriter'?'document':'workbook')+' in one of the listed formats.');
      const filename='review-'+crypto.randomUUID()+'.'+ext;
      FS.writeFile('/tmp/'+filename,new Uint8Array(await file.arrayBuffer()));
      canvas.focus();
      officeThread.postMessage({kind:'review-file',id,generation,filename});
    } catch(error) { updateNavigation?.({kind:'view-feedback',message:error.message}); }
  };
  picker.click();
}
const notify = message => host?.postMessage(message);
document.addEventListener('keydown', event => {
  if (event.key !== '/' || event.defaultPrevented || event.isComposing || event.metaKey || event.ctrlKey || event.altKey) return;
  if (event.target === canvas || event.target.isContentEditable || event.target.closest('input,textarea,select,[role="textbox"],#slide-player') || document.querySelector('dialog[open]')) return;
  event.preventDefault();
  notify({kind:'workspace-search'});
});
var Module = {
  canvas,
  preRun: [() => {
    FS.mkdirTree('/ui');
    if (interfaceFont) {
      FS.mkdirTree('/usr/share/fonts');
      FS.writeFile('/usr/share/fonts/instrument-sans.ttf',interfaceFont);
      FS.symlink('/usr/share/fonts/instrument-sans.ttf','/ui/typeface.ttf');
      interfaceFont = undefined;
    } else FS.symlink('/instdir/share/fonts/truetype/NotoSans-Regular.ttf','/ui/typeface.ttf');
    if (interfaceIcons) {
      FS.mkdirTree('/instdir/share/config');
      FS.writeFile('/instdir/share/config/images_sifr_dark.zip', interfaceIcons);
      interfaceIcons = undefined;
    }
  }],
  uno_scripts: [asset('vendor/zeta.js'), asset('editor-theme.js'), asset('choice-dialog.js'), asset('../office-package.js'), asset('thread.js')],
  locateFile: path => asset('runtime/' + (runtimeAssets[path] || path)),
  onAbort: () => notify({ kind: 'error', message: 'The office engine stopped. Reopen the file to try again.' })
};
canvas.addEventListener('contextmenu', event => event.preventDefault());
const editingShortcuts = new Map(Object.entries({
  a:'SelectAll', b:'Bold', c:'Copy', i:'Italic', u:'Underline', x:'Cut',
  y:'Redo', z:'Undo', 'shift+z':'Redo', f:'SearchDialog'
}));
canvas.addEventListener('keydown', event => {
  if(event.isComposing)return;
  const modifier=event.ctrlKey !== event.metaKey && !event.altKey;
  const key=event.key.toLowerCase();
  // Prefer the trusted paste event. Some browser/engine combinations deliver only the key.
  if(modifier && key==='v' && hasActiveDocument()){
    event.stopImmediatePropagation();
    const shortcut=pasteShortcut={plainOnly:event.shiftKey,handled:false,drawingCopy:drawingCopyInProgress()};
    setTimeout(()=>{if(pasteShortcut===shortcut && !shortcut.handled)pasteFromBrowser(shortcut);},60);
    return;
  }
  event.preventDefault();
  // Writer's canvas has its own text cursor for document and line navigation.
  if(modifier && hasActiveDocument() && /\.(docx?|odt|rtf)$/i.test(documentName)){
    const boundary = {home:'start',end:'end'}[key] ||
      (event.metaKey && {arrowup:'start',arrowdown:'end',arrowleft:'line-start',arrowright:'line-end'}[key]);
    if(boundary){
      event.stopImmediatePropagation();
      officeThread?.postMessage({kind:'move-text-cursor',boundary,extend:event.shiftKey});
      return;
    }
  }
  const command=modifier && editingShortcuts.get((event.shiftKey?'shift+':'')+key);
  if(command && officeThread && hasActiveDocument()){
    event.stopImmediatePropagation();
    officeThread.postMessage({kind:'edit-shortcut',command});
    return;
  }
  if (documentName && /\.(ods|xlsx|xls)$/.test(documentName)) {
    if (event.key==='F2' && !cellEditing && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey && hasActiveDocument()) {
      event.stopImmediatePropagation();
      updateNavigation?.({kind:'edit-selected-cell'});
      return;
    }
    if (['Enter','Tab','Escape'].includes(event.key)) setCellEditing(false);
    else if (!event.ctrlKey && !event.metaKey && !event.altKey && event.key.length === 1) setCellEditing(true);
  }
  if (event.key === 'F5' && /\.(ppt|pptx|odp)$/.test(documentName || '')) {
    event.stopImmediatePropagation();
    startSlideShow(event.shiftKey);
    return;
  }
  if (modifier && !event.shiftKey && key === 's' && hasActiveDocument()) {
    event.stopImmediatePropagation();
    notify({ kind: 'save-request' });
  }
  if (modifier && !event.shiftKey && key === 'p' && hasActiveDocument()) {
    event.stopImmediatePropagation();
    notify({kind:'file-action',action:'print'});
  }
}, true);
canvas.addEventListener('wheel', event => event.preventDefault(), { passive: false });
// The native engine queries clipboard permission during startup. WebKit can expose
// the clipboard while rejecting those descriptors. Editing still uses browser-mediated paste.
function supportClipboardPermissionQueries() {
  const permissions = navigator.permissions;
  if (!permissions?.query) return;
  const query = permissions.query.bind(permissions);
  permissions.query = async descriptor => {
    try {
      return await query(descriptor);
    } catch (error) {
      if (error.name !== 'TypeError' || !['clipboard-read', 'clipboard-write'].includes(descriptor?.name)) throw error;
      return Object.assign(new EventTarget(), { name: descriptor.name, state: 'prompt', onchange: null });
    }
  };
}
async function boot() {
  loadOfficeCommandCatalog().catch(()=>{});
  supportClipboardPermissionQueries();
  identifyOfficeCopies();
  async function readThemeAsset(path) {
    try {
      const response = await fetch(asset(path),{signal:startupDownloads.signal});
      if (response.ok) return new Uint8Array(await response.arrayBuffer());
    } catch { /* The installed editor also includes fallback fonts and icons. */ }
  }
  // Fetch the data package ourselves so leaving a file cancels startup cleanly.
  // The runtime's built-in XHR throws a network error on WebKit when its frame is removed.
  const wasmUrl=Module.locateFile('soffice.wasm');
  if (parent!==window && host) runtimeLease=parent.acquireOfficeRuntime?.(wasmUrl);
  const preloads=[['script',asset(runtimeScript)]];
  if (!runtimeLease) preloads.push(['fetch',wasmUrl]);
  for (const [as,href] of preloads) {
    const link=document.createElement('link');
    link.rel='preload';link.as=as;link.href=href;
    if (as==='fetch') link.crossOrigin='anonymous';
    document.head.append(link);
  }
  const dataUrl=Module.locateFile('soffice.data');
  const dataDownload=fetch(dataUrl,{signal:startupDownloads.signal}).then(response=>{
    if (!response.ok) throw Error('Could not download the Office data package.');
    return response.arrayBuffer();
  });
  let packageBytes,compiledModule;
  [interfaceFont, interfaceIcons, packageBytes, compiledModule] = await Promise.all([
    readThemeAsset('../vendor/fonts/instrument-sans.ttf'),
    readThemeAsset('runtime/workspace-icons.zip'),dataDownload,runtimeLease?.module
  ]);
  if (editorReleased) return;
  if (compiledModule) {
    // Emscripten's pthread startup checks instanceof in this iframe's realm.
    const localModule=structuredClone(compiledModule);
    Module.instantiateWasm=(imports,receive)=>{
      WebAssembly.instantiate(localModule,imports).then(instance=>{
        if (!editorReleased) receive(instance,localModule);
      }).catch(()=>notify({kind:'error',message:'The Office runtime could not start. Retry opening the file.'}));
      return {};
    };
  }
  Module.getPreloadedPackage=url=>{
    if (url!==dataUrl) return;
    const bytes=packageBytes;packageBytes=undefined;return bytes;
  };
  const script = document.createElement('script');
  script.src = asset(runtimeScript);
  script.onerror = () => notify({ kind: 'error', message: 'Office engine unavailable. Run node office/install.mjs and reopen this file.' });
  script.onload = async () => {
    try {
      officeThread = await Module.uno_main;
      if (editorReleased) {officeThread?.close?.();return;}
      updateChoiceDialog = mountChoiceDialog(officeThread);
      let started=false;
      officeThread.onmessage = ({ data }) => {
        if(data.kind==='presentation-package'){
          const path='/tmp/'+data.output;
          try{if(FS.stat(path).size<=12*1024*1024)notify({kind:'presentation-audio',show:data.show,package:new Blob([FS.readFile(path)])});}
          finally{if(data.output!=='document.pptx')FS.unlink(path);}return;
        }
        if(data.kind==='edit-state' && pendingClipboardWrite){
          pendingClipboardWrite.then(()=>notify(data));return;
        }
        if(data.kind==='clipboard-imported'){drawingImports.delete(data.id);return;}
        if(['sheet-functions','worksheet-transfer-result'].includes(data.kind))return;
        if(data.kind==='started'){
          if(!started){started=true;notify(data);}
          return;
        }
        if(data.kind==='native-dialog-title'){
          canvas.setAttribute('aria-label',data.title ? data.title+' dialog' : 'Office editing canvas');
          return;
        }
        if(data.kind==='choice-dialog')return updateChoiceDialog(data);
        if (data.kind === 'navigation-state') applyCommandState?.(data);
        if(['navigation-state','navigation-dirty','page-thumb','view-feedback','layer-result','document-outline'].includes(data.kind)) return updateNavigation?.(data);
        if(data.kind==='changed'){
          updateNavigation?.(data);
          if(/\.(xlsx?|ods)$/i.test(documentName)){
            clearTimeout(lookupCheckTimer);
            lookupCheckTimer=setTimeout(()=>officeThread.postMessage({kind:'lookup-check'}),350);
          }
        }
        if (data.kind==='validation-result') return displayValidation(data);
        if (data.kind==='file-action' && data.action==='validation') return officeThread.postMessage({kind:'read-validation'});
        if (data.kind === 'file-action' && data.action==='rehearse') return startSlideShow(false,false,true);
        if (data.kind === 'file-action' && data.action.startsWith('present-')) return startSlideShow(data.action === 'present-current');
        if (data.kind === 'animated-ready') return receiveAnimatedShow(data);
        if (data.kind === 'show-slide' || data.kind === 'show-failed') return receiveShowSlide(data);
        if (['command-state','watch-ready','formula-report','insertion-result','table-result','equation-selection','pointer-tool','text-format-context'].includes(data.kind)) return applyCommandState?.(data);
        if (data.kind === 'picture-consumed' || data.kind === 'review-file-consumed') return FS.unlink('/tmp/' + data.filename);
        if (data.kind === 'saved' || data.kind === 'converted') {
          const bytes = FS.readFile('/tmp/' + (data.output || documentName));
          if (data.output) FS.unlink('/tmp/' + data.output);
          host.postMessage({ ...data, bytes: bytes.buffer }, [bytes.buffer]);
        } else {
          if (data.kind === 'ready') {
            updateNavigation=mountEditorNavigation(data.module,officeThread);
            window.dispatchEvent(new Event('resize'));
            if (data.module==='swriter') {
              const narrow=matchMedia('(max-width:620px)');
              const fit=()=>officeThread.postMessage({kind:'adaptive-layout',narrow:narrow.matches});
              narrow.addEventListener('change',fit);
              fit();
            }
            mountOfficeRibbon(data.module, officeThread, insertPicture,data.fonts,data.floatingForms).then(apply => {
              applyCommandState=apply;
              if(['simpress','sdraw'].includes(data.module))officeThread.postMessage({kind:'hide-startup-toolbars'});
              canvas.style.visibility='visible';
              notify(data);
            }).catch(() => notify({kind:'error',message:'The editor toolbar could not load. Retry opening the file.'}));
            return;
          }
          notify(data);
        }
      };
      officeThread.postMessage({kind:'workspace-handshake'});
    } catch {
      notify({ kind: 'error', message: 'The browser could not start the office engine.' });
    }
  };
  document.body.append(script);
}
window.addEventListener('message', function connect(event) {
  if (event.origin !== location.origin || event.source !== parent || event.data !== 'office-connect' || !event.ports.length) return;
  window.removeEventListener('message', connect);
  host = event.ports[0];
  host.onmessage = async ({ data }) => {
    try {
      if(data.kind==='presentation-audio'){
        if(data.show===audioShow && !showPlayer.hidden){slideTracks=data.tracks;playSlideNarration();}return;
      }
      if (data.commit && ['save','convert','chart-source','scout-selection','scout-pivot'].includes(data.kind)) {
        updateNavigation?.commitFormula();
        if(cellEditing) await finishCellEdit();
      }
      if (data.kind === 'open' && /^(xlsx|pptx|docx|ods|odp|odt|odg|ppt|doc|xls|rtf)$/.test(data.extension)) {
        documentName = 'document.' + data.extension;
        const drawingType = data.extension === 'odg' && ['svg','vsdx','vsd','vdx'].includes(data.drawingType) ? data.drawingType : '';
        const input = drawingType ? 'import.' + drawingType : data.csv ? 'import.csv' : documentName;
        if (data.bytes) FS.writeFile('/tmp/' + input, new Uint8Array(data.bytes));
        officeThread.postMessage({ kind: 'open', name: documentName, compiledArrays:data.compiledArrays, pivotCharts:data.pivotCharts, extension: data.extension, blank: !data.bytes, csv: data.csv, drawingType, lockStructure:data.lockStructure });
      }
      if (data.kind === 'save') officeThread.postMessage(data);
      if(data.kind==='query-view' && (pendingClipboardWrite || canvas.getAttribute('aria-label')?.endsWith(' dialog'))){
        notify({kind:'query-view',id:data.id,modified:true});return;
      }
      if (['check-edits','query-view','restore-query-view'].includes(data.kind)) officeThread.postMessage(data);
      if (['context','convert','chart-source','scout-selection','scout-apply','scout-pivot'].includes(data.kind)) officeThread.postMessage(data);
    } catch {
      if(data.kind==='chart-source')return notify({kind:'chart-source',id:data.id,error:'Could not read the active worksheet.'});
      if(data.kind==='scout-selection' || data.kind==='scout-apply' || data.kind==='scout-pivot')
        return notify({kind:'scout-result',id:data.id,error:'Could not access the Office selection.'});
      notify({ kind: 'error', message: 'The browser could not read the Office file.' });
    }
  };
  boot().catch(()=>{if (!editorReleased) notify({kind:'error',message:'The office engine could not be downloaded. Retry opening the file.'});});
});
if(window.parent===window)location.replace('../index.html');
else parent.postMessage('office-frame-listening',location.origin);
