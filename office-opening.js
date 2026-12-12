function canPreloadWorkspace() {
  const network=navigator.connection;
  return !document.hidden && location.protocol!=='file:' && !network?.saveData &&
    !['slow-2g','2g'].includes(network?.effectiveType);
}

// Reuse compiled code across frames. Document memory, workers and files stay isolated.
let officeRuntime;
function acquireOfficeRuntime(url) {
  if (officeRuntime?.url!==url) {
    const controller=new AbortController();
    const entry={url,controller,users:0};
    entry.module=fetch(url,{signal:controller.signal}).then(response=>{
      if (!response.ok) throw Error('Could not download the Office runtime.');
      return WebAssembly.compileStreaming && response.headers.get('content-type')?.split(';')[0]==='application/wasm'
        ? WebAssembly.compileStreaming(response) : response.arrayBuffer().then(bytes=>WebAssembly.compile(bytes));
    }).then(module=>{entry.compiled=true;return module;}).catch(error=>{
      if (officeRuntime===entry) officeRuntime=undefined;
      throw error;
    });
    officeRuntime=entry;
  }
  const entry=officeRuntime;
  entry.users++;
  let released=false;
  return {module:entry.module,release(){
    if (released) return;
    released=true;
    if (--entry.users===0 && !entry.compiled) {
      if (officeRuntime===entry) officeRuntime=undefined;
      entry.controller.abort();
    }
  }};
}

// Start the largest download while the remaining workspace scripts are being evaluated.
if (!window.betaAccount && window.crossOriginIsolated && typeof WebAssembly==='object' && canPreloadWorkspace()) {
  const runtimePath=document.currentScript.dataset.wasm || 'office/runtime/soffice.dark.wasm?v=a60a5a364364';
  const lease=acquireOfficeRuntime(new URL(runtimePath,document.baseURI).href);
  const release=()=>{window.removeEventListener('pagehide',release);lease.release();};
  window.addEventListener('pagehide',release,{once:true});
  lease.module.then(release,release);
}

let preloadScheduled=false;
function scheduleWorkspacePreload() {
  if (preloadScheduled || activeEditor || !canPreloadWorkspace()) return;
  preloadScheduled=true;
  requestAnimationFrame(()=>{
    const run=()=>{
      preloadScheduled=false;
      if (activeEditor || !canPreloadWorkspace()) return;
      prepareOfficeEngine();
      // Warm shared tools once, without opening a file, contacting a provider, or changing focus.
      chartLibrary('plot','low').catch(()=>{});
      chartLibrary('workbook','low').catch(()=>{});
      void prepareVisibleOfficeFiles();
    };
    if (window.requestIdleCallback) window.requestIdleCallback(run,{timeout:1200});
    else setTimeout(run,50);
  });
}

// A blank template belongs to its editor type. A saved file belongs to one exact revision.
function officeTarget(file,blank=false) {
  return blank ? {type:file.type,blank:true} :
    {type:file.type,id:file.id,key:file.officeBlob,updated:file.updated};
}

function sameOfficeTarget(a,b) {
  return a && b && a.type===b.type && a.blank===b.blank && a.id===b.id && a.key===b.key && a.updated===b.updated;
}

function canPrepareOfficeFile(file) {
  return officeDefaults[file?.type] && !window.betaAccount && !file.trash && !file.responseSourceForm &&
    !file.sharedDocument && (!file.id || (!sharedEditingSessions.has(file.id) && !existingSharedId(file)));
}

// Track actual visibility, including clipping inside the search dialog and scrolling panels.
const visibleOfficeControls=new Map();
const observedOfficeControls=new WeakMap();
let officeIntent,officePlanVersion=0;
const officeVisibility=new IntersectionObserver(entries=>{
  for (const {target,isIntersecting} of entries) {
    const file=observedOfficeControls.get(target);
    if (isIntersecting && file) visibleOfficeControls.set(target,file);
    else visibleOfficeControls.delete(target);
    if (!target.isConnected) officeVisibility.unobserve(target);
  }
  scheduleWorkspacePreload();
});
function warmOfficeOnIntent(control,file) {
  if (!officeDefaults[file?.type] || window.betaAccount || !canRunOffice) return;
  if (file.id) {
    observedOfficeControls.set(control,file);
    officeVisibility.observe(control);
  }
  let timer;
  function prepare() {
    clearTimeout(timer);
    officeIntent={control,file};
    if (canPreloadWorkspace() && !activeEditor) void prepareVisibleOfficeFiles();
  }
  function leave() {
    clearTimeout(timer);
    if (officeIntent?.control===control && !control.matches(':hover,:focus-within')) {
      officeIntent=undefined;
      scheduleWorkspacePreload();
    }
  }
  control.addEventListener('pointerenter',()=>{timer=setTimeout(prepare,100);});
  control.addEventListener('pointerleave',leave);
  control.addEventListener('focusin',prepare);
  control.addEventListener('focusout',()=>queueMicrotask(leave));
}

const recentOfficeKey='synchronous.lastLocalOfficeFile';
let libraryOfficeCandidate;
function rememberLocalOfficeFile(file) {
  if (!canPrepareOfficeFile(file)) return;
  try {sessionStorage.setItem(recentOfficeKey,file.id);} catch {}
  try {localStorage.setItem(recentOfficeKey,file.id);} catch {}
}

// Only small, current local revisions can occupy a background worker. Never read a
// large stored binary just to discover its size while the user scrolls through files.
const officeSizes=new WeakMap();
const skippedOfficeFiles=new WeakMap();
function skipOfficePreload(file) {
  skippedOfficeFiles.set(file,officeTarget(file,!file.id));
}
function smallOfficeRevision(file) {
  if (!file.officeBlob) return true;
  let size=officeSizes.get(file);
  if (size?.key!==file.officeBlob) {
    const valid=officeStore('readonly',store=>store.get('size:'+file.officeBlob))
      .then(index=>index && index.bytes<=2*1024*1024).catch(()=>false);
    size={key:file.officeBlob,valid};
    officeSizes.set(file,size);
  }
  return size.valid;
}
async function prepareVisibleOfficeFiles() {
  if (window.betaAccount || !canRunOffice || activeEditor || !canPreloadWorkspace()) return;
  const version=++officePlanVersion;
  const modal=document.querySelector('dialog:modal');
  const inView=control=>control?.isConnected && (!modal || modal.contains(control));
  const intent=inView(officeIntent?.control) && officeIntent.control.matches(':hover,:focus-within') && officeIntent.file;
  const visible=[...visibleOfficeControls.entries()].filter(([el])=>inView(el));
  visible.sort(([a],[b])=>{
    if (a===b) return 0;
    return a.compareDocumentPosition(b)&Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1;
  });
  let recent;
  if (!modal && !libraryOfficeCandidate && view==='Home' && !folder) {
    try {
      const id=sessionStorage.getItem(recentOfficeKey) || localStorage.getItem(recentOfficeKey);
      recent=files.find(file=>file.id===id);
    } catch {}
  }
  const candidates=[intent,...visible.map(([,file])=>file),!modal && libraryOfficeCandidate,recent];
  const priorities=[];
  let next;
  for (const file of candidates) {
    if (!file || !canPrepareOfficeFile(file)) continue;
    const target=officeTarget(file,!file.id);
    if (priorities.some(t=>sameOfficeTarget(t,target)) || sameOfficeTarget(skippedOfficeFiles.get(file),target)
        || !(await smallOfficeRevision(file))) continue;
    if (version!==officePlanVersion || activeEditor || !canPreloadWorkspace()) return;
    priorities.push(target);
    if (!preparedOfficeEngine(target)) next ??=file;
    if (priorities.length===officePreloadLimit) break;
  }
  if (version!==officePlanVersion || activeEditor || !canPreloadWorkspace()) return;
  if (!next) {
    // With just one visible file, keep the spare engine ready for a different file or import.
    if (priorities.length && [...idleOfficeEngines].every(engine=>engine.snapshot))
      prepareOfficeEngine(true);
    return;
  }
  // Import serially and let a newly visible or explicitly targeted file replace an obsolete candidate.
  if ([...idleOfficeEngines].some(idle=>!idle.snapshot && priorities.some(t=>sameOfficeTarget(t,engineTarget(idle))))) return;
  prepareLocalOfficeSession(next,priorities);
}
