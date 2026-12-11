function canPreloadWorkspace() {
  const network=navigator.connection;
  return !document.hidden && location.protocol!=='file:' && !network?.saveData &&
    !['slow-2g','2g'].includes(network?.effectiveType);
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
      prepareRecentOfficeFile();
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

function warmOfficeOnIntent(control,file) {
  if (!officeDefaults[file?.type]) return;
  let timer;
  const prepare=()=>{clearTimeout(timer);prepareLocalOfficeSession(file);};
  control.addEventListener('pointerenter',()=>{timer=setTimeout(prepare,100);});
  control.addEventListener('pointerleave',()=>clearTimeout(timer));
  control.addEventListener('focusin',prepare);
}

const recentOfficeKey='synchronous.lastLocalOfficeFile';
let libraryOfficeCandidate;
function rememberLocalOfficeFile(file) {
  if (!canPrepareOfficeFile(file)) return;
  try {sessionStorage.setItem(recentOfficeKey,file.id);} catch {}
  try {localStorage.setItem(recentOfficeKey,file.id);} catch {}
}

async function prepareRecentOfficeFile() {
  if (window.betaAccount || !canRunOffice || idleOfficeEngine?.prepared || idleOfficeEngine?.snapshot) return;
  try {
    const id=sessionStorage.getItem(recentOfficeKey) || localStorage.getItem(recentOfficeKey);
    const recent=files.find(item=>item.id===id);
    const file=libraryOfficeCandidate && (recent?.type!==libraryOfficeCandidate.type || !canPrepareOfficeFile(recent))
      ? libraryOfficeCandidate : recent;
    if (!canPrepareOfficeFile(file)) return;
    if (file.officeBlob) {
      const size=await officeStore('readonly',store=>store.get('size:'+file.officeBlob));
      if (!size || size.bytes>2*1024*1024) return;
    }
    if (!idleOfficeEngine?.prepared && !idleOfficeEngine?.snapshot) prepareLocalOfficeSession(file);
  } catch { /* The normal open path can still read the file on demand. */ }
}
