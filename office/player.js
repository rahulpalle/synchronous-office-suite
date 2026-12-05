// Render the current Impress model, including unsaved slides and drawing objects.
const showPlayer = document.getElementById('slide-player');
const showImage = document.getElementById('slide-image');
const showProgress = document.getElementById('slide-progress');
const showNotes = document.getElementById('slide-notes');
const animatedView = document.getElementById('animated-view');
let showSequence = 0, showIndex = 0, showCount = 0, slideUrl;
let rehearsal, advanceTimer, clockTimer;
const clockLabel=document.getElementById('rehearsal-clock');
const keepTimings=document.getElementById('keep-timings');
function recordSlideTime() {
  if (rehearsal?.started===undefined) return;
  rehearsal.times.set(rehearsal.page,Math.max(.1,(performance.now()-rehearsal.started)/1000));
  rehearsal.started=undefined;
}
function requestSlide(index, current = false, detectAnimations = false) {
  if (showCount && (index < 0 || index >= showCount)) return;
  recordSlideTime();
  clearTimeout(advanceTimer);
  showIndex = index;
  showProgress.textContent = 'Rendering slide…';
  officeThread.postMessage({kind:'render-slide',sequence:++showSequence,index,current,detectAnimations,width:Math.round(screen.width * devicePixelRatio)});
}
function startSlideShow(current, detectAnimations = true, rehearse = false) {
  if(rehearse){
    rehearsal={times:new Map()};
    clockLabel.hidden=false;clockLabel.textContent='0:00';
    keepTimings.hidden=false;keepTimings.disabled=true;
    clockTimer=setInterval(()=>{
      if(rehearsal?.started===undefined) return;
      const seconds=Math.floor((performance.now()-rehearsal.started)/1000);
      clockLabel.textContent=Math.floor(seconds/60)+':'+String(seconds%60).padStart(2,'0');
    },250);
  }
  showPlayer.hidden = false;
  showPlayer.focus();
  showPlayer.requestFullscreen?.().catch(() => {});
  showCount = 0;
  document.getElementById('show-number').textContent='';
  document.getElementById('show-prev').disabled=true;
  document.getElementById('show-next').disabled=true;
  requestSlide(0,current,detectAnimations);
}
function startAnimatedShow() {
  showPlayer.hidden = false;
  showPlayer.classList.add('animated');
  showPlayer.focus();
  showPlayer.requestFullscreen?.().catch(() => {});
  showProgress.textContent = 'Preparing animated presentation…';
  officeThread.postMessage({ kind: 'animated-show', sequence: ++showSequence });
}
async function receiveAnimatedShow(data) {
  const path = '/tmp/' + data.output;
  try {
    if (data.sequence !== showSequence) return;
    const doc = new DOMParser().parseFromString(FS.readFile(path,{encoding:'utf8'}), 'image/svg+xml');
    if (data.automatic && !doc.querySelector('#presentation-animations [*|targetElement]')) {
      requestSlide(data.index);
      return;
    }
    showPlayer.classList.add('animated');
    if (data.index) {
      const meta = doc.getElementById('ooo:meta_slides');
      meta?.setAttributeNS(meta.lookupNamespaceURI('ooo'),'ooo:start-slide-number',String(data.index));
    }
    // Only the playback program shipped in the pinned engine may run. The slide
    // content runs in an opaque, sandboxed frame without access to the workspace.
    const program = doc.querySelector('script');
    if (!program || doc.querySelector('parsererror')) throw Error();
    const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(program.textContent));
    if (btoa(String.fromCharCode(...new Uint8Array(hash))) !== 'C1jBqclJkvMd/Lr+Tzadn/wqZ6zFXWVDuo7ryc44FYc=') throw Error();
    for (const item of doc.querySelectorAll('*')) {
      if (item.localName === 'foreignObject' || (item.localName === 'script' && item !== program)) {
        item.remove(); continue;
      }
      for (const attribute of [...item.attributes]) {
        if (/^on/i.test(attribute.localName) || (attribute.localName === 'href' &&
            (item === program || !/^(#|data:image\/)/i.test(attribute.value)))) item.removeAttributeNode(attribute);
      }
    }
    if (data.sequence !== showSequence || showPlayer.hidden) return;
    // Adapt the verified renderer to an XHTML container with its own restrictive
    // policy. Its document uses separate SVG and HTML namespaces.
    program.textContent = adaptPlaybackProgram(program.textContent);
    const policy = "default-src 'none'; script-src 'sha256-FD9nGupVPs20ehr7vizb4bta297loreaSxo579zh9Wo='; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'";
    const svg = new XMLSerializer().serializeToString(doc.documentElement);
    const page = '<html xmlns="http://www.w3.org/1999/xhtml"><head><meta http-equiv="Content-Security-Policy" content="' + policy +
      '"/><style>html,body,body>svg{margin:0;width:100%;height:100%;display:block;background:#080808}</style></head><body>' + svg + '</body></html>';
    slideUrl = URL.createObjectURL(new Blob([page],{type:'application/xhtml+xml'}));
    animatedView.onload = () => { showProgress.textContent = ''; animatedView.focus(); };
    animatedView.hidden = false;
    animatedView.src = slideUrl;
  } catch {
    if (data.sequence !== showSequence) return;
    if (data.automatic) {
      showPlayer.classList.remove('animated');
      requestSlide(data.index);
    } else showProgress.textContent = 'Animated playback is unavailable for this deck. Use Present with notes.';
  } finally { FS.unlink(path); }
}
function finishShow() {
  if (showPlayer.hidden) return;
  clearTimeout(advanceTimer);clearInterval(clockTimer);
  rehearsal=undefined;clockLabel.hidden=true;keepTimings.hidden=true;
  ++showSequence;
  showPlayer.hidden = true;
  showPlayer.classList.remove('blacked-out','animated');
  animatedView.hidden = true;
  animatedView.onload = null;
  animatedView.removeAttribute('src');
  showNotes.hidden = true;
  document.getElementById('show-notes').setAttribute('aria-pressed','false');
  if (document.fullscreenElement === showPlayer) document.exitFullscreen().catch(() => {});
  showImage.removeAttribute('src');
  if (slideUrl) URL.revokeObjectURL(slideUrl);
  slideUrl = undefined;
  canvas.focus();
}
function receiveShowSlide(data) {
  if (data.kind === 'show-failed') {
    if (data.sequence === showSequence) showProgress.textContent = 'Could not render this slide.';
    return;
  }
  const path = '/tmp/' + data.output;
  try {
    if (data.sequence !== showSequence || showPlayer.hidden) return;
    const next = URL.createObjectURL(new Blob([FS.readFile(path)],{type:'image/png'}));
    if (slideUrl) URL.revokeObjectURL(slideUrl);
    slideUrl = next;
    showProgress.textContent = '';
    showImage.src = next;
    showImage.alt = 'Slide ' + (data.index + 1);
    showImage.className = '';
    void showImage.offsetWidth;
    if (data.effect) showImage.classList.add('show-' + data.effect);
    showIndex = data.index; showCount = data.count;
    if(rehearsal){
      rehearsal.page=data.pageIndex;rehearsal.started=performance.now();
      clockLabel.textContent='0:00';keepTimings.disabled=false;
    }else if(Number.isFinite(data.advanceAfter) && data.advanceAfter>=0){
      advanceTimer=setTimeout(advanceSlide, Math.max(100,data.advanceAfter*1000));
    }
    showNotes.textContent = data.notes.trim() || 'No speaker notes for this slide.';
    document.getElementById('show-prev').disabled = showIndex === 0;
    document.getElementById('show-next').disabled = showIndex >= showCount - 1;
    document.getElementById('show-number').textContent = (showIndex + 1) + ' / ' + showCount;
  } finally { FS.unlink(path); }
}
document.getElementById('show-exit').onclick = finishShow;
keepTimings.onclick=()=>{
  if(!rehearsal) return;
  recordSlideTime();
  officeThread.postMessage({kind:'rehearsal-timings',times:[...rehearsal.times]});
  finishShow();
};
document.getElementById('show-prev').onclick = () => requestSlide(showIndex - 1);
document.getElementById('show-next').onclick = () => requestSlide(showIndex + 1);
document.getElementById('show-full').onclick = () => showPlayer.requestFullscreen?.().catch(() => {});
document.getElementById('show-notes').onclick = event => {
  showNotes.hidden = !showNotes.hidden;
  event.currentTarget.setAttribute('aria-pressed',String(!showNotes.hidden));
};
function advanceSlide() {
  if (!showCount) return;
  if (showIndex + 1 === showCount && rehearsal){
    recordSlideTime();
    showProgress.textContent='Rehearsal complete. Keep timings to apply them to this deck.';
    keepTimings.focus();
  }else if (showIndex + 1 === showCount) finishShow();
  else requestSlide(showIndex + 1);
}
showImage.onclick = advanceSlide;
showPlayer.onkeydown = event => {
  if (event.key === 'Escape') finishShow();
  else if (showPlayer.classList.contains('animated')) return;
  else if (['ArrowRight','ArrowDown','PageDown'].includes(event.key) || (event.key === ' ' && event.target.tagName !== 'BUTTON')) advanceSlide();
  else if (['ArrowLeft','ArrowUp','PageUp'].includes(event.key)) requestSlide(showIndex - 1);
  else if (event.key === 'Home') requestSlide(0);
  else if (event.key === 'End') requestSlide(showCount - 1);
  else if (event.key.toLowerCase() === 'b') showPlayer.classList.toggle('blacked-out');
  else return;
  event.preventDefault();
};
document.addEventListener('fullscreenchange', () => {
  if (!document.fullscreenElement && !showPlayer.hidden) finishShow();
});
