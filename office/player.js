// Render the current Impress model, including unsaved slides and drawing objects.
const showPlayer = document.getElementById('slide-player');
const showImage = document.getElementById('slide-image');
const showProgress = document.getElementById('slide-progress');
const showNotes = document.getElementById('slide-notes');
const animatedView = document.getElementById('animated-view');
let showSequence = 0, showIndex = 0, showCount = 0, slideUrl;
let rehearsal, advanceTimer, clockTimer;
let audioShow=0,slideTracks=[],audioIndex=-1,narrationUrl;
const narrationPlayer=document.getElementById('slide-narration');
function stopSlideNarration(){
  audioIndex=-1;narrationPlayer.pause();narrationPlayer.removeAttribute('src');narrationPlayer.hidden=true;
  if(narrationUrl)URL.revokeObjectURL(narrationUrl);narrationUrl=null;
}
function playSlideNarration(){
  const clip=slideTracks[audioIndex];if(!clip || narrationUrl)return;
  narrationUrl=URL.createObjectURL(clip);narrationPlayer.src=narrationUrl;narrationPlayer.hidden=false;
  narrationPlayer.play().catch(()=>{});
}
const clockLabel=document.getElementById('rehearsal-clock');
const keepTimings=document.getElementById('keep-timings');
const recordSlidesButton=document.getElementById('record-slides');
const recordOptions=document.getElementById('slide-record-options');
const laserButton=document.getElementById('show-laser');
const laserDot=document.getElementById('laser-dot');
let laserPosition;
function hideLaser(){
  laserPosition=undefined;
  laserDot.hidden=true;
}
laserButton.onclick=()=>{
  const active=showPlayer.classList.toggle('laser-active');
  laserButton.setAttribute('aria-pressed',String(active));
  hideLaser();
};
function pointAtSlide(event){
  if(!showPlayer.classList.contains('laser-active') || !showImage.naturalWidth)return;
  const box=showImage.getBoundingClientRect();
  const scale=Math.min(box.width/showImage.naturalWidth,box.height/showImage.naturalHeight);
  const width=showImage.naturalWidth*scale,height=showImage.naturalHeight*scale;
  const x=(event.clientX-box.left-(box.width-width)/2)/width;
  const y=(event.clientY-box.top-(box.height-height)/2)/height;
  if(x<0 || x>1 || y<0 || y>1)return hideLaser();
  laserPosition={x,y};
  const player=showPlayer.getBoundingClientRect();
  laserDot.style.left=(event.clientX-player.left)+'px';
  laserDot.style.top=(event.clientY-player.top)+'px';
  laserDot.hidden=false;
}
showImage.addEventListener('pointermove',pointAtSlide);
showImage.addEventListener('pointerdown',pointAtSlide);
showImage.addEventListener('pointerleave',hideLaser);
showImage.addEventListener('pointercancel',hideLaser);
showImage.addEventListener('pointerup',event=>{if(event.pointerType!=='mouse')hideLaser();});
window.addEventListener('resize',hideLaser);
let slideCapture, chooseRecordingOnLoad=false;
const canRecordSlides=Boolean(window.MediaRecorder && HTMLCanvasElement.prototype.captureStream);

function stopSlideCapture() {
  const capture=slideCapture;
  if (!capture) return;
  slideCapture=undefined;
  clearInterval(capture.timer);
  if (capture.recorder && capture.recorder.state!=='inactive') capture.recorder.stop();
  capture.stream?.getTracks().forEach(track=>track.stop());
  recordSlidesButton.textContent='Record slides';
  recordSlidesButton.removeAttribute('aria-pressed');
}
recordSlidesButton.onclick=()=>{
  if (slideCapture) return stopSlideCapture();
  const form=recordOptions.querySelector('form');
  form.reset();form.querySelector('[role=status]').textContent='';
  recordOptions.showModal();
};
recordOptions.querySelector('[name=cancel]').onclick=()=>recordOptions.close();
recordOptions.onclose=()=>{if (slideCapture && !slideCapture.recorder) stopSlideCapture();};
recordOptions.querySelector('form').onsubmit=async event=>{
  event.preventDefault();
  if(slideCapture) return;
  const form=event.currentTarget, capture={};
  slideCapture=capture;
  const status=form.querySelector('[role=status]');
  try {
    const surface=document.createElement('canvas');
    const scale=Math.min(1,1920/showImage.naturalWidth,1080/showImage.naturalHeight);
    surface.width=2*Math.max(1,Math.round(showImage.naturalWidth*scale/2));
    surface.height=2*Math.max(1,Math.round(showImage.naturalHeight*scale/2));
    const ctx=surface.getContext('2d');
    function paint(){
      if(!showImage.complete || !showImage.naturalWidth) return;
      ctx.fillStyle='black';ctx.fillRect(0,0,surface.width,surface.height);
      if(showPlayer.classList.contains('blacked-out')) return;
      const factor=Math.min(surface.width/showImage.naturalWidth,surface.height/showImage.naturalHeight);
      const w=showImage.naturalWidth*factor,h=showImage.naturalHeight*factor;
      ctx.drawImage(showImage,(surface.width-w)/2,(surface.height-h)/2,w,h);
      if(laserPosition){
        ctx.beginPath();
        ctx.arc((surface.width-w)/2+w*laserPosition.x,(surface.height-h)/2+h*laserPosition.y,Math.max(4,w*.005),0,Math.PI*2);
        ctx.fillStyle='#ee3545';ctx.fill();ctx.lineWidth=Math.max(1,w*.0014);ctx.strokeStyle='white';ctx.stroke();
      }
    }
    capture.stream=surface.captureStream(10);
    if(form.elements.narration.checked){
      status.textContent='Waiting for microphone access…';
      const mic=await navigator.mediaDevices.getUserMedia({audio:true});
      if(slideCapture!==capture || !recordOptions.open){
        mic.getTracks().forEach(track=>track.stop());
        return;
      }
      for(const track of mic.getAudioTracks())capture.stream.addTrack(track);
    }
    const mime=['video/webm;codecs=vp8,opus','video/webm','video/mp4'].find(t=>MediaRecorder.isTypeSupported(t));
    const recorder=new MediaRecorder(capture.stream,mime?{mimeType:mime}:undefined);
    capture.recorder=recorder;
    const chunks=[];
    let bytes=0;
    recorder.ondataavailable=event=>{
      if(event.data.size){chunks.push(event.data);bytes+=event.data.size;}
      if(bytes>=256*1024*1024 && slideCapture===capture){
        stopSlideCapture();
        showProgress.textContent='Recording saved at the 256 MB limit.';
      }
    };
    recorder.onstop=()=>{
      if(slideCapture===capture) stopSlideCapture();
      if(!chunks.length) return;
      const url=URL.createObjectURL(new Blob(chunks,{type:recorder.mimeType}));
      const link=document.createElement('a');
      link.href=url;link.download='Slide recording '+new Date().toISOString().replace(/[:.]/g,'-')+
        (recorder.mimeType.includes('mp4')?'.mp4':'.webm');
      link.click();setTimeout(()=>URL.revokeObjectURL(url),60000);
    };
    recorder.onerror=()=>{showProgress.textContent='The browser stopped recording.';};
    recorder.start(1000);paint();capture.timer=setInterval(paint,100);
    recordSlidesButton.textContent='Stop recording';recordSlidesButton.setAttribute('aria-pressed','true');
    recordOptions.close();
  }catch(error){
    if(slideCapture!==capture)return;
    stopSlideCapture();
    status.textContent=error.name==='NotAllowedError'?'Microphone access was denied. Allow access or record without narration.':error.message;
  }
};
showImage.addEventListener('load',()=>{
  recordSlidesButton.hidden=!canRecordSlides || Boolean(rehearsal);
  if(chooseRecordingOnLoad && !showPlayer.hidden && !recordSlidesButton.hidden){
    chooseRecordingOnLoad=false;
    recordSlidesButton.click();
  }
});
function recordSlideTime() {
  if (rehearsal?.started===undefined) return;
  rehearsal.times.set(rehearsal.page,Math.max(.1,(performance.now()-rehearsal.started)/1000));
  rehearsal.started=undefined;
}
function requestSlide(index, current = false, detectAnimations = false) {
  if (showCount && (index < 0 || index >= showCount)) return;
  hideLaser();stopSlideNarration();
  recordSlideTime();
  clearTimeout(advanceTimer);
  showIndex = index;
  showProgress.textContent = 'Rendering slide…';
  officeThread.postMessage({kind:'render-slide',sequence:++showSequence,index,current,detectAnimations,width:Math.round(screen.width * devicePixelRatio)});
}
function startSlideShow(current, detectAnimations = true, rehearse = false, record = false) {
  chooseRecordingOnLoad=record;slideTracks=[];stopSlideNarration();
  if(documentName==='document.pptx')officeThread.postMessage({kind:'presentation-audio',show:++audioShow});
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
// Impress's SVG player handles position keyframes but skips animateMotion nodes.
function prepareSvgMotion(doc){
  const motions=Array.from(doc.getElementsByTagNameNS('*','animateMotion'));
  for(const motion of motions){
    const data=Array.from(motion.attributes).find(a=>a.localName==='path')?.value;
    if(!data || data.length>8192)continue;
    const path=document.createElementNS('http://www.w3.org/2000/svg','path');
    path.setAttribute('d',data);
    const length=path.getTotalLength();
    if(!Number.isFinite(length) || length<=0)continue;
    const samples=Array.from({length:61},(_,i)=>path.getPointAtLength(length*i/60));
    const smil=motion.lookupNamespaceURI('smil'),anim=motion.namespaceURI;
    const group=doc.createElementNS(anim,'anim:par');
    for(const a of motion.attributes)if(a.namespaceURI===smil && ['begin','end','repeatCount','autoReverse','fill'].includes(a.localName))group.setAttributeNS(smil,a.name,a.value);
    for(const axis of ['x','y']){
      const node=doc.createElementNS(anim,'anim:animate');
      for(const a of motion.attributes)if(a.namespaceURI===smil && ['dur','targetElement','fill'].includes(a.localName))node.setAttributeNS(smil,a.name,a.value);
      node.setAttributeNS(smil,'smil:attributeName',axis);
      node.setAttributeNS(smil,'smil:values',samples.map(p=>axis+'+('+p[axis].toFixed(7)+')').join(';'));
      node.setAttributeNS(smil,'smil:keyTimes',samples.map((_,i)=>(i/60).toFixed(7)).join(';'));
      group.append(node);
    }
    motion.replaceWith(group);
  }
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
    prepareSvgMotion(doc);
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
  ++audioShow;slideTracks=[];stopSlideNarration();
  if(recordOptions.open)recordOptions.close();
  chooseRecordingOnLoad=false;
  stopSlideCapture();recordSlidesButton.hidden=true;
  clearTimeout(advanceTimer);clearInterval(clockTimer);
  rehearsal=undefined;clockLabel.hidden=true;keepTimings.hidden=true;
  ++showSequence;
  showPlayer.hidden = true;
  showPlayer.classList.remove('blacked-out','animated');
  if(showPlayer.classList.contains('laser-active'))laserButton.click();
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
    showIndex = data.index; showCount = data.count;audioIndex=data.pageIndex;playSlideNarration();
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
showImage.onclick = () => {if(!showPlayer.classList.contains('laser-active'))advanceSlide();};
showPlayer.onkeydown = event => {
  if(recordOptions.open) return;
  if (event.key === 'Escape') finishShow();
  else if (showPlayer.classList.contains('animated')) return;
  else if (['ArrowRight','ArrowDown','PageDown'].includes(event.key) || (event.key === ' ' && event.target.tagName !== 'BUTTON')) advanceSlide();
  else if (['ArrowLeft','ArrowUp','PageUp'].includes(event.key)) requestSlide(showIndex - 1);
  else if (event.key === 'Home') requestSlide(0);
  else if (event.key === 'End') requestSlide(showCount - 1);
  else if (event.key.toLowerCase() === 'b') showPlayer.classList.toggle('blacked-out');
  else if (event.key.toLowerCase() === 'l' && !event.ctrlKey && !event.metaKey && !event.altKey) laserButton.click();
  else return;
  event.preventDefault();
};
document.addEventListener('fullscreenchange', () => {
  if (!document.fullscreenElement && !showPlayer.hidden) finishShow();
});
