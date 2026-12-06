// Shared Draw uses the same vector objects as desktop Draw. Capture on the tile
// canvas, then insert one open path per gesture in the current collaborative view.
(() => {
  const ink = '#a8a8a8';
  const mime = 'application/x-openoffice-drawing;windows_formatname="Drawing Format"';
  const svgNS = 'http://www.w3.org/2000/svg';
  let layer, stroke, observer, pending = Promise.resolve(), lastError = '';
  const map = () => window.app?.map;
  const reply = (msgId, args) => map().fire('postMessage', {msgId, args});

  function documentPoint(x, y) {
    const doc = app.activeDocument;
    const local = doc.fileSize.constructor.fromCorePixels([x * app.dpiScale, y * app.dpiScale]);
    return doc.activeLayout.canvasToDocumentPoint(local);
  }

  function serializeStroke(points) {
    const xs = points.map(p => p.x), ys = points.map(p => p.y);
    const left = Math.min(...xs), top = Math.min(...ys);
    const width = Math.max(1, Math.max(...xs) - left), height = Math.max(1, Math.max(...ys) - top);
    const path = points.map((p,i) => (i ? 'L' : 'M') + (p.x-left) + ' ' + (p.y-top)).join(' ');
    // ODF dimensions use physical units. The live document reports twips (1/1440 inch).
    const xml = '<office:document office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.graphics" ' +
      'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
      'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">' +
      '<office:automatic-styles><style:style style:name="Pencil" style:family="graphic"><style:graphic-properties ' +
      'draw:stroke="solid" svg:stroke-width="0.5mm" svg:stroke-color="' + ink + '" draw:fill="none"/></style:style></office:automatic-styles>' +
      '<office:body><office:drawing><draw:page draw:name="Page"><draw:path draw:style-name="Pencil" svg:x="0in" svg:y="0in" ' +
      'svg:width="' + width/1440 + 'in" svg:height="' + height/1440 + 'in" svg:viewBox="0 0 ' + width + ' ' + height +
      '" svg:d="' + path + '"/></draw:page></office:drawing></office:body></office:document>';
    const data = new Blob([xml]);
    return {left, top, width, height, payload:new Blob([mime+'\n'+data.size.toString(16)+'\n',data,'\n'])};
  }

  async function insertStroke(points, part) {
    const editor = map(), clipboard = editor._clip;
    const {left, top, width, height, payload} = serializeStroke(points);
    const url = clipboard.getMetaURL();
    // Preserve this view's internal clipboard. The system clipboard is never accessed.
    const response = await fetch(url, {cache:'no-store', signal:AbortSignal.timeout(8000)});
    if (!response.ok) throw Error('Could not read the editor clipboard.');
    const previous = await response.blob();
    async function upload(blob) {
      const body = new FormData();
      body.append('file', blob);
      const result = await fetch(url, {method:'POST',body,signal:AbortSignal.timeout(8000)});
      if (!result.ok) throw Error('Could not insert the stroke.');
    }
    await upload(payload);
    try {
      if (editor.getCurrentPartNumber() !== part || !editor.isEditMode()) throw Error('The drawing page changed.');
      // Draw pastes at the centre of its reported visible area. Scope the
      // position to this insertion, then restore the view without scrolling.
      const restore = app.activeDocument.activeLayout.clientVisibleAreaMessage();
      await new Promise((resolve,reject) => {
        function done(event) {
          if (event.commandName !== '.uno:Paste') return;
          clearTimeout(timer); editor.off('commandresult',done); resolve();
        }
        const timer = setTimeout(() => {editor.off('commandresult',done); reject(Error('No confirmation from the editor.'));},8000);
        editor.on('commandresult',done);
        try {
          app.socket.sendMessage('clientvisiblearea x='+left+' y='+top+' width='+width+' height='+height);
          editor.sendUnoCommand('.uno:Paste');
        } finally {
          app.socket.sendMessage(restore);
        }
      });
    } finally {
      if (url === clipboard.getMetaURL()) await upload(previous);
    }
  }

  function sizeLayer() {
    if (!layer) return;
    const rect = app.sectionContainer.getCanvasBoundingClientRect();
    Object.assign(layer.style,{left:rect.left+'px',top:rect.top+'px',width:rect.width+'px',height:rect.height+'px'});
  }
  function sample(event) {
    if (!stroke || event.pointerId !== stroke.id) return;
    const {left,top} = layer.getBoundingClientRect();
    const samples = event.getCoalescedEvents?.();
    for (const e of samples?.length ? samples : [event]) {
      const doc = app.activeDocument, p = documentPoint(e.clientX-left,e.clientY-top);
      const size = doc.fileSize;
      const x = Math.round(Math.max(0,Math.min(size.x,p.x))), y = Math.round(Math.max(0,Math.min(size.y,p.y)));
      const last = stroke.points.at(-1);
      if (last && last.x === x && last.y === y) continue;
      // Bound very long single gestures without dropping their final point.
      if (stroke.points.length >= 4096) stroke.points = stroke.points.filter((_,i) => i%2===0);
      stroke.points.push({x,y});
      const point = layer.createSVGPoint();
      p.x=x;p.y=y;
      point.x = p.vX/app.dpiScale; point.y = p.vY/app.dpiScale;
      stroke.preview.points.appendItem(point);
      if (stroke.preview.points.numberOfItems > 4096) {
        for (let i=stroke.preview.points.numberOfItems-2;i>0;i-=2) stroke.preview.points.removeItem(i);
      }
    }
  }
  function start(event) {
    if (stroke || event.button !== 0 || !event.isPrimary) return;
    const rect = layer.getBoundingClientRect(), p = documentPoint(event.clientX-rect.left,event.clientY-rect.top);
    const size = app.activeDocument.fileSize;
    if (p.x<0 || p.y<0 || p.x>size.x || p.y>size.y) return;
    event.preventDefault();
    layer.focus({preventScroll:true});
    const preview = document.createElementNS(svgNS,'polyline');
    preview.setAttribute('fill','none'); preview.setAttribute('stroke',ink);
    preview.setAttribute('stroke-width',Math.max(1, 0.5*1440/25.4*app.twipsToPixels/app.dpiScale));
    preview.setAttribute('stroke-linecap','round'); preview.setAttribute('stroke-linejoin','round');
    layer.append(preview);
    stroke = {id:event.pointerId, points:[], preview, part:map().getCurrentPartNumber()};
    layer.setPointerCapture(event.pointerId);
    sample(event);
  }
  function finish(event) {
    if (!stroke || event.pointerId!==stroke.id) return;
    sample(event);
    const item = stroke; stroke = undefined;
    if (item.points.length<2) {item.preview.remove();return;}
    pending = pending.then(() => insertStroke(item.points,item.part)).catch(() => {
      lastError = 'The editor could not confirm this stroke. Check the drawing before trying again.';
      reply('UI_WorkspacePencil',{active:!!layer,error:lastError});
    }).finally(() => item.preview.remove());
  }
  function cancel(event) {
    if (event && event.pointerId!==stroke?.id) return;
    stroke?.preview.remove(); stroke = undefined;
  }
  function setActive(active) {
    if (!!layer === active) return;
    if (active) {
      layer = document.createElementNS(svgNS,'svg');
      layer.classList.add('workspace-pencil-layer');
      layer.setAttribute('tabindex','-1');
      layer.setAttribute('aria-label','Drawing canvas');layer.setAttribute('role','img');
      document.body.append(layer); sizeLayer();
      observer = new ResizeObserver(sizeLayer);observer.observe(app.sectionContainer.canvas);
      window.addEventListener('resize',sizeLayer);
      layer.addEventListener('pointerdown',start);layer.addEventListener('pointermove',sample);
      layer.addEventListener('pointerup',finish);layer.addEventListener('pointercancel',cancel);
      layer.addEventListener('lostpointercapture',cancel);
      map().sendUnoCommand('.uno:SelectObject');
      layer.focus({preventScroll:true});
    } else {
      cancel();observer.disconnect(); window.removeEventListener('resize',sizeLayer);
      layer.remove();layer = undefined;
    }
    reply('UI_WorkspacePencil',{active});
  }
  document.addEventListener('keydown',event => {
    if (layer && event.key==='Escape') {event.preventDefault();event.stopImmediatePropagation();setActive(false);map().focus();}
  },true);
  document.addEventListener('pointerdown',event => {
    if (layer && !layer.contains(event.target)) setActive(false);
  },true);
  window.addEventListener('message',event => {
    const editor = map();
    if (event.source!==window.parent || event.origin!==editor?.wopi?.PostMessageOrigin || editor.getDocType()!=='drawing') return;
    let msg;try {msg=typeof event.data==='string'?JSON.parse(event.data):event.data;}catch {return;}
    if (msg?.MessageId==='Workspace_Pencil_Query' && editor.isEditMode()) reply('UI_WorkspacePencil',{active:!!layer});
    if (msg?.MessageId==='Workspace_Pencil_Toggle' && editor.isEditMode()) setActive(!layer);
    if (msg?.MessageId==='Workspace_Pencil_Flush') pending.then(() => {
      reply('UI_WorkspacePencilFlushed',{receipt:msg.Values.receipt,error:lastError});lastError='';
    });
  });
})();
