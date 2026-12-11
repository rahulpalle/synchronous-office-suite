// Grid thumbnails are read-only. Only visible cards read Office packages.
const libraryPreviews = (() => {
  const pending = new Map();
  const queue = [];
  const revisions = new Map();
  let working = 0;
  let generation = 0;
  let lifecycle = new AbortController();
  const shortDate = new Intl.DateTimeFormat(undefined, {month:'short',day:'numeric'});
  // Viewing history is personal to this browser and does not modify the file or its edit date.
  function openedKey(id) {
    return 'synchronous.opened.' + (window.betaAccount?.id || 'local') + '.' + id;
  }
  function recordOpen(id) {
    try { localStorage.setItem(openedKey(id), String(Date.now())); } catch { /* Storage can be full. */ }
  }
  function refreshPeople(rows = document.querySelectorAll('.library-card-footer')) {
    const name = workspaceStorage.getItem(displayNameKey) || window.betaAccount?.email || 'You';
    const profile = $('sidebar-profile-avatar');
    for (const row of rows) {
      const person = row.querySelector('.library-card-person');
      person.textContent = person.title = name;
      row.querySelector('.sidebar-profile-avatar').replaceChildren(profile?.firstChild?.cloneNode(true) || outlineIcon('profile'));
    }
  }
  function footer(file) {
    let opened;
    try { opened = Number(localStorage.getItem(openedKey(file.id))); } catch { /* Use the file timestamp. */ }
    const ownView = opened && !file.trash;
    const stamp = new Date(ownView ? opened : libraryFileTime(file));
    const row = element('span','','library-card-footer');
    const avatar = element('span','','sidebar-profile-avatar');
    avatar.setAttribute('aria-hidden','true');
    const byline=element('span','','library-card-byline');
    byline.append(element('span','','library-card-person'));
    row.append(avatar,byline);
    if (stamp.valueOf() && Number.isFinite(stamp.valueOf())) {
      const formatted=shortDate.format(stamp);
      const time = element('time',formatted);
      time.dateTime = stamp.toISOString();
      time.title = date.format(stamp);
      byline.append(element('span','·'),time);
    }
    refreshPeople([row]);
    return row;
  }
  const observer = new IntersectionObserver(entries => {
    for (const {target,isIntersecting} of entries) {
      if (!isIntersecting || !pending.has(target)) continue;
      queue.push([target,pending.get(target)]);
      observer.unobserve(target);
      pending.delete(target);
    }
    drain();
  }, {rootMargin:'120px'});

  function reset() {
    generation++;
    lifecycle.abort();
    lifecycle = new AbortController();
    observer.disconnect();
    pending.clear();
    queue.length = 0;
  }

  function drain() {
    while (working < 2 && queue.length) {
      const [host,file] = queue.shift();
      if (!host.isConnected || !host.getClientRects().length) continue;
      const ticket = generation;
      working++;
      load(file,lifecycle.signal).then(preview => {
        if (ticket !== generation || !host.isConnected) return;
        host.replaceChildren(preview || emptyPage(file));
      }).catch(() => {
        if (ticket === generation && host.isConnected && !host.childElementCount)
          host.append(emptyPage(file, 'Preview unavailable'));
      }).finally(() => { working--; drain(); });
    }
  }

  function textPage(text) {
    if (!text?.trim()) return;
    return element('span',text.trim().slice(0,600),'grid-text-page');
  }

  const sheetPreviewRows = 12;
  const sheetPreviewColumns = 8;

  function sheetPage(rows) {
    if (!rows?.some(row=>row?.some(value=>String(value ?? '').trim()))) return;
    const page=element('span','','grid-sheet-page');
    const visible=rows.slice(0,sheetPreviewRows);
    const columns=Math.min(sheetPreviewColumns,visible.reduce((count,row)=>Math.max(count,row?.length || 0),4));
    page.style.setProperty('--columns',columns);
    for (const [index,row] of visible.entries()) {
      for (let col=0;col<columns;col++) page.append(element('span',String(row?.[col] ?? '').slice(0,60),index===0?'grid-sheet-heading':''));
    }
    return page;
  }

  function excerpt(file) {
    switch (file.type) {
      case 'Slide': {
        const [heading,...lines]=(file.officeExcerpt || '').trim().split(/\r?\n/);
        if (heading) return slideMiniature([heading,lines.slice(0,3).join('\n')]);
        break;
      }
      case 'Sheet': return sheetPage(file.officeSheetPreview);
      case 'Doc': return docPage({content:file.officeExcerpt || ''});
      case 'Drawing': return textPage(file.officeExcerpt);
    }
  }

  function emptyPage(file, message) {
    return element('span',message || (isContainer(file) ? 'No items yet' : 'Empty ' + file.type.toLowerCase()), 'grid-empty');
  }

  function containerPage(file) {
    const page = element('span','','grid-item-list');
    const children = files.filter(item=>item.parent===file.id && !item.trash).slice(0,5);
    for (const child of children) {
      const row = element('span');
      row.append(icon(child.type),element('span', child.name));
      page.append(row);
    }
    for (const task of (file.tasks || []).slice(0,5-children.length)) {
      const row = element('span');
      row.append(outlineIcon('form'),element('span',task.title));
      page.append(row);
    }
    return page.childElementCount ? page : null;
  }

  // Typeset at page size, then scale both axes together. The tile clips the bottom of a long page.
  function paperThumbnail(content, width = 816, height = 1056) {
    const namespace = 'http://www.w3.org/2000/svg';
    const paper = document.createElementNS(namespace, 'svg');
    paper.classList.add('grid-paper');
    paper.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
    paper.setAttribute('preserveAspectRatio', 'xMidYMin meet');
    const page = document.createElementNS(namespace, 'foreignObject');
    page.setAttribute('width', String(width));
    page.setAttribute('height', String(height));
    content.className = 'grid-doc-page';
    page.append(content);
    paper.append(page);
    return paper;
  }

  function docPage(file) {
    const content = typeof file.content==='string' ? file.content.slice(0,3200) : {html:file.content?.html?.slice(0,32000)};
    const page = documentContent({content});
    if (!page.textContent.trim() && !page.querySelector('hr,table')) return;
    for (const link of page.querySelectorAll('a')) link.removeAttribute('href');
    return paperThumbnail(page);
  }

  async function reportPage(report) {
    const page = report?.pages?.[0];
    const visual = page?.visuals?.[0];
    if (!visual) return sheetPage([report?.columns || [],...(report?.rows || []).slice(0,5)]);
    const preview = element('span','','grid-report-page');
    preview.append(element('strong',chartTitle(visual,report)));
    const points = chartGroups(report,visual,chartFilteredRows(report,page));
    if (visual.kind==='kpi') {
      preview.append(element('b',chartFormat(points[0]?.value,visual.format)));
    } else if (visual.kind==='table') {
      const table = sheetPage([[visual.x || 'Category',visual.y || 'Rows'],...points.slice(0,5).map(p=>[p.x,chartFormat(p.value,visual.format)])]);
      if (table) preview.append(table);
    } else if (points.length && !reportPlotIssue(visual,points)) {
      const engine = await chartLibrary('plot');
      const plot = engine.init(null,null,{renderer:'svg',ssr:true,width:440,height:245});
      try {
        plot.setOption({...reportPlotOption(visual,points),animation:false});
        const image = element('img');
        image.alt = '';
        image.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(plot.renderToSVGString());
        preview.append(image);
      } finally { plot.dispose(); }
    }
    return preview;
  }

  function localPage(file) {
    if (isContainer(file)) return containerPage(file);
    switch (file.type) {
      case 'Slide': {
        const first=file.content?.[0];
        if (Array.isArray(first)) return slideMiniature(first,slideBrandLogo(file.slideBrand?.logo));
        break;
      }
      case 'Sheet': {
        if (file.responseSourceForm) return linkedFormRows(file).then(sheetPage);
        if (!file.content) return;
        const sheets=workbookSheets(file.content) || [];
        const first=sheets.find(sheet=>!sheet.hidden);
        if (!first?.rows?.length) return;
        const hasFormula=first.rows.slice(0,sheetPreviewRows).some(row=>row.slice(0,sheetPreviewColumns).some(v=>typeof v==='string' && v.startsWith('=')));
        return sheetPage(hasFormula ? evaluateSheet(first.rows,sheets,first.name) : first.rows);
      }
      case 'Doc': return docPage(file);
      case 'Drawing': if (Array.isArray(file.content) && file.content.length) return drawingSvg(file.content); break;
      case 'Note': {
        const page=element('span','','grid-note-page');
        const text=textPage(noteText(file));
        if (text) page.append(text);
        if (file.note?.sketch?.length) page.append(drawingSvg(file.note.sketch));
        return page.childElementCount ? page : null;
      }
      case 'Chat': {
        const messages=element('span','','grid-chat-page');
        for (const message of (Array.isArray(file.content)?file.content:[]).slice(-4)) {
          const text=messageText(message);
          if (text) messages.append(element('span',text.slice(0,240),message.role==='assistant'?'grid-chat-reply':'grid-chat-message'));
        }
        return messages.childElementCount ? messages : null;
      }
      case 'Form': {
        const page=element('span','','grid-form-page');
        if (file.content?.description) page.append(element('span',file.content.description));
        for (const field of (file.content?.fields || file.content?.questions || []).slice(0,4)) {
          page.append(element('strong',typeof field==='string'?field:field.label));
          if (field.options?.length) page.append(element('small',field.options.join(' · ')));
          else page.append(element('span','','grid-form-line'));
        }
        return page.childElementCount ? page : null;
      }
      case 'Chart': return reportPage(file.content);
    }
  }

  function card(file) {
    const host=element('span','','library-card-preview');
    host.dataset.type=file.type;
    host.setAttribute('aria-hidden','true');
    pending.set(host,file);
    observer.observe(host);
    return host;
  }

  // Inspect only the members needed to paint a cover, never external relationships.
  function relatedPath(base,rels,id) {
    if (!id) return;
    const rel=Array.from(rels?.getElementsByTagNameNS('*','Relationship') || []).find(r=>r.getAttribute('Id')===id);
    if (!rel || rel.getAttribute('TargetMode')==='External') return;
    const url=new URL(rel.getAttribute('Target'),'https://package.invalid/'+base);
    if (url.origin==='https://package.invalid') return url.pathname.slice(1);
  }

  async function picture(archive,path,limit) {
    if (!path) return;
    const blob=await archive.read(path,limit);
    if (!blob) return;
    const bytes=new Uint8Array(await blob.slice(0,8).arrayBuffer());
    const png=[137,80,78,71,13,10,26,10].every((n,i)=>bytes[i]===n);
    const jpeg=bytes[0]===255 && bytes[1]===216 && bytes[2]===255;
    if (!png && !jpeg) return;
    const img=element('img');
    img.alt='';
    img.src='data:image/'+(png?'png':'jpeg')+';base64,'+await fileBase64(blob);
    try { await img.decode(); return img; } catch { return; }
  }

  async function slidePage(archive) {
    const main='ppt/presentation.xml';
    const doc=await officeArchiveXml(archive,main);
    const id=doc?.getElementsByTagNameNS('*','sldId')[0]?.getAttributeNS(officeRelationships,'id');
    if (!id) {
      const odp=await officeArchiveXml(archive,'content.xml');
      const page=odp?.getElementsByTagNameNS('*','page')[0];
      const lines=Array.from(page?.getElementsByTagNameNS('*','p') || [],p=>p.textContent);
      return lines.length ? slideMiniature([lines[0],lines.slice(1,5).join('\n')]) : null;
    }
    const path=relatedPath(main,await officeArchiveXml(archive,'ppt/_rels/presentation.xml.rels'),id);
    if (!path) return;
    const slide=await officeArchiveXml(archive,path);
    const tree=slide?.getElementsByTagNameNS('*','spTree')[0];
    if (!tree) return;
    const size=doc.getElementsByTagNameNS('*','sldSz')[0];
    const width=Number(size?.getAttribute('cx')) || 12192000, height=Number(size?.getAttribute('cy')) || 6858000;
    const page=element('span','','grid-slide-scene');
    page.style.setProperty('--ratio',width/height);
    const color=node=>slideColor(node?.getElementsByTagNameNS('*','srgbClr')[0]?.getAttribute('val'));
    const background=color(slide.getElementsByTagNameNS('*','bgPr')[0]);
    if (background) page.style.backgroundColor='#'+background;
    const pathEnd=path.lastIndexOf('/')+1;
    let rels;
    const lines=[];
    for (const shape of Array.from(tree.children).slice(0,100)) {
      const props=Array.from(shape.children).find(n=>n.localName==='spPr');
      const transform=props?.getElementsByTagNameNS('*','xfrm')[0];
      const off=transform?.getElementsByTagNameNS('*','off')[0],ext=transform?.getElementsByTagNameNS('*','ext')[0];
      const paragraphs=Array.from(shape.getElementsByTagNameNS('*','p'),p=>p.textContent).filter(Boolean);
      lines.push(...paragraphs);
      if (!off || !ext) continue;
      let box;
      if (shape.localName==='pic') {
        const embed=shape.getElementsByTagNameNS('*','blip')[0]?.getAttributeNS(officeRelationships,'embed');
        rels ??= await officeArchiveXml(archive,path.slice(0,pathEnd)+'_rels/'+path.slice(pathEnd)+'.rels');
        box=await picture(archive,relatedPath(path,rels,embed),2*1024*1024);
      } else if (shape.localName==='sp') {
        const fill=color(Array.from(props.children).find(n=>n.localName==='solidFill'));
        if (!fill && !paragraphs.length) continue;
        box=element('span',paragraphs.join('\n').slice(0,750));
        if (fill) box.style.backgroundColor='#'+fill;
        const run=shape.getElementsByTagNameNS('*','rPr')[0];
        const ink=color(run);
        if (ink) box.style.color='#'+ink;
        const points=Number(run?.getAttribute('sz'))/100 || 20;
        box.style.fontSize=Math.min(18,points*12700/width*100)+'cqw';
        if (run?.getAttribute('b')==='1') box.style.fontWeight='700';
        const align=shape.getElementsByTagNameNS('*','pPr')[0]?.getAttribute('algn');
        box.style.textAlign=({ctr:'center',r:'right'})[align] || 'left';
      }
      if (!box) continue;
      box.style.left=Number(off.getAttribute('x'))/width*100+'%';
      box.style.top=Number(off.getAttribute('y'))/height*100+'%';
      box.style.width=Number(ext.getAttribute('cx'))/width*100+'%';
      box.style.height=Number(ext.getAttribute('cy'))/height*100+'%';
      page.append(box);
    }
    if (lines.length && !page.textContent.trim()) return slideMiniature([lines[0],lines.slice(1,5).join('\n')]);
    return page.childElementCount || background ? page : null;
  }

  async function openDrawing(archive) {
    const doc=await officeArchiveXml(archive,'content.xml');
    const page=doc?.getElementsByTagNameNS('*','page')[0];
    if (!page || Array.from(page.children).some(node=>node.namespaceURI===page.namespaceURI && node.localName!=='polyline')) return;
    const strokes=[];
    const pixels=value=>{
      const match=/^([+-]?[\d.]+)(cm|mm|in|pt|px)?$/.exec(value);
      return match ? Number(match[1])*({cm:96/2.54,mm:96/25.4,in:96,pt:96/72}[match[2]] || 1) : 0;
    };
    const styles = new Map(Array.from(doc.getElementsByTagNameNS('*','style'),style=>[
      style.getAttribute('style:name'),style.getElementsByTagNameNS('*','graphic-properties')[0]
    ]));
    for (const shape of Array.from(page.getElementsByTagNameNS('*','polyline')).slice(0,120)) {
      const [vx,vy,vw,vh]=(shape.getAttribute('svg:viewBox') || '').split(/\s+/).map(Number);
      const x=pixels(shape.getAttribute('svg:x')),y=pixels(shape.getAttribute('svg:y'));
      const w=pixels(shape.getAttribute('svg:width')),h=pixels(shape.getAttribute('svg:height'));
      const points=(shape.getAttribute('draw:points') || '').trim().split(/\s+/).slice(0,1600).map(pair=>{
        const [px,py]=pair.split(',').map(Number);
        return [x+(vw?(px-vx)*w/vw:0),y+(vh?(py-vy)*h/vh:0)];
      }).filter(point=>point.every(Number.isFinite));
      const style=styles.get(shape.getAttribute('draw:style-name'));
      if (points.length>1) strokes.push({points,color:style?.getAttribute('svg:stroke-color'),width:pixels(style?.getAttribute('svg:stroke-width')) || 2});
    }
    return strokes.length ? drawingSvg(strokes) : null;
  }

  async function wordPage(archive) {
    const doc=await officeArchiveXml(archive,'word/document.xml') || await officeArchiveXml(archive,'content.xml');
    const body=doc?.getElementsByTagNameNS('*','body')[0];
    if (!body) return;
    const page=element('div');
    let budget=2400, blocks=0, images=0, rels;
    async function paint(node, target) {
      if (blocks>=36 || budget<=0) return;
      switch (node.localName) {
        case 'p': case 'h': {
          blocks++;
          const style=node.getElementsByTagNameNS('*','pStyle')[0]?.getAttribute('w:val') || '';
          const heading=node.localName==='h' || /^(heading|title)/i.test(style);
          const line=element(heading?'strong':'span','','grid-doc-line');
          const align=node.getElementsByTagNameNS('*','jc')[0]?.getAttribute('w:val');
          if (['left','right','center','both'].includes(align)) line.style.textAlign=align==='both'?'justify':align;
          const runs=node.getElementsByTagNameNS('*','r');
          if (runs.length) {
            for (const run of runs) {
              const value=Array.from(run.getElementsByTagNameNS('*','t'),n=>n.textContent).join('').slice(0,budget);
              budget-=value.length;
              if (value) {
                const span=element(run.getElementsByTagNameNS('*','b').length?'strong':'span',value);
                const size=Number(run.getElementsByTagNameNS('*','sz')[0]?.getAttribute('w:val'));
                if (size>0 && size<=800) span.style.fontSize=size/2+'pt';
                line.append(span);
              }
              if (budget<=0) break;
            }
          } else {
            line.textContent=node.textContent.trim().slice(0,budget);
            budget-=line.textContent.length;
          }
          target.append(line);
          break;
        }
        case 'tbl': case 'table': {
          const table=element('table');
          for (const row of Array.from(node.children).filter(n=>['tr','table-row'].includes(n.localName)).slice(0,6)) {
            const tr=table.insertRow();
            for (const cell of Array.from(row.children).filter(n=>['tc','table-cell'].includes(n.localName)).slice(0,5)) {
              const value=cell.textContent.trim().slice(0,80);
              tr.insertCell().textContent=value;
              budget-=value.length;
            }
          }
          blocks++;
          if (table.rows.length) target.append(table);
          break;
        }
        default:
          for (const child of node.children) {
            if (budget<=0 || blocks>=36) break;
            await paint(child,target);
          }
          return;
      }
      if (images>=2) return;
      const blip=node.getElementsByTagNameNS('*','blip')[0], odf=node.getElementsByTagNameNS('*','image')[0];
      let path;
      if (blip) {
        rels ??= await officeArchiveXml(archive,'word/_rels/document.xml.rels');
        path=relatedPath('word/document.xml',rels,blip.getAttributeNS(officeRelationships,'embed'));
      } else if (odf) path=odf.getAttribute('xlink:href');
      if (path) {
        images++;
        const img=await picture(archive,path,2*1024*1024);
        if (img) target.append(img);
      }
    }
    await paint(body,page);
    if (!page.textContent.trim() && !page.querySelector('img')) return;
    const section=body.getElementsByTagNameNS('*','sectPr')[0];
    const size=section?.getElementsByTagNameNS('*','pgSz')[0];
    const margins=section?.getElementsByTagNameNS('*','pgMar')[0];
    if (margins) {
      for (const edge of ['top','right','bottom','left']) {
        const twips=margins.getAttribute('w:'+edge);
        if (twips!==null && Number(twips)>=0) page.style.setProperty('padding-'+edge,Number(twips)/15+'px');
      }
    }
    const width=Number(size?.getAttribute('w:w'))/15, height=Number(size?.getAttribute('w:h'))/15;
    return width>0 && height>0 ? paperThumbnail(page,width,height) : paperThumbnail(page);
  }

  async function packagePage(blob,file,signal) {
    const ext=file.officeExtension || file.ext;
    if (ext==='xls') {
      const engine=await chartLibrary('workbook');
      const book=engine.read(await blob.arrayBuffer(),{type:'array',sheetRows:sheetPreviewRows});
      const first=book.SheetNames.find((name,i)=>!book.Workbook?.Sheets?.[i]?.Hidden);
      return first && sheetPage(engine.utils.sheet_to_json(book.Sheets[first],{header:1,raw:false,range:{s:{r:0,c:0},e:{r:sheetPreviewRows-1,c:sheetPreviewColumns-1}}}));
    }
    const modern={doc:'docx',rtf:'docx',ppt:'pptx'}[ext];
    if (modern) {
      const converted=await convertWorkspaceOffice(blob,ext,modern,AbortSignal.any([signal,AbortSignal.timeout(60000)]));
      return packagePage(converted,{...file,officeExtension:modern},signal);
    }
    const archive=await readOfficeArchive(blob);
    if (!archive.names.length) throw Error('Unreadable Office package');
    if (file.type==='Doc') {
      const page=await wordPage(archive);
      if (page) return page;
    }
    for (const name of ['Thumbnails/thumbnail.png','docProps/thumbnail.jpeg','docProps/thumbnail.jpg','docProps/thumbnail.png']) {
      const preview=await picture(archive,name,2*1024*1024);
      if (preview) return preview;
    }
    if (file.type==='Slide') return await slidePage(archive) || excerpt(file);
    if (file.type==='Drawing') {
      const drawing=await openDrawing(archive);
      if (drawing) return drawing;
      const doc=await officeArchiveXml(archive,'content.xml');
      if (doc?.getElementsByTagNameNS('*','page')[0]?.childElementCount) {
        const image=await convertWorkspaceOffice(blob,'odg','png',AbortSignal.any([signal,AbortSignal.timeout(60000)]));
        const thumbnail=element('img');
        thumbnail.alt='';
        thumbnail.src='data:image/png;base64,'+await fileBase64(image);
        await thumbnail.decode();
        return thumbnail;
      }
    }
    return excerpt({...file,...await officeContext(blob,file.type,archive)}) || excerpt(file);
  }

  async function load(file,signal) {
    const shared=hasFileRoles(file) && existingSharedId(file);
    if (file.sharedDocument) {
      const response=await betaRequest('/beta/office/'+encodeURIComponent(file.sharedDocument)+'/file',{signal});
      return packagePage(await response.blob(),file,signal);
    }
    if (shared) {
      const {file:remote}=await roleRequest('file-open',shared);
      signal.throwIfAborted();
      return remote.bytes ? packagePage(sharedOfficeBytes(remote),remote,signal) : localPage(remote);
    }
    if (file.officeBlob) {
      if (!revisions.has(file.officeBlob)) {
        let preview;
        try { preview=await packagePage(await savedOfficeBlob(file),file,signal); }
        catch (error) {
          const savedExcerpt=excerpt(file);
          if (!savedExcerpt) throw error;
          return savedExcerpt;
        }
        if (preview) revisions.set(file.officeBlob,preview);
        if (revisions.size>24) revisions.delete(revisions.keys().next().value);
        return preview?.cloneNode(true);
      }
      return revisions.get(file.officeBlob).cloneNode(true);
    }
    if (file.type==='Slide' && file.content?.[0]?.[4]?.composition)
      return packagePage(powerpointPackage({...file,content:[file.content[0]]}),file,signal);
    return localPage(file);
  }

  return {card,reset,footer,recordOpen,refreshPeople};
})();
