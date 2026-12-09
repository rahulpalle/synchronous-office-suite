function reportSelect(label,options,value,change,groups) {
  const wrap=element('label','','report-field'),select=element('select');
  wrap.append(element('span',label),select);
  select.setAttribute('aria-label',label);
  for (const [key,text] of options) select.add(new Option(text,key));
  for (const [name,kinds] of Object.entries(groups || {})) {
    const group=document.createElement('optgroup');group.label=name;
    group.append(...kinds.map(kind=>new Option(chartKinds[kind],kind)));
    select.append(group);
  }
  select.value=value;
  select.onchange=()=>change(select.value);
  return wrap;
}
function reportPairs(values) {return values.map(v=>[v,v]);}
function reportTable(columns,rows) {
  const scroller=element('div','','report-table-scroll'),table=element('table');
  const head=table.createTHead().insertRow();
  columns.forEach(c=>head.append(element('th',c)));
  const body=table.createTBody();
  rows.forEach(row=>{
    const tr=body.insertRow();
    row.forEach(v=>{tr.insertCell().textContent=String(v??'');});
  });
  scroller.append(table);return scroller;
}

function sameReportFeed(a,b){
  return !!a?.url && a.url===b?.url && a.format===b.format && JSON.stringify(a.grouping)===JSON.stringify(b.grouping);
}
function reportCloudSchedule(fileId){
  return JSON.parse(workspaceStorage.getItem('synchronous.reportSchedule.'+fileId) || 'null');
}
function forgetReportSchedule(fileId){
  workspaceStorage.removeItem('synchronous.reportSchedule.'+fileId);
}
function chartEditor(file,surface,options={}) {
  surface.classList.add('report-editor');
  let report=structuredClone(file.content),pageId=report.pages[0].id,visualId=report.pages[0].visuals[0]?.id;
  let mode='Report',cross=null,dataPage=0,dataSearch='',disposed=false,renderId=0,dialog=null;
  let refreshTimer,refreshRequest,refreshStatus='';
  const fieldDrag='application/x-synchronous-report-field', visualDrag='application/x-synchronous-report-visual', pageDrag='application/x-synchronous-report-page';
  const undo=[],redo=[],plots=new Map(),drills=new Map();
  const observer=new ResizeObserver(entries=>{for(const {target} of entries)resizeReportPlot(plots.get(target));});
  const toolbar=element('div','','app-ribbon report-ribbon'),tools=element('div','','report-tools'),host=element('div','','report-host');
  const pages=element('nav','','report-page-bar'),tabs=element('div','','report-page-tabs');
  const pageActions=element('div','','report-page-actions'),visualTools=element('div','','report-visual-tools');
  pages.setAttribute('aria-label','Report pages');
  pages.append(tabs,pageActions);
  toolbar.setAttribute('aria-label','Report tools');
  toolbar.append(tools);surface.append(toolbar,host,pages);
  const page=()=>report.pages.find(p=>p.id===pageId) || report.pages[0];
  const visual=()=>page().visuals.find(v=>v.id===visualId);
  const sourceStamp=file=>file.officeBlob || String(file.updated);
  const findSource=id=>files.find(file=>file.id===id && !file.trash && file.type==='Sheet');
  const dirty=()=>surface.dispatchEvent(new Event('input',{bubbles:true}));
  const copySettings=()=>({...report,pages:structuredClone(report.pages)});
  function commit(action) {
    undo.push(report);
    if (undo.length>25) undo.shift();
    redo.length=0;
    report=copySettings();action();dirty();draw();
  }
  function travel(from,to) {
    if (!from.length) return;
    to.push(report);report=from.pop();pageId=page().id;visualId=page().visuals[0]?.id;
    refreshStatus='';scheduleRefresh();
    cross=null;drills.clear();dataPage=0;dirty();draw();
  }
  function editVisual(changes) {
    if (!visual()) return;
    if (['x','drill','kind','filters','filterMode'].some(key=>Object.hasOwn(changes,key))) {
      drills.delete(visualId);if (cross?.id===visualId) cross=null;
    }
    commit(()=>Object.assign(visual(),changes));
  }
  function stopPlots() {
    observer.disconnect();for (const plot of plots.values()) plot.dispose();plots.clear();
  }
  function dismiss() {if (dialog?.open) dialog.close();}
  function makeDialog(title) {
    dismiss();
    const box=element('dialog','','report-dialog'),header=element('header');
    header.append(element('h2',title),ribbonTool('Close dialog','close',()=>box.close()));
    box.setAttribute('aria-label',title);box.append(header);document.body.append(box);
    box.onclose=()=>{box.remove();if(dialog===box)dialog=null;};
    dialog=box;box.showModal();return box;
  }
  function askName(title,value,accept) {
    const box=makeDialog(title),input=field('Name','input',value,box);
    const apply=()=>{if(input.value.trim()){accept(input.value.trim());box.close();}};
    box.append(button('Apply',apply,'primary'));input.onkeydown=e=>{if(e.key==='Enter')apply();};input.select();
  }
  function acceptData(matrix,source,refresh=false,prepared,automatic=false) {
    const base=prepared || chartDataset(matrix);
    const data=refresh?prepareReportData(base,report.preparation || []):base;
    if (refresh) for (const calc of report.calculations || []) addReportCalculation(data,calc);
    if (refresh && report.columns.some(c=>!data.columns.includes(c))) throw Error('The source fields changed. The last successful data is still available.');
    const prepBase=refresh && report.preparation?.length?base:undefined;
    if(automatic && JSON.stringify([data.columns,data.rows,source.stamp,source.joins || [],prepBase])===
      JSON.stringify([report.columns,report.rows,report.source.stamp,report.source.joins || [],report.prepBase])){
      setRefreshStatus(refreshStatus);return;
    }
    const apply=()=>{
      Object.assign(report,data,{source});
      report.prepBase=prepBase;
      if (!refresh) {
        refreshRequest?.abort();refreshRequest=null;
        report.calculations=[];
        report.preparation=[];
        report.measures=[];
        report.bookmarks=[];
        const first=newChartPage('Page 1');report.pages=[first];pageId=first.id;
        const v=newReportVisual(report);first.visuals.push(v);visualId=v.id;
        report.refreshSeconds=0;refreshStatus='';
        scheduleRefresh();
        cross=null;drills.clear();
      }
      dataPage=0;
    };
    if(automatic){report=copySettings();apply();dirty();draw();}
    else commit(apply);
  }
  function baseData(){
    if(report.prepBase)return report.prepBase;
    const calculated=new Set((report.calculations || []).map(calc=>calc.name));
    const fields=report.columns.flatMap((name,index)=>calculated.has(name)?[]:[index]);
    return {columns:fields.map(index=>report.columns[index]),rows:report.rows.map(row=>fields.map(index=>row[index]))};
  }
  function rebuildReport(base,steps){
    const data=prepareReportData(base,steps);
    for(const calc of report.calculations || [])addReportCalculation(data,calc);
    return data;
  }
  function editPreparation(){
    const box=makeDialog('Prepare data'),base=baseData();
    reportPreparationDialog(box,base,report.preparation || [],steps=>{
      const latest=baseData(),data=rebuildReport(latest,steps);
      if((report.measures || []).some(measure=>!validReportMeasure(measure,data.columns))){
        throw Error('A calculated measure uses a field this change removes. Edit or remove that measure first.');
      }
      commit(()=>{
        Object.assign(report,data,{preparation:steps,prepBase:steps.length?latest:undefined});
        for(const page of report.pages){
          if(page.filterField && !data.columns.includes(page.filterField)){page.filterField='';page.filterValue=null;}
          if(page.filters)page.filters=page.filters.filter(filter=>data.columns.includes(filter.field));
          for(const visual of page.visuals){
            if(visual.filters)visual.filters=visual.filters.filter(filter=>data.columns.includes(filter.field));
            if(visual.facets && !data.columns.includes(visual.facets.field))delete visual.facets;
            if(visual.ohlc)for(const role of Object.keys(visual.ohlc)){
              if(!data.columns.includes(visual.ohlc[role]))visual.ohlc[role]='';
            }
            if(visual.errorBars?.mode==='Fields' && [visual.errorBars.lower,visual.errorBars.upper].some(field=>!data.columns.includes(field)))
              delete visual.errorBars;
            for(const key of ['x','series','drill','secondary'])if(visual[key] && !data.columns.includes(visual[key]))visual[key]='';
            if(visual.y && !data.columns.includes(visual.y)){
              visual.y=chartMeasures(data)[0] || '';
              if(!visual.y)visual.aggregate='Count';
            }
          }
        }
        cross=null;drills.clear();dataPage=0;
      });
    });
  }
  function editMeasures(){
    reportMeasureDialog(makeDialog,report,definitions=>{
      const ids=new Set(definitions.map(measure=>measure.id));
      commit(()=>{
        report.measures=definitions;
        for(const page of report.pages)for(const visual of page.visuals)if(visual.measure && !ids.has(visual.measure))delete visual.measure;
      });
    });
  }
  function editBookmarks(){
    const box=makeDialog('Report bookmarks'),name=field('Bookmark name','input',page().name,box);
    name.maxLength=80;
    const status=element('p','','report-status'),list=element('ul','','report-prep-list');
    status.setAttribute('role','status');
    function drawBookmarks(){
      list.replaceChildren(...(report.bookmarks || []).map(bookmark=>{
        const item=element('li');
        const restore=button(bookmark.name,()=>{
          const target=report.pages.find(item=>item.id===bookmark.pageId);
          if(!target){status.textContent='The bookmarked page was removed.';return;}
          commit(()=>{
            pageId=target.id;visualId=page().visuals[0]?.id;
            Object.assign(page(),{
              filterField:report.columns.includes(bookmark.filterField)?bookmark.filterField:'',
              filterValue:bookmark.filterValue,filters:bookmark.filters.filter(filter=>report.columns.includes(filter.field))
            });
            cross=null;drills.clear();mode='Report';dataPage=0;
          });
          box.close();
        });
        item.append(restore,ribbonTool('Remove '+bookmark.name,'trash',()=>{
          commit(()=>{report.bookmarks=report.bookmarks.filter(item=>item.id!==bookmark.id);});drawBookmarks();
        }));
        return item;
      }));
    }
    box.append(button('Save current view',()=>{
      const title=name.value.trim();
      if(!title){status.textContent='Enter a name for this view.';return;}
      const existing=(report.bookmarks || []).find(bookmark=>bookmark.name.toLowerCase()===title.toLowerCase());
      if(!existing && report.bookmarks?.length>=30){status.textContent='A report supports up to 30 bookmarks.';return;}
      const {filterField,filterValue,filters=[]}=page();
      const bookmark={id:existing?.id || crypto.randomUUID(),name:title,pageId:pageId || page().id,
        filterField,filterValue,filters:structuredClone(filters)};
      commit(()=>{report.bookmarks=[...(report.bookmarks || []).filter(item=>item.id!==bookmark.id),bookmark];});
      status.textContent='Bookmark saved.';drawBookmarks();
    },'primary'),status,list);
    drawBookmarks();
  }
  function chooseData() {
    const box=makeDialog('Data source'),status=element('p','','report-status');
    status.setAttribute('role','status');
    const sourceFiles=files.filter(f=>f.type==='Sheet' && !f.trash);
    const select=element('select'),tabs=element('select');
    const workbookArea=element('div','','report-source-fields');
    select.setAttribute('aria-label','Workspace sheet');tabs.setAttribute('aria-label','Worksheet');
    for (const f of sourceFiles) select.add(new Option(f.name,f.id));
    const preferred=report.source.sheetId || options.sheetId;
    if(sourceFiles.some(f=>f.id===preferred)) select.value=preferred;
    let book,bookSource,request=0;
    const linked = Boolean(report.source.sheetId && report.pages?.length);
    const replaceWorksheet=()=>{
      try {
        if (!book) return;
        if(!findSource(bookSource.id))throw Error('This spreadsheet is unavailable.');
        const data=chartDataset(book.read(tabs.value),{allowEmpty:true});
        acceptData(null,{name:bookSource.name,sheetId:bookSource.id,tab:tabs.value,stamp:sourceStamp(bookSource)},false,data);box.close();
      }catch(e){status.textContent=e.message;}
    };
    const replace = linked ? button('Replace report pages',replaceWorksheet) : null;
    const use = button(linked ? 'Reconnect worksheet' : 'Use worksheet',linked ? async()=>{
      if (!book || refreshRequest) return;
      use.disabled=true;
      const source={...report.source,sheetId:bookSource.id,tab:tabs.value};
      if(await refreshData(false,source))box.close();
      else {status.textContent=refreshStatus;enabled();}
    } : replaceWorksheet,'primary');
    const enabled=()=>{
      use.disabled=!book || !tabs.value;
      if(replace)replace.disabled=use.disabled;
    };
    async function readBook() {
      const seq=++request;book=null;tabs.replaceChildren();enabled();
      const src=sourceFiles.find(f=>f.id===select.value);
      if (!src) return;
      status.textContent='Reading worksheet names…';
      try {
        const next=await chartWorkbook(src);if (seq!==request || !box.open) return;
        book=next;bookSource=src;for(const name of book.names)tabs.add(new Option(name,name));
        if (book.names.includes(report.source.tab)) tabs.value=report.source.tab;
        status.textContent='';enabled();
      }catch(e){if(seq===request)status.textContent=e.message;}
    }
    select.onchange=readBook;
    if (sourceFiles.length) {workbookArea.append(select,tabs,use);if(replace)workbookArea.append(replace);box.append(element('h3','Workspace Sheets'),workbookArea);readBook();}
    const csv=element('input');csv.type='file';csv.accept='.csv,text/csv';csv.setAttribute('aria-label','CSV file');
    csv.onchange=async()=>{
      const upload=csv.files[0];if(!upload)return;
      try {
        if(upload.size>4*1024*1024){await summarize(upload);return;}
        const matrix=parseCSV(await upload.text());if(!box.open)return;
        if(matrix.length>10001){await summarize(upload);return;}
        acceptData(matrix,{name:upload.name});box.close();
      }catch(e){status.textContent=e.message;csv.value='';}
    };
    if (report.columns.length) box.append(element('p',linked ? 'Reconnect a matching worksheet to keep your pages, visuals and filters. Other source imports start a new report.' : 'Choosing a new source replaces the current pages. Undo restores them.','report-muted'));
    box.append(element('h3','Import CSV'),csv);
    async function summarize(upload){
      const headings=await readGroupedCSV(upload);
      if(!box.open || csv.files[0]!==upload)return;
      box.querySelector('.csv-summary')?.remove();
      const panel=element('section','','csv-summary'),group=field('Group by','select','',panel),
        metric=field('Value field','select','',panel),op=field('Calculation','select','',panel);
      for(const heading of headings){group.add(new Option(heading));metric.add(new Option(heading));}
      metric.selectedIndex=Math.min(1,headings.length-1);
      for(const fn of ['Sum','Count','Average','Min','Max'])op.add(new Option(fn));
      op.onchange=()=>{metric.disabled=op.value==='Count';};
      const apply=button('Import summary',async()=>{
        apply.disabled=true;
        try{
          status.textContent='Reading '+upload.name+'…';
          const result=await readGroupedCSV(upload,{group:group.value,measure:metric.value,operation:op.value},requestScope.signal);
          if(box.open && csv.files[0]===upload){
            acceptData(result.matrix,{name:upload.name+' · '+result.count.toLocaleString()+' source rows'});box.close();
          }
        }catch(e){if(box.open)status.textContent=e.message;}finally{apply.disabled=false;}
      },'primary');
      panel.append(apply);csv.after(panel);status.textContent='Group this large file before adding it to the report.';
    }
    const feed=element('form','','report-feed-form');
    const address=field('Live feed URL','input',report.source.url || '',feed);
    address.type='url';address.required=true;
    const format=field('Feed format','select','',feed);
    format.append(new Option('CSV','csv'),new Option('JSON records','json'));
    format.value=report.source.format || 'csv';
    const settings=element('details'),summary=element('summary','Group CSV before import');
    settings.append(summary);
    const dimension=field('Category column','input',report.source.grouping?.group || '',settings);
    const measure=field('Numeric column','input',report.source.grouping?.measure || '',settings);
    const operation=field('Aggregate feed values','select','',settings);
    for(const fn of ['Sum','Count','Average','Min','Max'])operation.add(new Option(fn));
    operation.value=report.source.grouping?.operation || 'Sum';
    settings.open=!!report.source.grouping;settings.hidden=format.value!=='csv';
    format.onchange=()=>{settings.hidden=format.value!=='csv';};feed.append(settings);
    const connect=element('button','Connect live feed','primary');connect.type='submit';
    const requestScope=new AbortController();
    box.addEventListener('close',()=>requestScope.abort(),{once:true});
    feed.onsubmit=async event=>{
      event.preventDefault();
      if(connect.disabled)return;
      connect.disabled=true;status.textContent='Connecting…';
      try{
        const url=reportFeedURL(address.value.trim());
        const source={name:url.hostname+' feed',url:url.href,format:format.value};
        if(source.format==='csv' && (dimension.value.trim() || measure.value.trim())){
          source.grouping={group:dimension.value.trim(),measure:measure.value.trim(),operation:operation.value};
          if(!validCSVGrouping(source.grouping))throw Error('Enter the category and value column names from the CSV header.');
        }
        if(sameReportFeed(source,report.source)){
          await refreshData();box.close();return;
        }
        const matrix=await readReportFeed(source,AbortSignal.any([requestScope.signal,AbortSignal.timeout(20000)]));
        if(box.open){acceptData(matrix,{...source,feedFields:matrix[0]});box.close();}
      }catch(error){if(box.open)status.textContent=error.message;}
      finally{connect.disabled=false;}
    };
    feed.append(connect);
    box.append(element('h3','Live data feed'),element('p','Use a public CSV or JSON URL that allows browser access. The URL is stored with this report.','report-muted'),feed,status);
    if(workspaceHasServer)loadDatabaseSources();
    async function loadDatabaseSources(){
      const signal=AbortSignal.any([requestScope.signal,AbortSignal.timeout(20000)]);
      try{
        const response=await fetch('/api/report-sources',{signal,cache:'no-store'});
        if(!response.ok || !box.open)return;
        const {sources}=await response.json();
        if(!sources.length || !box.open)return;
        const panel=element('div','','report-feed-form');
        panel.append(element('h3','Read-only database connections'));
        const picker=field('Database view','select','',panel);
        picker.append(...sources.map(source=>new Option(source.name,source.id)));
        if(sources.some(source=>source.id===report.source.databaseId))picker.value=report.source.databaseId;
        const use=button('Connect database view',async()=>{
          const selected=sources.find(source=>source.id===picker.value);
          use.disabled=true;status.textContent='Connecting…';
          try{
            const source={name:selected.name,databaseId:selected.id};
            if(source.databaseId===report.source.databaseId){await refreshData();box.close();return;}
            const {matrix,fetchedAt}=await readReportDatabase(source,AbortSignal.any([requestScope.signal,AbortSignal.timeout(20000)]));
            if(box.open){
              acceptData(matrix,{...source,fetchedAt});
              box.close();
            }
          }catch(error){if(box.open)status.textContent=error.message;}
          finally{use.disabled=false;}
        },'primary');
        panel.append(use);box.insertBefore(panel,status);
      }catch{/* Sources are optional. Existing Sheets and feeds remain available. */}
    }
  }
  const canRefresh=()=>Boolean(report.source.sheetId || report.source.url || report.source.databaseId);
  function setRefreshStatus(message){
    refreshStatus=message;
    const label=host.querySelector('.report-refresh-status');
    if(label)label.textContent=message;
  }
  function scheduleRefresh(){
    clearInterval(refreshTimer);refreshTimer=null;
    const cloud=reportCloudSchedule(file.id);
    const seconds=reportRefreshIntervals.includes(report.refreshSeconds) && report.refreshSeconds || (sameReportFeed(cloud,report.source)?900:0);
    if(canRefresh() && seconds){
      refreshTimer=setInterval(()=>{if(!document.hidden)refreshData(true);},seconds*1000);
    }
  }
  function onVisibility(){if(!document.hidden && refreshTimer)refreshData(true);}
  function configureRefresh(){
    const box=makeDialog('Automatic refresh');
    const cadence=field('Refresh interval','select','',box);
    cadence.append(...reportRefreshIntervals.map(seconds=>new Option(seconds===0?'Off':seconds===30?'Every 30 seconds':'Every '+seconds/60+' minute'+(seconds===60?'':'s'),String(seconds))));
    cadence.value=String(report.refreshSeconds || 0);
    const background=window.betaAccount && report.source.databaseId;
    box.append(element('p',background?'The server refreshes this database view on schedule after you save the report.':
      'Refresh runs while this report is open and visible.','report-muted'),button('Apply refresh interval',()=>{
      commit(()=>{report.refreshSeconds=Number(cadence.value);});scheduleRefresh();
      box.close();
      if(report.refreshSeconds)refreshData(true);
    },'primary'));
    if(window.synchronousStaticPreview && report.source.url){
      const source=report.source,existing=reportCloudSchedule(file.id);
      const status=element('p',existing?'Daily cloud refresh enabled.':'Refresh this feed daily while the workspace is closed.','report-status');
      status.setAttribute('role','status');
      const toggle=button(existing?'Stop daily cloud refresh':'Enable daily cloud refresh',async()=>{
        toggle.disabled=true;
        let newId;
        try{
          if(existing){
            await cloudQuery('stop',existing.id);forgetReportSchedule(file.id);
          }else{
            await activeEditor.saveForInsertion();
            const id=crypto.randomUUID();
            const query={title:file.name,purpose:'report',connector:'web',url:source.url,format:source.format,columns:[],feedFields:source.feedFields,grouping:source.grouping};
            const result=await cloudQuery('schedule',id,query);
            newId=id;
            if(disposed || source!==report.source)throw Error('The report source changed. Enable the schedule again.');
            chartDataset(result.rows,{allowEmpty:true});
            workspaceStorage.setItem('synchronous.reportSchedule.'+file.id,JSON.stringify({id,url:source.url,format:source.format,grouping:source.grouping}));
            newId=null;
          }
          box.close();scheduleRefresh();if(!existing)void refreshData(true);
        }catch(error){
          if(newId)await stopSheetSchedule(newId).catch(()=>{});
          status.textContent=error.message;toggle.disabled=false;
        }
      });
      box.append(status,toggle);
    }
    if(report.source.url || report.source.databaseId)box.append(button('Disconnect and keep snapshot',()=>{
      refreshRequest?.abort();refreshRequest=null;
      commit(()=>{
        report.source={name:report.source.name+' snapshot'};
        report.refreshSeconds=0;refreshStatus='';
      });
      scheduleRefresh();
      box.close();
    }));
  }
  async function refreshData(automatic=false,replacement) {
    const original=report.source,source=replacement || original;
    if(disposed || !canRefresh() || refreshRequest || automatic && dialog?.open)return;
    const controller=new AbortController();
    refreshRequest=controller;
    setRefreshStatus('Refreshing…');
    try {
      const src=source.sheetId && findSource(source.sheetId);
      if(source.sheetId && !src)throw Error('The linked spreadsheet is unavailable. The saved report still contains its last data snapshot.');
      const signal=AbortSignal.any([controller.signal,AbortSignal.timeout(20000)]);
      const database=source.databaseId && await readReportDatabase(source,signal,automatic && Boolean(window.betaAccount));
      if(disposed || original!==report.source)return;
      if(database && database.fetchedAt<source.fetchedAt){
        setRefreshStatus(database.refreshError?'Refresh failed · '+database.refreshError:
          'Last refreshed '+new Date(source.fetchedAt).toLocaleTimeString());return;
      }
      const schedule=automatic && source.url && reportCloudSchedule(file.id);
      const cached=sameReportFeed(schedule,source) && await cloudQuery('result',schedule.id,undefined,source.cloudAt || 0);
      if(disposed || original!==report.source)return;
      const cloudStatus=cached && ('Last successful refresh '+new Date(cached.completedAt).toLocaleString()+(cached.error?' · Latest attempt failed: '+cached.error:''));
      if(cached && !cached.rows){setRefreshStatus(cloudStatus);return;}
      const matrix=cached?cached.rows:database?database.matrix:src?(await chartWorkbook(src)).read(source.tab):await readReportFeed(source,signal);
      if(disposed || original!==report.source)return;
      let data=chartDataset(matrix,{allowEmpty:true});
      const joins=[];
      for(const step of source.joins || []) {
        const other=findSource(step.sheetId);
        if(!other)throw Error('A joined worksheet is unavailable.');
        const otherBook=await chartWorkbook(other);
        data=joinedReportData(data,chartDataset(otherBook.read(step.tab),{allowEmpty:true}),step);
        joins.push({...step,stamp:sourceStamp(other)});
      }
      if(disposed || original!==report.source)return;
      setRefreshStatus(cloudStatus || (database?.refreshError?'Refresh failed · '+database.refreshError:
        'Last refreshed '+new Date(database?.fetchedAt || Date.now()).toLocaleTimeString()));
      const nextSource=src?{...source,name:src.name,stamp:sourceStamp(src)}:
        database?{...source,fetchedAt:database.fetchedAt}:{...source,feedFields:matrix[0],...(cached?{cloudAt:cached.completedAt,stamp:String(cached.completedAt)}:{})};
      acceptData(null,{...nextSource,joins},true,data,automatic);
      return true;
    }catch(error){
      if(!disposed && report.source===original)setRefreshStatus('Refresh failed · '+error.message);
    }finally{if(refreshRequest===controller)refreshRequest=null;}
  }
  function chooseJoin() {
    const box=makeDialog('Join worksheet'), status=element('p');status.setAttribute('role','status');
    const sources=files.filter(f=>!f.trash && f.type==='Sheet');
    if(!sources.length){box.append(element('p','Create or import a worksheet to join its rows.'));return;}
    const left=report.prepBase?.columns || report.columns.filter(c=>!report.calculations?.some(calc=>calc.name===c));
    const control=(label,options)=>{
      const wrap=element('label',label),select=element('select');select.setAttribute('aria-label',label);
      for(const [id,name] of options)select.add(new Option(name,id));
      wrap.append(select);box.append(wrap);return select;
    };
    const src=control('Join source',sources.map(f=>[f.id,f.name])),tabs=control('Join worksheet tab',[]);
    const leftKey=control('Report key',reportPairs(left)),rightKey=control('Worksheet key',[]);
    const mode=control('Join type',[['left','Left join · keep all report rows'],['inner','Inner join · matching rows'],
      ['right','Right join · keep all worksheet rows'],['full','Full outer join · keep rows from both']]);
    const uniqueRight=field('Require a unique worksheet key','input','',box);
    uniqueRight.type='checkbox';
    let data,book,bookSource,sequence=0;
    const apply=button('Apply join',()=>{
      try {
        const used=new Set([...left,...report.columns]),fields=data.columns.filter(c=>c!==rightKey.value).map(from=>{
          let to=from,index=2;while(used.has(to))to=from+' ('+(index++)+')';used.add(to);return {from,to};
        });
        const step={sheetId:src.value,tab:tabs.value,left:leftKey.value,right:rightKey.value,mode:mode.value,
          uniqueRight:uniqueRight.checked,fields,stamp:sourceStamp(bookSource)};
        const base=joinedReportData(baseData(),data,step),result=rebuildReport(base,report.preparation || []);
        commit(()=>{
          Object.assign(report,result,{prepBase:report.preparation?.length?base:undefined});
          report.source={...report.source,joins:[...(report.source.joins || []),step]};cross=null;dataPage=0;
        });
        box.close();
      } catch(e) {status.textContent=e.message;}
    },'primary');
    function readTab() {
      try {
        data=chartDataset(book.read(tabs.value),{allowEmpty:true});
        rightKey.replaceChildren(...data.columns.map(c=>new Option(c,c)));
        if(data.columns.includes(leftKey.value))rightKey.value=leftKey.value;
        apply.disabled=false;status.textContent='';
      } catch(e){apply.disabled=true;status.textContent=e.message;}
    }
    async function readSource() {
      const request=++sequence;
      apply.disabled=true;tabs.replaceChildren();rightKey.replaceChildren();status.textContent='Reading worksheet…';
      try {
        const selected=sources.find(f=>f.id===src.value);
        const next=await chartWorkbook(selected);
        if(request!==sequence || !box.open)return;
        book=next;bookSource=selected;tabs.replaceChildren(...book.names.map(t=>new Option(t,t)));readTab();
      } catch(e) {if(request===sequence)status.textContent=e.message;}
    }
    src.onchange=readSource;tabs.onchange=readTab;box.append(status,apply);readSource();
  }
  function selectMark(id,field,value) {
    if (!field || value===undefined) return;
    const v=page().visuals.find(item=>item.id===id),parent=drills.get(id);
    if (!parent && v?.drill && v.drill!==field) {
      drills.set(id,{field,value});
      cross={id,field,value};
    } else cross=cross?.id===id && cross.field===field && cross.value===value ? null : {id,field,value,parent};
    dataPage=0;draw();
  }
  function visualData(v) {
    const parent=drills.get(v.id),measure=report.measures?.find(item=>item.id===v.measure);
    const shape={...v,x:parent?v.drill:v.x,title:chartTitle({...v,x:parent?v.drill:v.x},report)};
    let rows=chartFilteredRows(report,page(),cross?.id===v.id?null:cross);
    if (parent) rows=rows.filter(row=>row[report.columns.indexOf(parent.field)]===parent.value);
    return {shape:measure?{...shape,y:measure.name}:shape,points:chartGroups(report,shape,rows),panels:chartFacets(report,shape,rows)};
  }
  function renderPlot(target,v,points,ticket) {
    const issue=reportPlotIssue(v,points);
    if(issue){target.append(element('p',issue,'report-plot-empty'));return;}
    const loading=element('p','Loading...','report-plot-empty');
    loading.setAttribute('role','status');
    target.append(loading);
    chartLibrary('plot').then(engine=>{
      if (disposed || ticket!==renderId || !target.isConnected) return;
      loading.remove();
      const plot=engine.init(target,null,{renderer:'svg'});
      plots.set(target,plot);observer.observe(target);
      const messages=[];
      drawReportPlot(plot,v,points,messages);
      for(const message of messages)target.after(element('p',message,'report-analytics-message'));
      if(reportCategoryInteractive(v.kind))plot.on('click',e=>selectMark(v.id,v.x,e.data?.category));
    }).catch(e=>{if(ticket===renderId)target.textContent=e.message;});
  }
  function card(v,ticket) {
    const box=element('article','','report-card');
    box.classList.toggle('is-selected',v.id===visualId);box.classList.toggle('is-wide',v.wide);
    const header=element('header'),pick=button(chartTitle(v,report),()=>{
      visualId=v.id;syncInspector();
      if (matchMedia('(max-width:720px)').matches) host.querySelector('.report-inspector select')?.focus();
    },'report-card-name');
    box.dataset.visual=v.id;pick.title='Edit '+chartTitle(v,report);
    header.draggable=true;
    header.ondragstart=event=>{
      event.dataTransfer.effectAllowed='move';
      event.dataTransfer.setData(visualDrag,v.id);
    };
    header.ondragend=()=>host.querySelectorAll('.report-drop-target').forEach(node=>node.classList.remove('report-drop-target'));
    addReportDrop(box,visualDrag,'move',id=>{
      if(id===v.id || !page().visuals.some(item=>item.id===id))return;
      commit(()=>{
        const list=page().visuals,target=list.findIndex(item=>item.id===v.id);
        const [moved]=list.splice(list.findIndex(item=>item.id===id),1);
        list.splice(target,0,moved);
        visualId=id;
      });
    });
    const {shape,points,panels}=visualData(v);
    const drill=drills.get(v.id);
    const inspect=()=>{visualId=v.id;syncInspector();};
    box.addEventListener('pointerdown',inspect);
    header.append(pick,element('small',chartKinds[v.kind]));
    if (drill) {
      const back=button('‹ '+(drill.value || '(blank)'),()=>{drills.delete(v.id);if(cross?.id===v.id)cross=null;draw();},'report-drill-back');
      back.title='Drill up to '+v.x;back.setAttribute('aria-label',back.title);header.append(back);
    }
    const plot=element('div','','report-plot');
    if(panels){
      box.append(header);
      if(panels.issue)box.append(element('p',panels.issue,'report-analytics-message'));
      else{
        const grid=element('div','','report-facets'),panelVisual=reportPanelVisual(shape,panels);
        grid.style.setProperty('--report-columns',panels.columns);
        for(const {label,points} of panels.groups){
          const panel=element('section','','report-facet'),target=element('div','','report-plot');
          panel.append(element('h3',label || '(blank)'),target);grid.append(panel);
          renderPlot(target,panelVisual,points,ticket);
        }
        box.append(grid);
      }
      return box;
    }
    if(v.kind==='table') {
      const table=reportTable([shape.x || 'Category',...(v.series?[v.series]:[]),shape.y || 'Rows'],points.map(p=>[p.x,...(v.series?[p.series]:[]),chartFormat(p.value,v.format)]));
      table.querySelectorAll('tbody tr').forEach((row,i)=>{
        row.firstChild.replaceChildren(button(points[i].x || '(blank)',()=>selectMark(v.id,shape.x,points[i].x),'report-cell-link'));
      });
      plot.append(table);
    } else if(v.kind==='kpi') {
      const kpi=element('div','','report-kpi');
      kpi.append(element('strong',chartFormat(points[0]?.value ?? null,v.format)),element('span',report.measures?.find(m=>m.id===v.measure)?.name || v.y || 'Rows'));plot.append(kpi);
    } else renderPlot(plot,shape,points,ticket);
    box.append(header,plot);return box;
  }
  function insertVisual(v) {
    commit(()=>{page().visuals.push(v);visualId=v.id;mode='Report';});
    const selected=host.querySelector('.report-card.is-selected');
    selected?.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  function addVisual(){insertVisual(newReportVisual(report));}
  function chartGallery(){
    const box=makeDialog('Chart gallery');
    box.classList.add('report-gallery');
    const search=field('Search chart types','input','',box);
    search.type='search';
    const body=element('div','','report-gallery-body'),list=element('select'),preview=element('div','','report-gallery-preview');
    list.size=10;list.setAttribute('aria-label','Chart types');
    const insert=button('Insert chart',()=>{if(candidate){box.close();insertVisual(candidate);}},'primary');
    body.append(list,preview);box.append(body,insert);
    let candidate,plot,revision=0;
    const resize=new ResizeObserver(()=>resizeReportPlot(plot));
    resize.observe(preview);
    function showPreview(){
      const request=++revision;
      plot?.dispose();plot=null;preview.replaceChildren();
      candidate=list.value?newReportVisual(report,list.value):null;insert.disabled=!candidate;
      if(!candidate){preview.append(element('p','No matching chart types.','report-plot-empty'));return;}
      const shape=candidate,rows=chartGroups(report,shape,chartFilteredRows(report,page(),cross));
      if(shape.kind==='table'){
        preview.append(reportTable([shape.x || 'Category',shape.y || 'Rows'],rows.map(p=>[p.x,chartFormat(p.value,shape.format)])));return;
      }
      if(shape.kind==='kpi'){
        const kpi=element('div','','report-kpi');kpi.append(element('strong',chartFormat(rows[0]?.value,shape.format)),element('span',shape.y || 'Rows'));preview.append(kpi);return;
      }
      const issue=reportPlotIssue(shape,rows);
      if(issue){preview.append(element('p',issue,'report-plot-empty'));return;}
      chartLibrary('plot').then(engine=>{
        if(!box.open || revision!==request)return;
        plot=engine.init(preview,null,{renderer:'svg'});drawReportPlot(plot,shape,rows,[]);
      }).catch(error=>{if(box.open && revision===request)preview.textContent=error.message;});
    }
    function filter(){
      const previous=list.value,query=search.value.toLowerCase().trim();
      list.replaceChildren();
      for(const [family,kinds] of Object.entries(reportVisualFamilies)){
        const matches=kinds.filter(kind=>(family+' '+chartKinds[kind]).toLowerCase().includes(query));
        if(!matches.length)continue;
        const group=element('optgroup');group.label=family;
        for(const kind of matches)group.append(new Option(chartKinds[kind],kind));
        list.append(group);
      }
      list.value=previous;
      if(list.selectedIndex<0 && list.options.length)list.selectedIndex=0;
      showPreview();
    }
    box.addEventListener('close',()=>{resize.disconnect();plot?.dispose();},{once:true});
    search.oninput=filter;list.onchange=showPreview;filter();search.focus();
  }
  function fieldBinding(label,key,choices,allowBlank) {
    const v=visual(),opts=reportPairs(choices);
    if (allowBlank)opts.unshift(['',key==='y'?'Count rows':'None']);
    const update=val=>{
      const change={[key]:val};
      if (key==='y' && !val) change.aggregate='Count';
      if (key==='x' && val===v.drill) change.drill='';
      editVisual(change);
    };
    const wrap=reportSelect(label,opts,v[key] || '',update);
    wrap.classList.add('report-field-shelf');
    wrap.dataset.binding=key;
    addReportDrop(wrap,fieldDrag,'copy',value=>{if(choices.includes(value))update(value);});
    return wrap;
  }
  function syncInspector() {
    const old=host.querySelector('.report-inspector');if(!old)return;
    old.replaceChildren();const v=visual();
    for(const box of host.querySelectorAll('.report-card')) box.classList.toggle('is-selected',box.dataset.visual===visualId);
    visualTools.replaceChildren();
    const png=tools.querySelector('[aria-label="Export PNG"]');
    if(png)png.hidden=!v || ['table','kpi'].includes(v.kind);
    if(!v){old.append(element('h3','Build visual'));return;}
    const measures=chartMeasures(report);
    old.append(element('h3','Build visual'),reportSelect('Visual type',[],v.kind,kind=>{
      editVisual(reportKindBindings(report,v,kind,measures));
    },reportVisualFamilies));
    const title=field('Visual title','input',v.title,old);title.placeholder=chartTitle({...v,title:''},report);
    title.onchange=()=>editVisual({title:title.value.trim()});
    const fields=element('div','','report-fields');
    fields.setAttribute('aria-label','Data fields');
    for(const c of report.columns) {
      const item=element('span','','report-field-tag');item.draggable=true;
      item.ondragstart=e=>{e.dataTransfer.effectAllowed='copy';e.dataTransfer.setData(fieldDrag,c);};
      item.ondragend=()=>host.querySelectorAll('.report-drop-target').forEach(node=>node.classList.remove('report-drop-target'));
      item.append(element('b',measures.includes(c)?'#':'Aa'),document.createTextNode(c));fields.append(item);
    }
    old.append(element('h3','Fields'),fields);
    const distribution=reportDistribution(v.kind);
    if(reportCategoryInteractive(v.kind))old.append(fieldBinding('Category','x',reportNumericCategory(v.kind)?measures:report.columns,false));
    if(!distribution && v.kind!=='candlestick' && report.measures?.length)old.append(reportSelect('Calculated measure',
      [['','Use field aggregation'],...report.measures.map(measure=>[measure.id,measure.name])],v.measure || '',measure=>editVisual({measure})));
    if(v.kind==='candlestick'){
      for(const role of ['open','high','low','close'])old.append(reportSelect(role[0].toUpperCase()+role.slice(1)+' field',
        [['','Choose field'],...reportPairs(measures)],v.ohlc?.[role] || '',value=>editVisual({ohlc:{...v.ohlc,[role]:value}})));
    }else if(!v.measure){
      old.append(fieldBinding('Value','y',distribution?measures:report.columns,!distribution));
      if(!distribution)old.append(reportSelect('Aggregation',reportPairs(v.y?chartAggregates:['Count']),v.aggregate,val=>editVisual({aggregate:val})));
    }
    if(reportSecondary(v.kind))old.append(fieldBinding(v.kind==='combo'?'Line field':'Size field','secondary',measures,false));
    if(reportCategoryInteractive(v.kind))old.append(fieldBinding('Drill down to','drill',report.columns.filter(c=>c!==v.x),true));
    if(v.kind==='gauge'){
      const target=field('Gauge target','input',v.target ?? '',old);
      target.type='number';target.min=0;target.step='any';target.placeholder=v.format==='Percent'?'1':'100';
      target.onchange=()=>{
        if(target.value && !(target.valueAsNumber>0)){target.setCustomValidity('Enter a positive target.');target.reportValidity();return;}
        editVisual({target:target.value?target.valueAsNumber:null});
      };
      target.oninput=()=>target.setCustomValidity('');
    }
    if(v.kind!=='histogram' && !reportPercentStack(v.kind))old.append(reportSelect('Number format',reportPairs(Object.keys(reportFormats)),v.format || 'Number',val=>editVisual({format:val})));
    if(reportUsesSeries(v.kind))old.append(fieldBinding('Series','series',report.columns,true));
    if(reportCategoryInteractive(v.kind) && !['boxplot','pareto','candlestick'].includes(v.kind))old.append(reportSelect('Sort',reportPairs(['Source order','Category A–Z','Value descending','Value ascending']),v.sort,val=>editVisual({sort:val})));
    if(!['kpi','table'].includes(v.kind)){
      const brands=availableBrands(),applied=v.appearance?.brandPalette;
      const options=reportPairs(Object.keys(chartPalettes));
      if(applied)options.push(['applied',applied.name+' (applied)']);
      const control=reportSelect('Palette',options,applied?'applied':v.palette,key=>{
        if(key==='applied')return;
        const kit=brands.find(brand=>'kit:'+brand.id===key),appearance={...v.appearance};
        if(kit){
          appearance.brandPalette={name:kit.name,colors:kit.accents.map(hex=>'#'+hex)};
        }else delete appearance.brandPalette;
        editVisual({palette:kit?v.palette:key,appearance});
      });
      const kits=element('optgroup');kits.label='Brand kits';
      for(const brand of brands)kits.append(new Option(brand.name,'kit:'+brand.id));
      control.querySelector('select').append(kits);
      old.append(control);
      old.append(button('Apply palette to report',()=>commit(()=>{
        report.defaultPalette=v.palette;
        if(applied)report.brandPalette=structuredClone(applied);else delete report.brandPalette;
        for(const page of report.pages)for(const plot of page.visuals){
          plot.palette=v.palette;
          if(applied)plot.appearance={...plot.appearance,brandPalette:structuredClone(applied)};
          else if(plot.appearance)delete plot.appearance.brandPalette;
        }
      })));
    }
    if(!['kpi','table'].includes(v.kind)){
      const tool=(label,glyph,fn)=>visualTools.append(ribbonTool(label,glyph,fn,true));
      tool('Format visual','paint',()=>reportAppearanceDialog(makeDialog,v,appearance=>editVisual({appearance})));
      if(reportReferenceKinds.includes(v.kind) || reportLinearKinds.includes(v.kind)){
        tool('Analytics','chart',()=>reportAnalyticsDialog(makeDialog,v,analytics=>editVisual({analytics})));
      }
      if(reportSupportsErrorBars(v.kind))tool('Error bars','filter',()=>reportErrorBarsDialog(makeDialog,v,report,errorBars=>editVisual({errorBars})));
      if(reportFacetKinds.includes(v.kind))tool('Small multiples','grid',()=>reportFacetsDialog(makeDialog,v,report,facets=>editVisual({facets})));
    }
    old.append(reportVisualFilters(v,report,makeDialog,editVisual));
    const operations=element('div','','report-mini-actions'),items=page().visuals,index=items.indexOf(v);
    const move=offset=>commit(()=>{const list=page().visuals;list.splice(index+offset,0,list.splice(index,1)[0]);});
    const earlier=ribbonTool('Move visual earlier','previous',()=>move(-1)),later=ribbonTool('Move visual later','next',()=>move(1));
    earlier.disabled=index===0;later.disabled=index===items.length-1;
    operations.append(earlier,later,ribbonTool(v.wide?'Use half width':'Use full width','layout',()=>editVisual({wide:!v.wide})),
      ribbonTool('Duplicate visual','copy',()=>commit(()=>{const next={...v,id:crypto.randomUUID()};page().visuals.splice(index+1,0,next);visualId=next.id;})),
      ribbonTool('Remove visual','trash',()=>commit(()=>{page().visuals.splice(index,1);visualId=page().visuals[0]?.id;cross=null;})));
    old.append(operations);
    const back=button('Back to visual',()=>[...host.querySelectorAll('.report-card')].find(c=>c.dataset.visual===visualId)?.querySelector('button')?.focus(),'report-inspector-back');
    old.append(back);
  }
  function showData(area) {
    const filter=element('input');filter.type='search';filter.placeholder='Search rows';filter.setAttribute('aria-label','Search data');filter.value=dataSearch;
    const result=element('div','','report-data-results');
    const renderRows=()=>{
      const query=dataSearch.trim().toLowerCase(),rows=chartFilteredRows(report,page(),cross).filter(r=>!query || r.some(v=>v.toLowerCase().includes(query)));
      dataPage=Math.min(dataPage,Math.max(0,Math.ceil(rows.length/50)-1));
      const bar=element('div','','report-data-footer'),prev=ribbonTool('Previous rows','previous',()=>{dataPage--;renderRows();}),next=ribbonTool('Next rows','next',()=>{dataPage++;renderRows();});
      prev.disabled=!dataPage;next.disabled=(dataPage+1)*50>=rows.length;
      bar.append(element('span',rows.length?((dataPage*50+1)+'–'+Math.min(rows.length,(dataPage+1)*50)+' of '+rows.length+' rows'):'0 rows'),prev,next,
        ribbonTool('Download data CSV','export',()=>chartExportCsv(file.name+' data',[report.columns,...rows]),true));
      result.replaceChildren(reportTable(report.columns,rows.slice(dataPage*50,(dataPage+1)*50)),bar);
    };
    filter.oninput=()=>{dataPage=0;dataSearch=filter.value;renderRows();};
    area.append(filter,result);renderRows();
  }
  function selectPage(p){
    pageId=p.id;visualId=p.visuals[0]?.id;cross=null;dataPage=0;
    host.scrollTop=0;drills.clear();
  }
  function movePage(id,target){
    const from=report.pages.findIndex(p=>p.id===id);
    if(from===-1 || from===target || target<0 || target>=report.pages.length)return;
    commit(()=>{
      const [moved]=report.pages.splice(from,1);
      report.pages.splice(target,0,moved);
      if(pageId!==id)selectPage(moved);
    });
    tabs.children[target].focus({preventScroll:true});
  }
  function pageTools() {
    tabs.replaceChildren();pageActions.replaceChildren();
    for(const p of report.pages) {
      const tab=button(p.name,()=>{
        selectPage(p);draw();
        tabs.querySelector('[aria-current="page"]').focus({preventScroll:true});
      });
      tab.title=p.name+' · Drag or use Alt + arrow keys to reorder';tab.setAttribute('aria-pressed',String(p===page()));
      tab.setAttribute('aria-keyshortcuts','Alt+ArrowLeft Alt+ArrowRight');
      tab.draggable=true;
      tab.ondragstart=event=>{
        event.dataTransfer.effectAllowed='move';
        event.dataTransfer.setData(pageDrag,p.id);
      };
      tab.ondragend=()=>tabs.querySelectorAll('.report-drop-target').forEach(node=>node.classList.remove('report-drop-target'));
      addReportDrop(tab,pageDrag,'move',id=>movePage(id,report.pages.indexOf(p)));
      if(p===page())tab.setAttribute('aria-current','page');
      tab.onkeydown=event=>{
        const current=report.pages.indexOf(p);
        if(event.altKey && ['ArrowLeft','ArrowRight'].includes(event.key)){
          event.preventDefault();movePage(p.id,current+(event.key==='ArrowLeft'?-1:1));return;
        }
        const index={ArrowLeft:current-1,ArrowRight:current+1,Home:0,End:report.pages.length-1}[event.key];
        if(index===undefined)return;
        event.preventDefault();tabs.children[(index+report.pages.length)%report.pages.length].click();
      };
      tabs.append(tab);
    }
    const rename=()=>askName('Rename report page',page().name,name=>commit(()=>{page().name=name;}));
    pageActions.append(ribbonTool('Add report page','plus',()=>commit(()=>{
      let n=report.pages.length+1;while(report.pages.some(p=>p.name==='Page '+n))n++;
      const next=newChartPage('Page '+n);report.pages.push(next);selectPage(next);
    })),ribbonTool('Rename report page','draft',rename),
      ribbonTool('Duplicate report page','copy',()=>commit(()=>{
        const copy=structuredClone(page());copy.id=crypto.randomUUID();
        const base=copy.name+' copy';copy.name=base;
        for(let n=2;report.pages.some(p=>p.name===copy.name);n++)copy.name=base+' '+n;
        for(const visual of copy.visuals)visual.id=crypto.randomUUID();
        report.pages.splice(report.pages.indexOf(page())+1,0,copy);selectPage(copy);
      })));
    const remove=ribbonTool('Remove report page','trash',()=>commit(()=>{
      if(report.bookmarks)report.bookmarks=report.bookmarks.filter(item=>item.pageId!==pageId);
      const index=report.pages.indexOf(page());report.pages.splice(index,1);
      selectPage(report.pages[Math.min(index,report.pages.length-1)]);
    }));
    remove.disabled=report.pages.length===1;pageActions.append(remove);
    const active=tabs.querySelector('[aria-current="page"]');
    if(active && tabs.scrollWidth>tabs.clientWidth)active.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  function draw() {
    stopPlots();const ticket=++renderId;
    host.replaceChildren();tools.replaceChildren();visualTools.replaceChildren();
    pages.hidden=!report.columns.length;
    const addTool=(label,glyph,fn,show=true)=>{const t=ribbonTool(label,glyph,fn,show);tools.append(t);return t;};
    addTool('Undo report change','undo',()=>travel(undo,redo),false).disabled=!undo.length;
    addTool('Redo report change','redo',()=>travel(redo,undo),false).disabled=!redo.length;
    if(report.columns.length){
      for(const tab of ['Report','Data'])addTool(tab,tab==='Report'?'layout':'grid',()=>{mode=tab;host.scrollTop=0;draw();}).setAttribute('aria-pressed',String(mode===tab));
      addTool('Chart gallery','chart',chartGallery);
      addTool('Add visual','plus',addVisual,false);
      if(mode==='Report')tools.append(visualTools);
    }
    addTool('Data source','sheet',chooseData);
    if(canRefresh()){
      addTool(report.source.databaseId?'Refresh database':report.source.url?'Refresh live feed':'Refresh worksheet','refresh',()=>refreshData(),false);
      addTool('Automatic refresh','calendar',configureRefresh,true);
    }
    if(!report.columns.length) {
      const empty=element('div','','report-start');
      empty.append(outlineIcon('chart'),element('h2','Build a report'),element('p','Choose a worksheet, import a CSV or connect a live data feed.'),button('Choose data',chooseData,'primary'));
      host.append(empty);return;
    }
    addTool('Join worksheet','link',chooseJoin);
    addTool('Prepare data','filter',editPreparation);
    addTool('Measures','sum',editMeasures);
    addTool('Bookmarks','star',editBookmarks);
    addTool('Calculated field','sum',()=>reportCalculationDialog(makeDialog,report,(calc,data)=>commit(()=>{
      Object.assign(report,data);report.calculations=[...(report.calculations || []),calc];
    })));
    if (visual() && mode==='Report') {
      addTool('Insert into Office','plus',()=> {
        const {shape,points,panels}=visualData(visual());
        try { chooseOfficeTarget(makeDialog,reportOfficeFigures(shape,points,panels),shape.title,file.parent); }
        catch(error) { workspaceAlert(error.message); }
      });
      addTool('Export visual','export',()=>{
        const v=visual(),{shape,points:rows,panels}=visualData(v);
        if(panels){
          if(panels.issue){workspaceAlert(panels.issue);return;}
          const card=[...host.querySelectorAll('.report-card')].find(box=>box.dataset.visual===v.id);
          const svg=reportPanelsSvg(card?.querySelector('.report-facets'),plots);
          if(svg)downloadFile(chartTitle(v,report)+'.svg','image/svg+xml',svg);
          else workspaceAlert('Wait for the panels to render before exporting the visual.');
          return;
        }
        const plot=plots.get([...host.querySelectorAll('.report-card')].find(b=>b.dataset.visual===v.id)?.querySelector('.report-plot'));
        if (plot) downloadFile(chartTitle(v,report)+'.svg','image/svg+xml',plot.renderToSVGString());
        else if((v.kind==='boxplot' || v.kind==='candlestick' || reportSecondary(v.kind)) && rows.length)chartExportCsv(chartTitle(v,report),reportOfficeVisual(shape,rows).matrix);
        else if(rows.length)chartExportCsv(chartTitle(v,report),[['Category','Series','Value'],...rows.map(p=>[p.x,p.series,p.value])]);
        else workspaceAlert('This visual has no data to export.');
      });
      addTool('Export PNG','export',async()=>{
        const v=visual(),card=[...host.querySelectorAll('.report-card')].find(box=>box.dataset.visual===v.id);
        const grid=card?.querySelector('.report-facets');
        const svg=grid?reportPanelsSvg(grid,plots):plots.get(card?.querySelector('.report-plot'))?.renderToSVGString();
        if(!svg){workspaceAlert('Wait for the visual to render before exporting.');return;}
        try{await chartDownloadPng(chartTitle(v,report),svg);}
        catch{workspaceAlert('The chart image could not be exported.');}
      });
      addTool('Export visual values','sheet',()=>{
        const {shape,points,panels}=visualData(visual());
        if(panels?.issue){workspaceAlert(panels.issue);return;}
        if(!points.length && !panels){workspaceAlert('This visual has no data to export.');return;}
        const groups=panels?.groups || [{points}];
        if(!panels && (shape.kind==='boxplot' || shape.kind==='candlestick' || reportSecondary(shape.kind))){
          chartExportCsv(shape.title,reportOfficeVisual(shape,points).matrix);return;
        }
        const intervals=groups.some(group=>group.points.some(point=>point.interval));
        chartExportCsv(shape.title,[[...(panels?[shape.facets.field]:[]),'Category','Series','Value',
          ...(intervals?['Lower bound','Upper bound']:[])],...groups.flatMap(({label,points})=>points.map(p=>[
          ...(panels?[label]:[]),p.x,p.series,p.value,...(intervals?p.interval || ['','']:[])
        ]))]);
      });
    }
    const meta=element('div','','report-meta');
    const book=report.source.sheetId && findSource(report.source.sheetId);
    const sourceName=book?button(book.name,()=>{
      const current=findSource(book.id);
      if(current)openWorkspaceFile(current);
      else setRefreshStatus('The linked worksheet is unavailable.');
    },'report-source-link'):element('strong',report.source.name);
    if(book)sourceName.title='Open source worksheet';
    meta.append(outlineIcon('sheet'),sourceName,element('span',[report.source.tab,report.rows.length.toLocaleString()+(report.rows.length===1?' row':' rows'),report.columns.length+(report.columns.length===1?' field':' fields')].filter(Boolean).join(' · ')));
    if(report.source.sheetId){
      const inputs=[report.source,...(report.source.joins || [])];
      const versions=inputs.map(input=>[input,findSource(input.sheetId)]);
      const status=versions.some(([,file])=>!file)?'Source unavailable · saved snapshot':
        versions.some(([,file])=>file.responseSourceForm)?'Linked form · refresh for latest responses':
        versions.some(([input,file])=>input.stamp && input.stamp!==sourceStamp(file))?'Worksheet changed · refresh available':
        versions.some(([input])=>!input.stamp)?'Saved snapshot · refresh to check':'Worksheet snapshot up to date';
      const label=element('span',status,'report-source-status');label.setAttribute('role','status');meta.append(label);
    }
    if(canRefresh()){
      const label=element('span',refreshStatus,'report-refresh-status');label.setAttribute('role','status');meta.append(label);
    }
    host.append(meta);pageTools();
    const slicer=element('div','','report-slicer');
    slicer.append(outlineIcon('filter'),reportSelect('Page filter',[['','All fields'],...reportPairs(report.columns)],page().filterField,val=>commit(()=>{page().filterField=val;page().filterValue=null;dataPage=0;cross=null;})));
    const filterIndex=report.columns.indexOf(page().filterField);
    if(filterIndex>=0) {
      const values=[...new Set(report.rows.map(r=>r[filterIndex]))].sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));
      slicer.append(reportSelect('Filter value',[['','All values'],...values.map((v,i)=>[String(i),v || '(blank)'])],page().filterValue===null?'':String(values.indexOf(page().filterValue)),
        val=>commit(()=>{page().filterValue=val===''?null:values[Number(val)];dataPage=0;cross=null;})));
    }
    slicer.append(ribbonTool('Add filter rule','plus',()=>reportFilterDialog(makeDialog,report,r=>commit(()=>{
      page().filters=[...(page().filters || []),r];cross=null;drills.clear();dataPage=0;
    })),true));
    (page().filters || []).forEach((rule,i)=>{
      const label=[rule.field,rule.op.toLowerCase(),rule.value].filter(Boolean).join(' ');
      const remove=button(label+' ×',()=>commit(()=>{page().filters.splice(i,1);cross=null;drills.clear();dataPage=0;}),'report-clear-filter');
      remove.setAttribute('aria-label','Remove filter '+label);slicer.append(remove);
    });
    if(cross)slicer.append(button(cross.field+' · '+(cross.value || '(blank)')+' ×',()=>{cross=null;draw();},'report-clear-filter'));
    host.append(slicer);
    if(mode==='Data') {const data=element('section','','report-data');host.append(data);showData(data);return;}
    const layout=element('div','','report-layout'),canvas=element('section','','report-canvas'),inspector=element('aside','','report-inspector');
    canvas.setAttribute('aria-label','Report canvas');layout.append(canvas,inspector);host.append(layout);
    for(const v of page().visuals) canvas.append(card(v,ticket));
    if(!page().visuals.length)canvas.append(button('Add first visual',addVisual,'report-add-first'));
    syncInspector();
  }
  draw();
  scheduleRefresh();
  if(refreshTimer){queueMicrotask(onVisibility);}
  document.addEventListener('visibilitychange',onVisibility);
  if(options.chooseData)queueMicrotask(()=>{if(!disposed)chooseData();});
  return {content:()=>report,dispose:()=>{
    disposed=true;renderId++;dismiss();stopPlots();clearInterval(refreshTimer);refreshRequest?.abort();
    document.removeEventListener('visibilitychange',onVisibility);
  }};
}

function addReportDrop(target,type,effect,onDrop) {
  target.ondragover=event=>{
    if(!event.dataTransfer.types.includes(type))return;
    event.preventDefault();
    event.dataTransfer.dropEffect=effect;
    target.classList.add('report-drop-target');
  };
  target.ondragleave=event=>{
    if(!target.contains(event.relatedTarget))target.classList.remove('report-drop-target');
  };
  target.ondrop=event=>{
    target.classList.remove('report-drop-target');
    if(!event.dataTransfer.types.includes(type))return;
    event.preventDefault();
    onDrop(event.dataTransfer.getData(type));
  };
}

function reportOptionSection(box,title){
  const section=element('fieldset','','report-option-section');
  section.append(element('legend',title));
  box.append(section);
  return section;
}
function reportAppearanceDialog(makeDialog,visual,apply){
  const box=makeDialog('Format visual'),appearance={...visual.appearance};
  const controls=[];
  function select(parent,label,key,options,initial,convert=value=>value){
    const control=reportSelect(label,options,String(appearance[key] ?? initial),()=>{});
    parent.append(control);controls.push([key,()=>convert(control.querySelector('select').value)]);
  }
  function text(parent,label,key,value='',type='text'){
    const control=field(label,'input',appearance[key] ?? value,parent);
    control.type=type;if(type==='text')control.maxLength=120;
    if(type==='number')control.step='any';
    controls.push([key,()=>type==='number'?(control.value===''?undefined:control.valueAsNumber):control.value.trim() || undefined]);
    return control;
  }
  function toggle(parent,label,key){
    select(parent,label,key,[['auto','Default'],['true','On'],['false','Off']],'auto',value=>value==='auto'?undefined:value==='true');
  }
  function optionalColor(parent,label,key,initial){
    const enabled=field('Use custom '+label.toLowerCase(),'input','',parent);
    enabled.type='checkbox';enabled.checked=Boolean(appearance[key]);enabled.parentElement.classList.add('report-option-check');
    const color=field(label,'input',appearance[key] || initial,parent);color.type='color';
    enabled.onchange=()=>{color.disabled=!enabled.checked;};
    enabled.onchange();controls.push([key,()=>enabled.checked?color.value:undefined]);
  }
  const general=reportOptionSection(box,'Marks and labels');
  if(reportHasLegend(visual.kind))select(general,'Legend position','legend',reportPairs(reportLegendPositions),'Auto',value=>value==='Auto'?undefined:value);
  if(reportHasLabels(visual.kind)){
    const modes=reportPieKinds.includes(visual.kind)?reportLabelModes:reportLabelModes.slice(0,3);
    if(!modes.includes(appearance.labels))delete appearance.labels;
    select(general,'Data labels','labels',reportPairs(modes),'Auto',value=>value==='Auto'?undefined:value);
  }
  toggle(general,'Tooltips','tooltips');
  optionalColor(general,'Primary color','color',reportPaletteColors(visual)?.[0] || '#8ab4ff');
  optionalColor(general,'Chart background','background','#080808');
  if(reportCartesian(visual.kind)){
    const axes=reportOptionSection(box,'Axes and navigation');
    toggle(axes,'Horizontal axis','horizontalAxis');
    toggle(axes,['combo','pareto'].includes(visual.kind)?'Primary vertical axis':'Vertical axis','verticalAxis');
    text(axes,'Horizontal axis title','horizontalTitle');text(axes,'Vertical axis title','verticalTitle');
    if(reportNumericCategory(visual.kind)){
      text(axes,'Horizontal axis minimum','horizontalMinimum','','number');
      text(axes,'Horizontal axis maximum','horizontalMaximum','','number');
    }
    if(!reportNumericCategory(visual.kind) && !reportHorizontalKinds.includes(visual.kind)){
      select(axes,'Horizontal label angle','rotation',[[0,'0°'],[30,'30°'],[45,'45°'],[60,'60°'],[90,'90°']],0,Number);
    }
    toggle(axes,'Grid lines','grid');toggle(axes,'Zoom slider','zoom');
    if(reportLogKinds.includes(visual.kind)){
      select(axes,'Value scale','scale',reportPairs(['Linear','Logarithmic']),'Linear');
    }
    if(!reportPercentStack(visual.kind) && visual.kind!=='heatmap'){
      text(axes,'Value axis minimum','minimum','','number');
      text(axes,'Value axis maximum','maximum','','number');
    }
  }
  if(['combo','pareto'].includes(visual.kind)){
    const secondary=reportOptionSection(box,'Secondary vertical axis');
    toggle(secondary,'Show secondary axis','secondaryAxis');
    text(secondary,'Secondary axis title','secondaryTitle');
    if(visual.kind==='combo'){
      toggle(secondary,'Use the same scale for both series','sharedValueAxis');
      text(secondary,'Secondary axis minimum','secondaryMinimum','','number');
      text(secondary,'Secondary axis maximum','secondaryMaximum','','number');
    }
  }
  if(['line','step','area','stackArea','percentArea','combo'].includes(visual.kind)){
    const line=reportOptionSection(box,'Lines');
    toggle(line,'Point markers','markers');
    if(visual.kind!=='step')toggle(line,'Smooth lines','smooth');
  }
  if(reportThresholdKinds.includes(visual.kind)){
    const conditional=reportOptionSection(box,'Conditional color');
    const threshold=text(conditional,'Color at or above','threshold','','number');
    const color=field('Threshold color','input',appearance.thresholdColor || '#ee9271',conditional);color.type='color';
    controls.push(['thresholdColor',()=>threshold.value===''?undefined:color.value]);
  }
  const status=element('p','','report-status');status.setAttribute('role','status');
  box.append(button('Apply formatting',()=>{
    for(const [key,read] of controls){
      const value=read();
      if(value===undefined)delete appearance[key];else appearance[key]=value;
    }
    if(!validChartAppearance(appearance)){
      status.textContent=appearance.scale==='Logarithmic'?'Use positive bounds in increasing order for a logarithmic axis.':
        'Use valid numbers and set the minimum below the maximum.';return;
    }
    apply(Object.keys(appearance).length?appearance:undefined);box.close();
  },'primary'),button('Reset formatting',()=>{apply(undefined);box.close();}),status);
}
function reportAnalyticsDialog(makeDialog,visual,apply){
  const box=makeDialog('Chart analytics');
  const analytics=structuredClone(visual.analytics || {references:[],trend:'None',window:3});
  const status=element('p','','report-status');status.setAttribute('role','status');
  if(reportReferenceKinds.includes(visual.kind)){
    const section=reportOptionSection(box,'Reference lines and bands'),list=element('ul','','report-prep-list');
    section.append(list);
    const type=reportSelect('Reference type',reportPairs(reportReferenceTypes),'Constant',update);
    section.append(type);
    const axis=reportNumericCategory(visual.kind)?reportSelect('Reference axis',
      [['value','Vertical'],['horizontal','Horizontal']],'value',()=>{}).querySelector('select'):null;
    if(axis)section.append(axis.parentElement);
    const label=field('Reference label','input','',section);label.maxLength=120;
    const start=field('Reference value','input','',section),end=field('Band upper value','input','',section),
      percentile=field('Reference percentile','input','75',section);
    for(const input of [start,end,percentile]){input.type='number';input.step='any';}
    const styles=reportSelect('Line style',[['solid','Solid'],['dashed','Dashed'],['dotted','Dotted']],'dashed',()=>{});
    section.append(styles);
    const color=field('Reference color','input','#90b9ff',section);color.type='color';
    let selected=-1;
    const currentType=()=>type.querySelector('select').value;
    function update(){
      const kind=currentType();
      start.parentElement.hidden=!['Constant','Band'].includes(kind);
      end.parentElement.hidden=kind!=='Band';
      styles.hidden=kind==='Band';
      percentile.parentElement.hidden=kind!=='Percentile';
    }
    const save=button('Add reference',()=>{
      if(selected<0 && analytics.references.length>=10){status.textContent='A visual supports up to ten references.';return;}
      const type=currentType();
      const reference={type,label:label.value.trim(),color:color.value,style:styles.querySelector('select').value,
        ...(axis?.value==='horizontal'?{axis:'horizontal'}:{}),
        ...(['Constant','Band'].includes(type)?{value:start.valueAsNumber}:{}),
        ...(type==='Band'?{end:end.valueAsNumber}:{}),
        ...(type==='Percentile'?{percentile:percentile.valueAsNumber}:{})};
      if(!validChartReference(reference)){
        status.textContent='Enter valid reference values. For a band, set the lower value below the upper value.';return;
      }
      if(selected<0)analytics.references.push(reference);else analytics.references[selected]=reference;
      selected=-1;label.value='';status.textContent='';draw();
    });
    section.append(save);
    function draw(){
      save.textContent=selected<0?'Add reference':'Update reference';
      list.replaceChildren(...analytics.references.map((reference,index)=>{
        const item=element('li');
        item.append(button(reference.label || reference.type,()=>{
          selected=index;type.querySelector('select').value=reference.type;
          if(axis)axis.value=reference.axis || 'value';
          label.value=reference.label;color.value=reference.color;styles.querySelector('select').value=reference.style;
          start.value=reference.value ?? '';end.value=reference.end ?? '';percentile.value=reference.percentile ?? 75;
          update();draw();
        }),ribbonTool('Remove reference '+(index+1),'trash',()=>{
          analytics.references.splice(index,1);selected=-1;draw();
        }));
        return item;
      }));
    }
    update();draw();
  }
  if(reportLinearKinds.includes(visual.kind)){
    const section=reportOptionSection(box,'Trend');
    const windowSize=field('Moving average period','input',analytics.window,section);
    windowSize.type='number';windowSize.min=2;windowSize.max=100;windowSize.step=1;
    windowSize.parentElement.hidden=analytics.trend!=='Moving average';
    windowSize.oninput=()=>{analytics.window=windowSize.valueAsNumber;};
    const kinds=reportTrendTypes.filter(kind=>kind!=='Moving average' || reportMovingKinds.includes(visual.kind));
    const trend=reportSelect('Trend overlay',reportPairs(kinds),kinds.includes(analytics.trend)?analytics.trend:'None',value=>{
      analytics.trend=value;windowSize.parentElement.hidden=value!=='Moving average';
    });
    section.prepend(trend);
  }
  let timeOptions;
  if(reportTimeKinds.includes(visual.kind)){
    const section=reportOptionSection(box,'Time-series analysis');
    function toggle(label,enabled){
      const input=field(label,'input','',section);
      input.type='checkbox';input.checked=enabled;input.parentElement.classList.add('report-option-check');
      return input;
    }
    function number(label,value,min,max,step=1){
      const input=field(label,'input',value,section);
      Object.assign(input,{type:'number',min,max,step});
      return input;
    }
    const forecasting=toggle('Show forecast',Boolean(analytics.forecast));
    const periods=number('Forecast periods',analytics.forecast ?? 6,1,60);
    const season=number('Season length (optional)',analytics.seasonLength ?? '',2,52);
    const detect=toggle('Detect anomalies',Boolean(analytics.anomaly));
    const lookback=number('Anomaly lookback',analytics.anomaly?.window ?? 7,5,60);
    const threshold=number('Anomaly threshold',analytics.anomaly?.threshold ?? 3.5,2,10,.1);
    function showFields(){
      periods.parentElement.hidden=season.parentElement.hidden=!forecasting.checked;
      for(const input of [lookback,threshold])input.parentElement.hidden=!detect.checked;
    }
    forecasting.onchange=detect.onchange=showFields;showFields();
    section.append(element('p','Forecasts show a 95% prediction interval. Leave season length blank for a linear trend. Anomalies are measured against preceding observations.','report-muted'));
    timeOptions=()=>{
      if(forecasting.checked)analytics.forecast=periods.valueAsNumber;else delete analytics.forecast;
      if(forecasting.checked && season.value!=='')analytics.seasonLength=season.valueAsNumber;else delete analytics.seasonLength;
      if(detect.checked)analytics.anomaly={window:lookback.valueAsNumber,threshold:threshold.valueAsNumber};else delete analytics.anomaly;
    };
  }
  box.append(button('Apply analytics',()=>{
    timeOptions?.();
    if(!validChartAnalytics(analytics)){
      status.textContent='Use 2–100 periods for a moving average, 1–60 for a forecast, 2–52 for season length, and an anomaly lookback of 5–60 with a threshold of 2–10.';
      return;
    }
    apply(analytics);box.close();
  },'primary'),button('Reset analytics',()=>{apply(undefined);box.close();}),status);
}

function reportErrorBarsDialog(makeDialog,visual,report,apply){
  const box=makeDialog('Error bars'),settings=visual.errorBars;
  const mode=reportSelect('Interval source',[['Off','Off'],['Percent','Percent of plotted value'],['Fields','Lower and upper fields']],settings?.mode || 'Off',update);
  box.append(mode);
  const options=[['','Choose a field'],...reportPairs(report.columns)];
  const lower=reportSelect('Lower bound field',options,settings?.lower || '',()=>{});
  const upper=reportSelect('Upper bound field',options,settings?.upper || '',()=>{});
  const aggregate=reportSelect('Combine bounds',reportPairs(['Average','Sum','Range']),settings?.aggregate || 'Average',()=>{});
  const percent=field('Error percentage','input',settings?.percent ?? 10,box);
  Object.assign(percent,{type:'number',min:.01,max:1000,step:'any'});
  const description=element('p','Bounds must enclose the plotted value. Range uses the lowest lower bound and highest upper bound.','report-muted');
  const status=element('p','','report-status');status.setAttribute('role','status');
  box.append(lower,upper,aggregate,description,button('Apply error bars',()=>{
    const source=mode.querySelector('select').value;
    const next=source==='Off'?undefined:source==='Percent'?{mode:source,percent:percent.valueAsNumber}:
      {mode:source,lower:lower.querySelector('select').value,upper:upper.querySelector('select').value,aggregate:aggregate.querySelector('select').value};
    if(next && !validChartErrorBars(next)){status.textContent='Choose both bound fields or enter a percentage greater than 0 and up to 1000.';return;}
    apply(next);box.close();
  },'primary'),status);
  function update(source){
    percent.parentElement.hidden=source!=='Percent';
    lower.hidden=upper.hidden=aggregate.hidden=description.hidden=source!=='Fields';
  }
  update(settings?.mode || 'Off');
}

function reportFacetsDialog(makeDialog,visual,report,apply){
  const box=makeDialog('Small multiples'),settings=visual.facets;
  const split=reportSelect('Split by',[['','None'],...reportPairs(report.columns)],settings?.field || '',update);
  const columns=reportSelect('Panel columns',[1,2,3,4].map(n=>[String(n),String(n)]),String(settings?.columns || 2),()=>{});
  box.append(split,columns);
  const scale=field('Use the same value scale in each panel','input','',box);
  scale.type='checkbox';scale.checked=settings?.sharedScale!==false;scale.parentElement.classList.add('report-option-check');
  const help=element('p','Small multiples show up to '+reportFacetLimit+' groups. Filter the visual or page to narrow the results.','report-muted');
  box.append(help,button('Apply small multiples',()=>{
    const field=split.querySelector('select').value;
    apply(field?{field,columns:Number(columns.querySelector('select').value),sharedScale:scale.checked}:undefined);
    box.close();
  },'primary'));
  function update(name){columns.hidden=scale.parentElement.hidden=help.hidden=!name;}
  update(settings?.field || '');
}

function reportPreparationDialog(box,base,existing,onApply){
  let steps=structuredClone(existing),selected=-1;
  const status=element('p','','report-status'),preview=element('div'),list=element('ol','','report-prep-list');
  status.setAttribute('role','status');
  const action=reportSelect('Operation',reportPairs(reportPrepOperations),reportPrepOperations[0],updateFields);
  const column=reportSelect('Field',[],'',()=>{});
  const unpivot=reportSelect('Columns to unpivot',[],'',()=>{});
  const multiple=unpivot.querySelector('select');
  multiple.multiple=true;multiple.size=6;
  const match=field('Match value','input','',box),replacement=field('New value','input','',box);
  const labelName=field('Output label field','input','Attribute',box),valueName=field('Output value field','input','Value',box);
  match.maxLength=replacement.maxLength=4000;
  labelName.maxLength=valueName.maxLength=100;
  const value=node=>node.querySelector('select').value;
  function populate(columns,field='',picked=[]){
    const select=column.querySelector('select');
    select.replaceChildren(new Option('All fields',''),...columns.map(name=>new Option(name,name)));
    select.value=columns.includes(field)?field:'';
    multiple.replaceChildren(...columns.map(name=>new Option(name,name,false,picked.includes(name))));
    updateFields();
  }
  function updateFields(){
    const operation=value(action),select=column.querySelector('select');
    const reshaping=operation==='Unpivot columns';
    const all=['Trim whitespace','Remove blank rows','Remove duplicates'].includes(operation);
    select.options[0].disabled=!all;
    if(!all && !select.value)select.selectedIndex=1;
    column.hidden=reshaping;unpivot.hidden=!reshaping;
    labelName.parentElement.hidden=valueName.parentElement.hidden=!reshaping;
    match.parentElement.hidden=!['Keep matching rows','Replace values'].includes(operation);
    replacement.parentElement.hidden=!['Fill blanks','Replace values'].includes(operation);
  }
  function change(next){
    try{
      const prepared=prepareReportData(base,next);
      steps=next;selected=-1;populate(prepared.columns,value(column));draw();
    }
    catch(error){status.textContent=error.message;}
  }
  const add=button('Add step',()=>{
    if(selected<0 && steps.length>=30){status.textContent='A report supports up to 30 preparation steps.';return;}
    const operation=value(action),reshaping=operation==='Unpivot columns';
    const step=reshaping?{operation,field:'',match:labelName.value.trim(),value:valueName.value.trim(),
      fields:[...multiple.selectedOptions].map(option=>option.value)}:
      {operation,field:value(column),match:match.value,value:replacement.value};
    const next=steps.slice();
    if(selected<0)next.push(step);else next[selected]=step;
    change(next);
  });
  function draw(){
    const result=prepareReportData(base,steps);
    add.textContent=selected<0?'Add step':'Update step';
    status.textContent=result.rows.length.toLocaleString()+' rows after preparation';
    preview.replaceChildren(reportTable(result.columns.slice(0,12),result.rows.slice(0,8).map(row=>row.slice(0,12))));
    list.replaceChildren(...steps.map((step,index)=>{
      const item=element('li'),desc=step.operation+(step.field?' · '+step.field:
        step.fields?' · '+step.fields.join(', '):'');
      const edit=button(desc,()=>{
        selected=index;action.querySelector('select').value=step.operation;
        populate(prepareReportData(base,steps.slice(0,index)).columns,step.field,step.fields);
        if(step.operation==='Unpivot columns'){
          labelName.value=step.match;valueName.value=step.value;
        }else{match.value=step.match;replacement.value=step.value;}
        draw();
      });
      const move=offset=>{
        const next=steps.slice(),target=index+offset;
        [next[target],next[index]]=[next[index],next[target]];
        change(next);
      };
      const earlier=ribbonTool('Move step '+(index+1)+' earlier','previous',()=>move(-1));
      const later=ribbonTool('Move step '+(index+1)+' later','next',()=>move(1));
      earlier.disabled=index===0;later.disabled=index===steps.length-1;
      edit.setAttribute('aria-pressed',String(selected===index));
      item.append(edit,earlier,later,ribbonTool('Remove step '+(index+1),'trash',()=>{
        change(steps.filter((_,i)=>i!==index));
      }));
      return item;
    }));
  }
  box.querySelector('header').after(list,action,column,unpivot);
  box.append(add,element('h3','Preview'),status,preview,
    element('p','Unpivoting clears filters and visual bindings that use removed fields.','report-muted'),button('Apply preparation',()=>{
    try{onApply(steps);box.close();}catch(error){status.textContent=error.message;}
  },'primary'));
  populate(prepareReportData(base,steps).columns);draw();
}
function reportMeasureDialog(makeDialog,report,onApply){
  const box=makeDialog('Measures'),definitions=structuredClone(report.measures || []),list=element('ul','','report-prep-list');
  box.append(list);
  const name=field('Measure name','input','',box);name.maxLength=80;
  const left=reportSelect('First field',reportPairs(report.columns),report.columns[0],()=>{});
  const right=reportSelect('Second field',reportPairs(report.columns),report.columns[1] || report.columns[0],()=>{});
  const operation=reportSelect('Measure calculation',reportPairs(reportMeasureOperations),reportMeasureOperations[0],updateFields);
  const percentile=field('Percentile','input','90',box);
  percentile.type='number';percentile.min=0;percentile.max=100;percentile.step='any';
  const status=element('p','','report-status');status.setAttribute('role','status');
  let selected='';
  const input=control=>control.querySelector('select');
  function updateFields(){
    const kind=input(operation).value;
    right.hidden=['Median','Percentile'].includes(kind);
    percentile.parentElement.hidden=kind!=='Percentile';
  }
  const saveMeasure=button('Add measure',()=>{
    if(!selected && definitions.length>=40){status.textContent='A report supports up to 40 measures.';return;}
    const measure={id:selected || crypto.randomUUID(),name:name.value.trim(),operation:input(operation).value,
      left:input(left).value,right:right.hidden?'':input(right).value,
      ...(percentile.parentElement.hidden?{}:{percentile:percentile.valueAsNumber})};
    if(!validReportMeasure(measure,report.columns)){
      status.textContent='Enter a name and choose the fields or percentile for this calculation.';return;
    }
    if(definitions.some(item=>item.id!==selected && item.name.toLowerCase()===measure.name.toLowerCase())){
      status.textContent='Choose a different measure name.';return;
    }
    if(selected)definitions.splice(definitions.findIndex(item=>item.id===selected),1,measure);
    else definitions.push(measure);
    selected='';name.value='';draw();name.focus();
  });
  function draw(){
    status.textContent='';
    saveMeasure.textContent=selected?'Update measure':'Add measure';
    list.replaceChildren(...definitions.map(measure=>{
      const item=element('li'),choose=button(measure.name+' · '+measure.operation,()=>{
        selected=measure.id;name.value=measure.name;input(operation).value=measure.operation;
        input(left).value=measure.left;input(right).value=measure.right || report.columns[0];
        percentile.value=measure.percentile ?? 90;updateFields();draw();name.focus();
      });
      choose.setAttribute('aria-pressed',String(selected===measure.id));
      item.append(choose,ribbonTool('Remove '+measure.name,'trash',()=>{
        definitions.splice(definitions.findIndex(item=>item.id===measure.id),1);
        if(selected===measure.id){selected='';name.value='';}
        draw();
      }));
      return item;
    }));
  }
  percentile.parentElement.before(operation,left,right);
  box.append(saveMeasure,status,button('Apply measures',()=>{onApply(definitions);box.close();},'primary'));
  updateFields();draw();
}

function reportCalculationDialog(makeDialog,report,onApply) {
  const box=makeDialog('Calculated field'),name=field('Field name','input','',box);
  const left=reportSelect('First field',reportPairs(report.columns),report.columns[0],()=>{}),
    right=reportSelect('Second field',reportPairs(report.columns),report.columns[1] || report.columns[0],()=>{});
  const op=reportSelect('Operation',reportPairs(reportOperations),'Add',value=>{right.hidden=['Month','Year'].includes(value);});
  const status=element('p','','report-status');status.setAttribute('role','status');
  const value=node=>node.querySelector('select').value;
  box.append(left,op,right,button('Create field',()=>{
    const data={columns:report.columns,rows:report.rows},calc={name:name.value.trim(),left:value(left),right:value(right),op:value(op)};
    try {addReportCalculation(data,calc);onApply(calc,data);box.close();}
    catch(error){status.textContent=error.message;}
  },'primary'),status);
  name.focus();
}
function reportFromWorksheet(sheet) {
  const report = {...create('Chart', sheet.name + ' report'), parent:sheet.parent};
  openWorkspaceFile(report, true, {chooseData:true, sheetId:sheet.id});
}

function chartLibrarySources() {
  const area=element('section','','report-library'),list=element('div','','report-library-list');
  const sheets=files.filter(f=>f.type==='Sheet' && !f.trash).sort((a,b)=>b.updated-a.updated);
  if(sheets.length) {
    area.append(element('h2','Start from a worksheet'),list);
    for(const sheet of sheets) {
      const entry=button('',()=>reportFromWorksheet(sheet));
      entry.append(outlineIcon('sheet'),document.createTextNode(sheet.name));list.append(entry);
    }
  }
  return area;
}
function importChartReport() {
  const picker=element('input');picker.type='file';picker.accept='.json,application/json';
  picker.onchange=async()=>{
    const file=picker.files[0];if(!file)return;
    try {
      if(file.size>12*1024*1024)throw Error('Choose a report file smaller than 12 MB.');
      const incoming=JSON.parse(await file.text());
      if(incoming.type!=='Chart' || !validChartReport(incoming.content))throw Error('Choose a JSON file exported from Charts.');
      incoming.content.refreshSeconds=0;
      openWorkspaceFile(create('Chart',String(incoming.name || 'Imported report'),incoming.content),true);
    }catch(error){workspaceAlert(error.message);}
  };
  picker.click();
}

function reportVisualFilters(visual,report,makeDialog,apply) {
  const section=element('section','','report-visual-filters');
  const filters=visual.filters || [];
  const add=button('Add visual filter',()=>reportFilterDialog(makeDialog,report,
    rule=>apply({filters:[...filters,rule]}),'Add visual filter'));
  add.disabled=!report.columns.length || filters.length>=30;
  section.append(element('h3','Visual filters'),add);
  if(filters.length>1) section.append(reportSelect('Match visual filters',
    [['all','All rules'],['any','Any rule']],visual.filterMode || 'all',filterMode=>apply({filterMode})));
  for(const [index,rule] of filters.entries()){
    const label=[rule.field,rule.op.toLowerCase(),rule.value].filter(Boolean).join(' ');
    const remove=button(label+' ×',()=>apply({filters:filters.filter((_,i)=>i!==index)}),'report-clear-filter');
    remove.setAttribute('aria-label','Remove visual filter '+label);
    section.append(remove);
  }
  return section;
}

function reportFilterDialog(makeDialog,report,apply,title='Add filter rule') {
  const box=makeDialog(title);
  const column=reportSelect('Filter field',reportPairs(report.columns),report.columns[0],()=>{});
  const op=reportSelect('Condition',reportPairs(reportFilterOps),'Equals',v=>{value.parentElement.hidden=reportBlankFilterOps.includes(v);});
  box.append(column,op);
  const value=field('Comparison value','input','',box);
  const status=element('p','','report-status');status.setAttribute('role','status');
  box.append(button('Apply filter',()=>{
    const condition=op.querySelector('select').value;
    const cmp=value.value;
    if (reportNumericFilterOps.includes(condition) && chartNumber(cmp)===null) {
      status.textContent='Enter a number to compare.';value.focus();return;
    }
    apply({field:column.querySelector('select').value,op:condition,value:reportBlankFilterOps.includes(condition)?'':cmp});box.close();
  },'primary'),status);
}

async function saveReportArtifact(target, previous, visuals, sourceBlob) {
  const format = nativeExport[target.type];
  const base = sourceBlob || (target.officeBlob ? await savedOfficeBlob(target) : format[3](target));
  const bytes = await insertOfficeVisuals(target,visuals,base);
  if(previous?.officeBlob && window.betaAccount) {
    await betaFlush();
    const {id}=await (await betaRequest('/beta/office/open',{method:'POST',body:JSON.stringify({local:previous.id})})).json();
    const updated=await (await betaRequest('/beta/office/'+id+'/insert-chart',{method:'POST',headers:{'If-Match':previous.officeBlob},body:bytes})).json();
    await betaRefresh();return updated;
  }
  const saved = await commitOfficeBlob({...target,officeExtension:format[1],officeExcerpt:[target.officeExcerpt || assistantFileText(target),...visuals.map(v=>v.title)].filter(Boolean).join('\n').slice(0,36000)},previous,bytes);
  if (window.betaAccount) await betaFlush();
  return saved;
}

async function reportPng(svg){
  const url=URL.createObjectURL(new Blob([svg],{type:'image/svg+xml;charset=utf-8'}));
  try{
    const image=new Image();
    image.src=url;
    await image.decode();
    const scale=Math.min(2,4096/Math.max(image.naturalWidth,image.naturalHeight));
    const canvas=document.createElement('canvas');
    canvas.width=Math.max(1,Math.round(image.naturalWidth*scale));
    canvas.height=Math.max(1,Math.round(image.naturalHeight*scale));
    const ctx=canvas.getContext('2d');
    ctx.fillStyle='#080808';
    ctx.fillRect(0,0,canvas.width,canvas.height);
    ctx.drawImage(image,0,0,canvas.width,canvas.height);
    const png=await new Promise(resolve=>canvas.toBlob(resolve,'image/png'));
    if(!png)throw Error('PNG encoding failed.');
    return png;
  }finally{URL.revokeObjectURL(url);}
}

async function chartDownloadPng(title,svg){
  downloadFile(title+'.png','image/png',await reportPng(svg));
}

async function renderOfficeChartImage({shape,points}){
  const issue=reportPlotIssue(shape,points);if(issue)throw Error(issue);
  const engine=await chartLibrary('plot'),target=element('div','','report-export-plot');
  target.setAttribute('aria-hidden','true');document.body.append(target);
  let plot;
  try{
    plot=engine.init(target,null,{renderer:'svg'});
    drawReportPlot(plot,shape,points,[]);
    const width=target.clientWidth,height=target.clientHeight;
    const svg=new DOMParser().parseFromString(plot.renderToSVGString(),'image/svg+xml').documentElement;
    const ns=svg.namespaceURI,frame=document.createElementNS(ns,'svg'),background=document.createElementNS(ns,'rect');
    const header=document.createElementNS(ns,'text'),title=shape.title || chartTitle(shape);
    header.setAttribute('font-family','Arial, sans-serif');header.setAttribute('font-size','19');
    header.setAttribute('fill',plot.getOption().textStyle.color);header.textContent=title;
    const measure=document.createElement('canvas').getContext('2d');measure.font='19px Arial';
    if(measure.measureText(title).width>width-32){
      header.setAttribute('textLength',String(width-32));header.setAttribute('lengthAdjust','spacingAndGlyphs');
    }
    header.setAttribute('x','16');header.setAttribute('y','27');
    frame.setAttribute('width',String(width));frame.setAttribute('height',String(height+40));
    background.setAttribute('width','100%');background.setAttribute('height','100%');
    background.setAttribute('fill',shape.appearance?.background || '#080808');
    svg.setAttribute('y','40');frame.append(background,header,svg);
    const png=await reportPng(new XMLSerializer().serializeToString(frame));
    return {bytes:await png.arrayBuffer(),aspect:width/(height+40)};
  }finally{plot?.dispose();target.remove();}
}

function reportPanelsSvg(grid,plots){
  if(!grid)return null;
  const children=[...grid.querySelectorAll('.report-facet')];
  if(!children.some(panel=>plots.has(panel.querySelector('.report-plot'))))return null;
  const frame=grid.getBoundingClientRect(),ns='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(ns,'svg');
  svg.setAttribute('width',Math.ceil(frame.width));svg.setAttribute('height',Math.ceil(frame.height));
  const background=document.createElementNS(ns,'rect');
  background.setAttribute('width','100%');background.setAttribute('height','100%');background.setAttribute('fill','#080808');
  svg.append(background);
  const parser=new DOMParser();
  for(const panel of children){
    const heading=panel.querySelector('h3'),label=heading.getBoundingClientRect();
    const target=panel.querySelector('.report-plot'),bounds=target.getBoundingClientRect(),plot=plots.get(target);
    const title=document.createElementNS(ns,'text');
    title.setAttribute('x',label.left-frame.left);title.setAttribute('y',label.bottom-frame.top-2);
    title.setAttribute('fill','#ddd');title.setAttribute('font-family','sans-serif');title.setAttribute('font-size','13');
    title.textContent=heading.textContent;svg.append(title);
    if(plot){
      const chart=parser.parseFromString(plot.renderToSVGString(),'image/svg+xml').documentElement;
      chart.setAttribute('x',bounds.left-frame.left);chart.setAttribute('y',bounds.top-frame.top);
      svg.append(chart);
    }
  }
  return new XMLSerializer().serializeToString(svg);
}

function reportOfficeFigures(shape,points,panels){
  if(panels?.issue)throw Error(panels.issue);
  const figure=(v,rows)=>{
    const item=reportOfficeVisual(v,rows);
    if(!['table','kpi'].includes(v.kind))item.imageSource={shape:v,points:rows};
    return item;
  };
  if(!panels)return [figure(shape,points)];
  const panelShape=reportPanelVisual(shape,panels);
  return panels.groups.map(group=>figure({...panelShape,title:shape.title+' · '+(group.label || '(blank)')},group.points));
}

function chartInsertOptions(control,kind){
  control.replaceChildren();
  if(reportEditableChartKinds.includes(kind))control.add(new Option(kind==='waterfall'?'Editable floating columns':'Editable chart','native'));
  if(!['table','kpi'].includes(kind))control.add(new Option('Chart image','image'));
  control.add(new Option('Editable data table','table'));
  control.parentElement.hidden=control.options.length===1;
}
function chartInsertFigures(figures,mode){
  return figures.map(({imageSource,...item})=>{
    if(mode==='image')return {...item,chartImage:imageSource};
    if(mode==='table' && item.kind!=='kpi')return {...item,kind:'table'};
    return item;
  });
}

function chooseOfficeTarget(makeDialog,visuals,title,parent) {
  const box=makeDialog('Insert into Office');
  const representation=field('Insert as','select','',box);
  chartInsertOptions(representation,visuals[0].sourceKind || visuals[0].kind);
  const figures=()=>chartInsertFigures(visuals,representation.value);
  const select=element('select');select.setAttribute('aria-label','Destination');
  const candidates=files.filter(f=>!f.trash && ['Doc','Slide'].includes(f.type) && (!f.officeExtension || f.officeExtension===nativeExport[f.type][1]));
  select.add(new Option('New document','Doc'));select.add(new Option('New presentation','Slide'));
  for (const f of candidates) select.add(new Option(f.name+' · '+(f.type==='Doc'?'Document':'Presentation'),f.id));
  const label=element('label','Destination');label.append(select);box.append(label);
  const name=field('File name','input',title,box);
  const status=element('p');status.setAttribute('role','status');
  select.onchange=()=>{
    name.parentElement.hidden=!['Doc','Slide'].includes(select.value);
    status.textContent='';
  };
  const insert=button('Insert',async()=>{
    const existing=candidates.find(f=>f.id===select.value);
    if (!existing && !name.value.trim()) {name.focus();return;}
    const target=existing || {...create(select.value,name.value.trim(),select.value==='Slide'?[[name.value.trim(),'','cover']] : ''),parent:parent || null};
    insert.disabled=true;select.disabled=true;status.textContent='Inserting…';
    try {
      const saved=await saveReportArtifact(target,existing,figures());
      status.textContent='Inserted into '+saved.name+'.';
      insert.replaceWith(button('Open '+saved.name,()=>{box.close();openWorkspaceFile(saved);},'primary'));
    } catch(error) {
      status.textContent=error.message;insert.disabled=false;select.disabled=false;
      if(error.status===423 && existing) {
        const copy=button('Insert into a copy',async()=>{
          copy.disabled=true;insert.disabled=true;
          try{
            const snapshot=files.find(f=>f.id===existing.id && !f.trash);
            if(!snapshot)throw Error('The selected file is unavailable.');
            const target={...create(snapshot.type,snapshot.name+' with chart',snapshot.content),parent:snapshot.parent};
            const result=await saveReportArtifact(target,undefined,figures(),await savedOfficeBlob(snapshot));
            status.textContent='Inserted into '+result.name+'.';
            insert.replaceWith(button('Open '+result.name,()=>{box.close();openWorkspaceFile(result);},'primary'));
            copy.remove();select.disabled=true;
          }catch(failure){status.textContent=failure.message;insert.disabled=false;}
        });
        status.append(document.createElement('br'),copy);
      }
    }
  },'primary');
  box.append(insert,status);
}

function chooseChartForEditor(editor) {
  if(!editor)return;
  const reports=files.filter(f=>f.type==='Chart' && !f.trash && f.content.pages.some(p=>p.visuals.length));
  const box=$('file-action-dialog'),area=$('file-action-body');
  $('file-action-title').textContent='Insert workspace chart';area.replaceChildren();
  const feedback=element('p');feedback.setAttribute('role','status');
  if(!reports.length){area.append(element('p','Save a visual in Charts to insert it here.'));box.showModal();return;}
  const report=field('Report','select','',area),visual=field('Visual','select','',area);
  const representation=field('Insert as','select','',area);
  for(const f of reports)report.add(new Option(f.name,f.id));
  let choices=[];
  function populate(){
    const source=reports.find(f=>f.id===report.value);
    choices=source.content.pages.flatMap(page=>page.visuals.map(v=>({v,page,report:source.content})));
    visual.replaceChildren(...choices.map(({v,page,report},i)=>new Option(page.name+' · '+chartTitle(v,report),String(i))));
    chartInsertOptions(representation,choices[0].v.kind);
  }
  visual.onchange=()=>chartInsertOptions(representation,choices[Number(visual.value)].v.kind);
  report.onchange=populate;populate();
  // A live collaboration session owns its document bytes. Export a composed
  // copy there so a collaborator's pending edits can never be overwritten.
  const copy=Boolean(window.betaAccount);
  const apply=button(copy?'Insert into a copy':'Insert',async()=>{
    apply.disabled=true;
    try{
      const {v,page,report}=choices[Number(visual.value)];
      const measure=report.measures?.find(item=>item.id===v.measure);
      const shape={...v,title:chartTitle(v,report),y:measure?.name || v.y},rows=chartFilteredRows(report,page);
      const figures=chartInsertFigures(reportOfficeFigures(shape,chartGroups(report,v,rows),chartFacets(report,v,rows)),representation.value);
      feedback.textContent='Saving the current file…';
      const snapshot=await editor.saveForInsertion();
      if(activeEditor!==editor)throw Error('The active editor changed.');
      const current=snapshot.file || snapshot;
      const target=copy?{...create(current.type,current.name+' with chart',current.content),parent:current.parent || null}:current;
      const saved=await saveReportArtifact(target,copy?undefined:current,figures,snapshot.bytes);
      box.close();
      if(!copy)editor.closeConfirmed=true;
      openWorkspaceFile(saved);
    }catch(e){feedback.textContent=e.message;apply.disabled=false;}
  },'primary');
  if(copy) area.append(element('p','The chart and the latest saved edits will open in a new copy. Other editors can keep working in this file.'));
  area.append(apply,feedback);box.showModal();
}
