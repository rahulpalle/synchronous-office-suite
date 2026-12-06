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

function chartEditor(file,surface,options={}) {
  surface.classList.add('report-editor');
  let report=structuredClone(file.content),pageId=report.pages[0].id,visualId=report.pages[0].visuals[0]?.id;
  let mode='Report',cross=null,dataPage=0,dataSearch='',disposed=false,renderId=0,dialog=null;
  let refreshTimer,refreshRequest,refreshStatus='';
  const fieldDrag='application/x-synchronous-report-field', visualDrag='application/x-synchronous-report-visual';
  const undo=[],redo=[],plots=new Map(),drills=new Map();
  const observer=new ResizeObserver(entries=>{for (const {target} of entries) plots.get(target)?.resize();});
  const toolbar=element('div','','app-ribbon report-ribbon'),tools=element('div','','report-tools'),host=element('div','','report-host');
  toolbar.append(tools);surface.append(toolbar,host);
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
    if (['x','drill','kind'].some(key=>Object.hasOwn(changes,key))) {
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
    const data=prepared || chartDataset(matrix);
    if (refresh) for (const calc of report.calculations || []) addReportCalculation(data,calc);
    if (refresh && report.columns.some(c=>!data.columns.includes(c))) throw Error('The source fields changed. The last successful data is still available.');
    if(automatic && JSON.stringify([data.columns,data.rows,source.stamp,source.joins || []])===
      JSON.stringify([report.columns,report.rows,report.source.stamp,report.source.joins || []])){
      setRefreshStatus(refreshStatus);return;
    }
    const apply=()=>{
      Object.assign(report,data,{source});
      if (!refresh) {
        refreshRequest?.abort();refreshRequest=null;
        report.calculations=[];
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
    const enabled=()=>{use.disabled=!book || !tabs.value;};
    const use=button('Use worksheet',()=>{
      try {
        if (!book) return;
        if(!findSource(bookSource.id))throw Error('This spreadsheet is unavailable.');
        acceptData(book.read(tabs.value),{name:bookSource.name,sheetId:bookSource.id,tab:tabs.value,stamp:sourceStamp(bookSource)});box.close();
      }catch(e){status.textContent=e.message;}
    },'primary');
    async function readBook() {
      const seq=++request;book=null;tabs.replaceChildren();enabled();
      const src=sourceFiles.find(f=>f.id===select.value);
      if (!src) return;
      status.textContent='Reading worksheet names…';
      try {
        const next=await chartWorkbook(src);if (seq!==request || !box.open) return;
        book=next;bookSource=src;for(const name of book.names)tabs.add(new Option(name,name));
        if (src.id===report.source.sheetId && book.names.includes(report.source.tab)) tabs.value=report.source.tab;
        status.textContent='';enabled();
      }catch(e){if(seq===request)status.textContent=e.message;}
    }
    select.onchange=readBook;
    if (sourceFiles.length) {workbookArea.append(select,tabs,use);box.append(element('h3','Workspace Sheets'),workbookArea);readBook();}
    const csv=element('input');csv.type='file';csv.accept='.csv,text/csv';csv.setAttribute('aria-label','CSV file');
    csv.onchange=async()=>{
      const upload=csv.files[0];if(!upload)return;
      try {
        if(upload.size>4*1024*1024)throw Error('Choose a CSV smaller than 4 MB.');
        const matrix=parseCSV(await upload.text());if(!box.open)return;
        acceptData(matrix,{name:upload.name});box.close();
      }catch(e){status.textContent=e.message;csv.value='';}
    };
    if (report.columns.length) box.append(element('p','Choosing a new source replaces the current pages. Undo restores them.','report-muted'));
    box.append(element('h3','Import CSV'),csv);
    const feed=element('form','','report-feed-form');
    const address=field('Live feed URL','input',report.source.url || '',feed);
    address.type='url';address.required=true;
    const format=field('Feed format','select','',feed);
    format.append(new Option('CSV','csv'),new Option('JSON records','json'));
    format.value=report.source.format || 'csv';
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
        if(source.url===report.source.url && source.format===report.source.format){
          await refreshData();box.close();return;
        }
        const matrix=await readReportFeed(source,AbortSignal.any([requestScope.signal,AbortSignal.timeout(20000)]));
        if(box.open){acceptData(matrix,{...source,feedFields:matrix[0]});box.close();}
      }catch(error){if(box.open)status.textContent=error.message;}
      finally{connect.disabled=false;}
    };
    feed.append(connect);
    box.append(element('h3','Live data feed'),element('p','Use a public CSV or JSON URL that allows browser access. The URL is stored with this report.','report-muted'),feed,status);
    if(location.protocol!=='file:')loadDatabaseSources();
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
    if(canRefresh() && reportRefreshIntervals.includes(report.refreshSeconds) && report.refreshSeconds){
      refreshTimer=setInterval(()=>{if(!document.hidden)refreshData(true);},report.refreshSeconds*1000);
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
  async function refreshData(automatic=false) {
    const source=report.source;
    if(disposed || !canRefresh() || refreshRequest)return;
    const controller=new AbortController();
    refreshRequest=controller;
    setRefreshStatus('Refreshing…');
    try {
      const src=source.sheetId && findSource(source.sheetId);
      if(source.sheetId && !src)throw Error('The linked spreadsheet is unavailable. The saved report still contains its last data snapshot.');
      const signal=AbortSignal.any([controller.signal,AbortSignal.timeout(20000)]);
      const database=source.databaseId && await readReportDatabase(source,signal,automatic && Boolean(window.betaAccount));
      if(disposed || source!==report.source)return;
      if(database && database.fetchedAt<source.fetchedAt){
        setRefreshStatus(database.refreshError?'Refresh failed · '+database.refreshError:
          'Last refreshed '+new Date(source.fetchedAt).toLocaleTimeString());return;
      }
      const matrix=database?database.matrix:src?(await chartWorkbook(src)).read(source.tab):await readReportFeed(source,signal);
      if(disposed || source!==report.source)return;
      let data=chartDataset(matrix,{allowEmpty:true});
      const joins=[];
      for(const step of source.joins || []) {
        const other=findSource(step.sheetId);
        if(!other)throw Error('A joined worksheet is unavailable.');
        const otherBook=await chartWorkbook(other);
        data=joinedReportData(data,chartDataset(otherBook.read(step.tab)),step);
        joins.push({...step,stamp:sourceStamp(other)});
      }
      if(disposed || source!==report.source)return;
      setRefreshStatus(database?.refreshError?'Refresh failed · '+database.refreshError:
        'Last refreshed '+new Date(database?.fetchedAt || Date.now()).toLocaleTimeString());
      const nextSource=src?{...source,name:src.name,stamp:sourceStamp(src)}:
        database?{...source,fetchedAt:database.fetchedAt}:{...source,feedFields:matrix[0]};
      acceptData(null,{...nextSource,joins},true,data,automatic);
    }catch(error){
      if(!disposed && report.source===source)setRefreshStatus('Refresh failed · '+error.message);
    }finally{if(refreshRequest===controller)refreshRequest=null;}
  }
  function chooseJoin() {
    const box=makeDialog('Join worksheet'), status=element('p');status.setAttribute('role','status');
    const sources=files.filter(f=>!f.trash && f.type==='Sheet');
    if(!sources.length){box.append(element('p','Create or import a worksheet to join its rows.'));return;}
    const left=report.columns.filter(c=>!report.calculations?.some(calc=>calc.name===c));
    const control=(label,options)=>{
      const wrap=element('label',label),select=element('select');select.setAttribute('aria-label',label);
      for(const [id,name] of options)select.add(new Option(name,id));
      wrap.append(select);box.append(wrap);return select;
    };
    const src=control('Join source',sources.map(f=>[f.id,f.name])),tabs=control('Join worksheet tab',[]);
    const leftKey=control('Report key',reportPairs(left)),rightKey=control('Worksheet key',[]);
    const mode=control('Join type',[['left','Left join · keep all report rows'],['inner','Inner join · matching rows']]);
    let data,book,bookSource,sequence=0;
    const apply=button('Apply join',()=>{
      try {
        const used=new Set(report.columns),fields=data.columns.filter(c=>c!==rightKey.value).map(from=>{
          let to=from,index=2;while(used.has(to))to=from+' ('+(index++)+')';used.add(to);return {from,to};
        });
        const step={sheetId:src.value,tab:tabs.value,left:leftKey.value,right:rightKey.value,mode:mode.value,fields,stamp:sourceStamp(bookSource)};
        const result=joinedReportData(report,data,step);
        commit(()=>{Object.assign(report,result);report.source={...report.source,joins:[...(report.source.joins || []),step]};cross=null;dataPage=0;});
        box.close();
      } catch(e) {status.textContent=e.message;}
    },'primary');
    function readTab() {
      try {
        data=chartDataset(book.read(tabs.value));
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
    const parent=drills.get(v.id),shape=parent?{...v,x:v.drill}:v;
    let rows=chartFilteredRows(report,page(),cross?.id===v.id?null:cross);
    if (parent) rows=rows.filter(row=>row[report.columns.indexOf(parent.field)]===parent.value);
    return {shape,points:chartGroups(report,shape,rows)};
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
      plot.setOption(reportPlotOption(v,points));
      if(reportCategoryInteractive(v.kind))plot.on('click',e=>selectMark(v.id,v.x,e.data?.category));
    }).catch(e=>{if(ticket===renderId)target.textContent=e.message;});
  }
  function card(v,ticket) {
    const box=element('article','','report-card');
    box.classList.toggle('is-selected',v.id===visualId);box.classList.toggle('is-wide',v.wide);
    const header=element('header'),pick=button(chartTitle(v),()=>{
      visualId=v.id;syncInspector();
      if (matchMedia('(max-width:720px)').matches) host.querySelector('.report-inspector select')?.focus();
    },'report-card-name');
    box.dataset.visual=v.id;pick.title='Edit '+chartTitle(v);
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
    const {shape,points}=visualData(v);
    const drill=drills.get(v.id);
    const inspect=()=>{visualId=v.id;syncInspector();};
    box.addEventListener('pointerdown',inspect);
    header.append(pick,element('small',chartKinds[v.kind]));
    if (drill) {
      const back=button('‹ '+(drill.value || '(blank)'),()=>{drills.delete(v.id);if(cross?.id===v.id)cross=null;draw();},'report-drill-back');
      back.title='Drill up to '+v.x;back.setAttribute('aria-label',back.title);header.append(back);
    }
    const plot=element('div','','report-plot');
    if(v.kind==='table') {
      const table=reportTable([shape.x || 'Category',...(v.series?[v.series]:[]),v.y || 'Rows'],points.map(p=>[p.x,...(v.series?[p.series]:[]),chartFormat(p.value,v.format)]));
      table.querySelectorAll('tbody tr').forEach((row,i)=>{
        row.firstChild.replaceChildren(button(points[i].x || '(blank)',()=>selectMark(v.id,shape.x,points[i].x),'report-cell-link'));
      });
      plot.append(table);
    } else if(v.kind==='kpi') {
      const kpi=element('div','','report-kpi');
      kpi.append(element('strong',chartFormat(points[0]?.value ?? null,v.format)),element('span',v.y || 'Rows'));plot.append(kpi);
    } else renderPlot(plot,shape,points,ticket);
    box.append(header,plot);return box;
  }
  function addVisual() {
    commit(()=>{const v=newReportVisual(report);page().visuals.push(v);visualId=v.id;mode='Report';});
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
    if(!v) {old.append(element('h3','Build visual'),button('Add visual',addVisual));return;}
    const measures=chartMeasures(report);
    old.append(element('h3','Build visual'),reportSelect('Visual type',[],v.kind,kind=>{
      const changes={kind};
      if(!reportUsesSeries(kind))changes.series='';
      if(!reportCategoryInteractive(kind))changes.drill='';
      if (kind==='scatter') {
        if (!measures.includes(v.x) && measures.length) changes.x=measures.find(c=>c!==v.y) || measures[0];
      }
      if(['histogram','boxplot'].includes(kind) && !measures.includes(v.y))changes.y=measures[0] || '';
      if(['heatmap','sankey'].includes(kind) && (!v.series || v.series===v.x)){
        changes.series=report.columns.find(c=>c!==v.x && !measures.includes(c)) || '';
      }
      editVisual(changes);
    },reportVisualFamilies));
    const title=field('Visual title','input',v.title,old);title.placeholder=chartTitle({...v,title:''});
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
    const distribution=['histogram','boxplot'].includes(v.kind);
    if(reportCategoryInteractive(v.kind))old.append(fieldBinding('Category','x',v.kind==='scatter'?measures:report.columns,false));
    old.append(fieldBinding('Value','y',distribution?measures:report.columns,!distribution));
    if(!distribution)old.append(reportSelect('Aggregation',reportPairs(v.y?chartAggregates:['Count']),v.aggregate,val=>editVisual({aggregate:val})));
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
    if(v.kind!=='histogram' && v.kind!=='percentStack')old.append(reportSelect('Number format',reportPairs(Object.keys(reportFormats)),v.format || 'Number',val=>editVisual({format:val})));
    if(reportUsesSeries(v.kind))old.append(fieldBinding('Series','series',report.columns,true));
    if(reportCategoryInteractive(v.kind) && !['boxplot','pareto'].includes(v.kind))old.append(reportSelect('Sort',reportPairs(['Source order','Category A–Z','Value descending','Value ascending']),v.sort,val=>editVisual({sort:val})));
    if(!['kpi','table'].includes(v.kind)) old.append(reportSelect('Palette',reportPairs(Object.keys(chartPalettes)),v.palette,val=>editVisual({palette:val})));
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
  function pageTools(area) {
    const tabs=element('div','','report-page-tabs');
    for(const p of report.pages) {
      const tab=button(p.name,()=>{pageId=p.id;visualId=p.visuals[0]?.id;cross=null;dataPage=0;draw();});
      tab.setAttribute('aria-pressed',String(p===page()));tabs.append(tab);
    }
    tabs.append(ribbonTool('Add report page','plus',()=>commit(()=>{
      const next=newChartPage('Page '+(report.pages.length+1));report.pages.push(next);pageId=next.id;visualId=null;cross=null;
    })),ribbonTool('Rename report page','draft',()=>askName('Rename report page',page().name,name=>commit(()=>{page().name=name;}))));
    const remove=ribbonTool('Remove report page','trash',()=>commit(()=>{
      report.pages=report.pages.filter(p=>p.id!==pageId);pageId=report.pages[0].id;visualId=page().visuals[0]?.id;cross=null;
    }));
    remove.disabled=report.pages.length===1;tabs.append(remove);area.append(tabs);
  }
  function draw() {
    stopPlots();const ticket=++renderId;
    host.replaceChildren();tools.replaceChildren();
    const addTool=(label,glyph,fn,show=true)=>{const t=ribbonTool(label,glyph,fn,show);tools.append(t);return t;};
    addTool('Undo report change','undo',()=>travel(undo,redo),false).disabled=!undo.length;
    addTool('Redo report change','redo',()=>travel(redo,undo),false).disabled=!redo.length;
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
    addTool('Add visual','plus',addVisual);
    addTool('Calculated field','sum',()=>reportCalculationDialog(makeDialog,report,(calc,data)=>commit(()=>{
      Object.assign(report,data);report.calculations=[...(report.calculations || []),calc];
    })));
    for (const tab of ['Report','Data']) addTool(tab,tab==='Report'?'layout':'grid',()=>{mode=tab;draw();}).setAttribute('aria-pressed',String(mode===tab));
    if (visual() && mode==='Report') {
      addTool('Insert into Office','plus',()=> {
        const {shape,points}=visualData(visual());
        try { chooseOfficeTarget(makeDialog,reportOfficeVisual(shape,points),file.parent); }
        catch(error) { workspaceAlert(error.message); }
      });
      addTool('Export visual','export',()=>{
        const v=visual(),{points:rows}=visualData(v);
        const plot=plots.get([...host.querySelectorAll('.report-card')].find(b=>b.dataset.visual===v.id)?.querySelector('.report-plot'));
        if (plot) downloadFile(chartTitle(v)+'.svg','image/svg+xml',plot.renderToSVGString());
        else if(v.kind==='boxplot' && rows.length)chartExportCsv(chartTitle(v),reportOfficeVisual(v,rows).matrix);
        else if(rows.length)chartExportCsv(chartTitle(v),[['Category','Series','Value'],...rows.map(p=>[p.x,p.series,p.value])]);
        else workspaceAlert('This visual has no data to export.');
      });
    }
    const meta=element('div','','report-meta');
    meta.append(outlineIcon('sheet'),element('strong',report.source.name),element('span',[report.source.tab,report.rows.length.toLocaleString()+' rows',report.columns.length+' fields'].filter(Boolean).join(' · ')));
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
    host.append(meta);pageTools(host);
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
function chartLibrarySources() {
  const area=element('section','','report-library'),list=element('div','','report-library-list');
  const sheets=files.filter(f=>f.type==='Sheet' && !f.trash).sort((a,b)=>b.updated-a.updated);
  if(sheets.length) {
    area.append(element('h2','Start from a worksheet'),list);
    for(const sheet of sheets) {
      const entry=button('',()=>openWorkspaceFile(create('Chart',sheet.name+' report'),true,{chooseData:true,sheetId:sheet.id}));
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

function reportFilterDialog(makeDialog,report,apply) {
  const box=makeDialog('Add filter rule');
  const column=reportSelect('Filter field',reportPairs(report.columns),report.columns[0],()=>{});
  const op=reportSelect('Condition',reportPairs(reportFilterOps),'Equals',v=>{value.parentElement.hidden=v==='Is blank';});
  box.append(column,op);
  const value=field('Comparison value','input','',box);
  const status=element('p','','report-status');status.setAttribute('role','status');
  box.append(button('Apply filter',()=>{
    const condition=op.querySelector('select').value;
    const cmp=value.value;
    if (!['Equals','Contains','Is blank'].includes(condition) && chartNumber(cmp)===null) {
      status.textContent='Enter a number to compare.';value.focus();return;
    }
    apply({field:column.querySelector('select').value,op:condition,value:condition==='Is blank'?'':cmp});box.close();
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

function chooseOfficeTarget(makeDialog,visual,parent) {
  const box=makeDialog('Insert into Office');
  if(visual.sourceKind)box.append(element('p',chartKinds[visual.sourceKind]+' will be inserted as an editable data table. Use Export visual for the chart as SVG.','report-muted'));
  const select=element('select');select.setAttribute('aria-label','Destination');
  const candidates=files.filter(f=>!f.trash && ['Doc','Slide'].includes(f.type) && (!f.officeExtension || f.officeExtension===nativeExport[f.type][1]));
  select.add(new Option('New document','Doc'));select.add(new Option('New presentation','Slide'));
  for (const f of candidates) select.add(new Option(f.name+' · '+(f.type==='Doc'?'Document':'Presentation'),f.id));
  const label=element('label','Destination');label.append(select);box.append(label);
  const name=field('File name','input',visual.title,box);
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
      const saved=await saveReportArtifact(target,existing,[visual]);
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
            const result=await saveReportArtifact(target,undefined,[visual],await savedOfficeBlob(snapshot));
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
  for(const f of reports)report.add(new Option(f.name,f.id));
  let choices=[];
  function populate(){
    const source=reports.find(f=>f.id===report.value);
    choices=source.content.pages.flatMap(page=>page.visuals.map(v=>({v,page,report:source.content})));
    visual.replaceChildren(...choices.map(({v,page},i)=>new Option(page.name+' · '+chartTitle(v),String(i))));
  }
  report.onchange=populate;populate();
  // A live collaboration session owns its document bytes. Export a composed
  // copy there so a collaborator's pending edits can never be overwritten.
  const copy=Boolean(window.betaAccount);
  const apply=button(copy?'Insert into a copy':'Insert',async()=>{
    apply.disabled=true;
    try{
      const {v,page,report}=choices[Number(visual.value)];
      const figure=reportOfficeVisual(v,chartGroups(report,v,chartFilteredRows(report,page)));
      feedback.textContent='Saving the current file…';
      const snapshot=await editor.saveForInsertion();
      if(activeEditor!==editor)throw Error('The active editor changed.');
      const current=snapshot.file || snapshot;
      const target=copy?{...create(current.type,current.name+' with chart',current.content),parent:current.parent || null}:current;
      const saved=await saveReportArtifact(target,copy?undefined:current,[figure],snapshot.bytes);
      box.close();
      if(!copy)editor.closeConfirmed=true;
      openWorkspaceFile(saved);
    }catch(e){feedback.textContent=e.message;apply.disabled=false;}
  },'primary');
  if(copy) area.append(element('p','The chart and the latest saved edits will open in a new copy. Other editors can keep working in this file.'));
  area.append(apply,feedback);box.showModal();
}
