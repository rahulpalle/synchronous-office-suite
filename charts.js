function reportSelect(label,options,value,change) {
  const wrap=element('label','','report-field'),select=element('select');
  wrap.append(element('span',label),select);
  select.setAttribute('aria-label',label);
  for (const [key,text] of options) select.add(new Option(text,key));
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

function reportPlotOption(v,points) {
  const grouped=new Map(),categories=[...new Set(points.map(p=>p.x))];
  for (const point of points) {
    if (!grouped.has(point.series)) grouped.set(point.series,new Map());
    grouped.get(point.series).set(point.x,point.value);
  }
  const axis={axisLine:{lineStyle:{color:'#565656'}},axisLabel:{color:'#bdbdbd',hideOverlap:true},splitLine:{lineStyle:{color:'#252525'}}};
  const option={animation:false,color:chartPalettes[v.palette],backgroundColor:'#080808',
    textStyle:{fontFamily:'Instrument Sans, sans-serif',color:'#ddd'},
    tooltip:{valueFormatter:n=>chartFormat(n,v.format),trigger:'item',renderMode:'richText',backgroundColor:'#202020',borderColor:'#444',textStyle:{color:'#fff'},confine:true},
    legend:{show:Boolean(v.series),bottom:0,type:'scroll',textStyle:{color:'#bbb'},pageTextStyle:{color:'#bbb'}}};
  if (v.kind==='pie') {
    option.series=[{type:'pie',radius:['39%','66%'],label:{color:'#ccc',overflow:'truncate',width:75},data:points.map(p=>({name:[p.x || '(blank)',p.series].filter(Boolean).join(' · '),value:p.value,category:p.x}))}];
    option.legend.show=false;
    return option;
  }
  const category={...axis,type:'category',data:categories,axisLabel:{...axis.axisLabel,width:85,overflow:'truncate',formatter:value=>value || '(blank)'}};
  const valueAxis={...axis,type:'value',axisLabel:{...axis.axisLabel,formatter:n=>chartFormat(n,v.format)}};
  const horizontal=v.kind==='bar',scatter=v.kind==='scatter';
  option.grid={left:12,right:20,top:18,bottom:v.series?38:12,containLabel:true};
  option.xAxis=scatter?{...axis,type:'value'}:horizontal?valueAxis:category;
  option.yAxis=horizontal ? category : valueAxis;
  if (horizontal) option.yAxis.inverse=true;
  if (categories.length>18 && !scatter) {
    option.dataZoom=[{type:'slider',[horizontal?'yAxisIndex':'xAxisIndex']:0,startValue:0,endValue:17,height:12,width:horizontal?12:undefined,
      ...(horizontal?{right:0,height:'80%'}:{bottom:v.series?26:2}),backgroundColor:'#141414',borderColor:'#333',showDetail:false}];
    if (!horizontal) option.grid.bottom+=18;
  }
  option.series=[...grouped].map(([series,values])=>({
    name:series || (v.y || 'Rows'),type:scatter?'scatter':['line','area'].includes(v.kind)?'line':'bar',
    stack:v.kind==='stack'?'values':undefined,areaStyle:v.kind==='area'?{opacity:.22}:undefined,
    symbolSize:scatter?9:5,barMaxWidth:60,
    data:categories.filter(x=>!scatter || chartNumber(x)!==null && values.get(x)!=null)
      .map(x=>({value:scatter?[chartNumber(x),values.get(x)]:values.get(x)??null,category:x}))
  }));
  return option;
}

function chartEditor(file,surface,options={}) {
  surface.classList.add('report-editor');
  let report=structuredClone(file.content),pageId=report.pages[0].id,visualId=report.pages[0].visuals[0]?.id;
  let mode='Report',cross=null,dataPage=0,dataSearch='',disposed=false,renderId=0,dialog=null;
  const undo=[],redo=[],plots=new Map(),drills=new Map();
  const observer=new ResizeObserver(entries=>{for (const {target} of entries) plots.get(target)?.resize();});
  const toolbar=element('div','','app-ribbon report-ribbon'),tools=element('div','','report-tools'),host=element('div','','report-host');
  toolbar.append(tools);surface.append(toolbar,host);
  const page=()=>report.pages.find(p=>p.id===pageId) || report.pages[0];
  const visual=()=>page().visuals.find(v=>v.id===visualId);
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
  function acceptData(matrix,source,refresh=false) {
    const data=chartDataset(matrix);
    if (refresh) for (const calc of report.calculations || []) addReportCalculation(data,calc);
    if (refresh && report.columns.some(c=>!data.columns.includes(c))) throw Error('The source fields changed. Open Data source to choose the worksheet again.');
    commit(()=>{
      Object.assign(report,data,{source});
      if (!refresh) {
        report.calculations=[];
        const first=newChartPage('Page 1');report.pages=[first];pageId=first.id;
        const v=newReportVisual(report);first.visuals.push(v);visualId=v.id;
      }
      cross=null;drills.clear();dataPage=0;
    });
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
    let book,request=0;
    const enabled=()=>{use.disabled=!book || !tabs.value;};
    const use=button('Use worksheet',()=>{
      try {
        if (!book) return;
        const src=files.find(f=>f.id===select.value && !f.trash);
        if (!src) throw Error('This spreadsheet is unavailable.');
        acceptData(book.read(tabs.value),{name:src.name,sheetId:src.id,tab:tabs.value});box.close();
      }catch(e){status.textContent=e.message;}
    },'primary');
    async function readBook() {
      const seq=++request;book=null;tabs.replaceChildren();enabled();
      const src=sourceFiles.find(f=>f.id===select.value);
      if (!src) return;
      status.textContent='Reading worksheet names…';
      try {
        const next=await chartWorkbook(src);if (seq!==request || !box.open) return;
        book=next;for(const name of book.names)tabs.add(new Option(name,name));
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
    box.append(element('h3','Import CSV'),csv,status);
  }
  async function refreshData() {
    const source=report.source,src=files.find(f=>f.id===source.sheetId && !f.trash);
    try {
      if(!src)throw Error('The linked spreadsheet is unavailable. The saved report still contains its last data snapshot.');
      const book=await chartWorkbook(src);
      if(disposed || source!==report.source)return;
      acceptData(book.read(source.tab),{...source,name:src.name},true);
    }catch(e){if(!disposed)workspaceAlert(e.message);}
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
    if (!points.length || v.kind==='scatter' && points.every(p=>chartNumber(p.x)===null)) {
      target.append(element('p',v.kind==='scatter' && points.length?'Choose a numeric category for the scatter plot.':'No matching data.','report-plot-empty'));return;
    }
    const groups=new Set(points.map(p=>p.series)).size;
    if (groups>80 || groups*new Set(points.map(p=>p.x)).size>60000) {
      target.append(element('p','Filter the page or choose a series with fewer distinct values to draw this visual.','report-plot-empty'));return;
    }
    if(v.kind==='pie' && points.some(p=>p.value<0)) {
      target.append(element('p','Donut charts require nonnegative values. Choose a bar or line chart for this measure.','report-plot-empty'));return;
    }
    chartLibrary('plot').then(engine=>{
      if (disposed || ticket!==renderId || !target.isConnected) return;
      const plot=engine.init(target,null,{renderer:'svg'});
      plots.set(target,plot);observer.observe(target);
      plot.setOption(reportPlotOption(v,points));
      plot.on('click',e=>selectMark(v.id,v.x,e.data?.category));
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
    wrap.ondragover=e=>{e.preventDefault();};
    wrap.ondrop=e=>{e.preventDefault();const val=e.dataTransfer.getData('text/plain');if(choices.includes(val))update(val);};
    return wrap;
  }
  function syncInspector() {
    const old=host.querySelector('.report-inspector');if(!old)return;
    old.replaceChildren();const v=visual();
    for(const box of host.querySelectorAll('.report-card')) box.classList.toggle('is-selected',box.dataset.visual===visualId);
    if(!v) {old.append(element('h3','Build visual'),button('Add visual',addVisual));return;}
    old.append(element('h3','Build visual'),reportSelect('Visual type',Object.entries(chartKinds),v.kind,kind=>{
      const changes={kind};
      if (kind==='pie' || kind==='kpi') changes.series='';
      if (kind==='kpi') changes.drill='';
      if (kind==='scatter') {
        const numeric=chartMeasures(report);
        if (!numeric.includes(v.x) && numeric.length) changes.x=numeric.find(c=>c!==v.y) || numeric[0];
      }
      editVisual(changes);
    }));
    const title=field('Visual title','input',v.title,old);title.placeholder=chartTitle({...v,title:''});
    title.onchange=()=>editVisual({title:title.value.trim()});
    if(v.kind!=='kpi')old.append(fieldBinding('Category','x',report.columns,false));
    old.append(fieldBinding('Value','y',report.columns,true),reportSelect('Aggregation',reportPairs(v.y?chartAggregates:['Count']),v.aggregate,val=>editVisual({aggregate:val})));
    if(v.kind!=='kpi')old.append(fieldBinding('Drill down to','drill',report.columns.filter(c=>c!==v.x),true));
    old.append(reportSelect('Number format',reportPairs(Object.keys(reportFormats)),v.format || 'Number',val=>editVisual({format:val})));
    if(!['kpi','pie'].includes(v.kind))old.append(fieldBinding('Series','series',report.columns,true));
    if(v.kind!=='kpi')old.append(reportSelect('Sort',reportPairs(['Source order','Category A–Z','Value descending','Value ascending']),v.sort,val=>editVisual({sort:val})));
    if(!['kpi','table'].includes(v.kind)) old.append(reportSelect('Palette',reportPairs(Object.keys(chartPalettes)),v.palette,val=>editVisual({palette:val})));
    const operations=element('div','','report-mini-actions'),items=page().visuals,index=items.indexOf(v);
    const move=offset=>commit(()=>{const list=page().visuals;list.splice(index+offset,0,list.splice(index,1)[0]);});
    const earlier=ribbonTool('Move visual earlier','previous',()=>move(-1)),later=ribbonTool('Move visual later','next',()=>move(1));
    earlier.disabled=index===0;later.disabled=index===items.length-1;
    operations.append(earlier,later,ribbonTool(v.wide?'Use half width':'Use full width','layout',()=>editVisual({wide:!v.wide})),
      ribbonTool('Duplicate visual','copy',()=>commit(()=>{const next={...v,id:crypto.randomUUID()};page().visuals.splice(index+1,0,next);visualId=next.id;})),
      ribbonTool('Remove visual','trash',()=>commit(()=>{page().visuals.splice(index,1);visualId=page().visuals[0]?.id;cross=null;})));
    old.append(operations,element('h3','Fields'));
    const fields=element('div','','report-fields'),measures=new Set(chartMeasures(report));
    for(const c of report.columns) {
      const item=element('span','','report-field-tag');item.draggable=true;
      item.ondragstart=e=>e.dataTransfer.setData('text/plain',c);
      item.append(element('b',measures.has(c)?'#':'Aa'),document.createTextNode(c));fields.append(item);
    }
    old.append(fields);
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
    if(report.source.sheetId)addTool('Refresh worksheet','refresh',refreshData,false);
    if(!report.columns.length) {
      const empty=element('div','','report-start');
      empty.append(outlineIcon('chart'),element('h2','Build a report'),element('p','Choose a worksheet or import a CSV to start charting.'),button('Choose data',chooseData,'primary'));
      host.append(empty);return;
    }
    addTool('Add visual','plus',addVisual);
    addTool('Calculated field','sum',()=>reportCalculationDialog(makeDialog,report,(calc,data)=>commit(()=>{
      Object.assign(report,data);report.calculations=[...(report.calculations || []),calc];
    })));
    for (const tab of ['Report','Data']) addTool(tab,tab==='Report'?'layout':'grid',()=>{mode=tab;draw();}).setAttribute('aria-pressed',String(mode===tab));
    if (visual() && mode==='Report') {
      addTool('Export visual','export',()=>{
        const v=visual(),{points:rows}=visualData(v);
        const plot=plots.get([...host.querySelectorAll('.report-card')].find(b=>b.dataset.visual===v.id)?.querySelector('.report-plot'));
        if (plot) downloadFile(chartTitle(v)+'.svg','image/svg+xml',plot.renderToSVGString());
        else chartExportCsv(chartTitle(v),[['Category','Series','Value'],...rows.map(p=>[p.x,p.series,p.value])]);
      });
    }
    const meta=element('div','','report-meta');
    meta.append(outlineIcon('sheet'),element('strong',report.source.name),element('span',[report.source.tab,report.rows.length.toLocaleString()+' rows',report.columns.length+' fields'].filter(Boolean).join(' · ')));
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
  if(options.chooseData)queueMicrotask(()=>{if(!disposed)chooseData();});
  return {content:()=>report,dispose:()=>{disposed=true;renderId++;dismiss();stopPlots();}};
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
