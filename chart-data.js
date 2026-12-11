// Reports persist their data snapshot alongside the field bindings so a saved report can reopen offline.
const chartKinds = {
  column:'Column',bar:'Bar',stack:'Stacked column',stackBar:'Stacked bar',percentStack:'100% stacked column',percentBar:'100% stacked bar',percentArea:'100% stacked area',
  line:'Line',step:'Step line',area:'Area',stackArea:'Stacked area',combo:'Column and line',waterfall:'Waterfall',pareto:'Pareto',candlestick:'Candlestick (OHLC)',
  pie:'Donut',solidPie:'Pie',rose:'Rose chart',funnel:'Funnel',treemap:'Treemap',sunburst:'Sunburst',sankey:'Sankey',
  scatter:'Scatter',bubble:'Bubble',dot:'Dot plot',heatmap:'Heatmap',histogram:'Histogram',boxplot:'Box plot',radar:'Radar',
  gauge:'Gauge',table:'Summary table',kpi:'KPI'
};
const reportVisualFamilies = {
  'Comparison and trends':['column','bar','stack','stackBar','percentStack','percentBar','percentArea','line','step','area','stackArea','combo','waterfall','pareto','candlestick'],
  'Parts and hierarchy':['pie','solidPie','rose','funnel','treemap','sunburst','sankey'],
  'Distribution and relationships':['scatter','bubble','dot','heatmap','histogram','boxplot','radar'],
  'Totals and tables':['gauge','kpi','table']
};
const reportWholeMeasure = kind => ['kpi','gauge'].includes(kind);
const reportPercentStack = kind => ['percentStack','percentBar','percentArea'].includes(kind);
const reportAreaWeighted = kind => reportPercentStack(kind) || ['pie','solidPie','rose','funnel','treemap','sunburst','sankey','pareto'].includes(kind);
const reportCategoryInteractive = kind => !['histogram','kpi','gauge'].includes(kind);
const reportUsesSeries = kind => !['pie','solidPie','rose','funnel','combo','waterfall','pareto','histogram','boxplot','gauge','kpi','candlestick'].includes(kind);
const reportSecondary=kind=>kind==='combo' || kind==='bubble';
const reportNumericCategory=kind=>kind==='scatter' || kind==='bubble';
const reportSupportsErrorBars=kind=>['column','bar','line','step','area','scatter','dot'].includes(kind);
const chartAggregates = ['Sum','Average','Count','Distinct count','Min','Max'];
const reportPrepOperations=['Trim whitespace','Lowercase','Uppercase','Fill blanks','Replace values','Remove blank rows','Remove duplicates','Keep matching rows','Unpivot columns'];
const reportMeasureOperations=['Ratio of sums','Difference of sums','Percent change','Weighted average','Median','Percentile'];
const reportDistribution=kind=>kind==='histogram' || kind==='boxplot';
const chartPalettes = {
  Studio:['#8ab4ff','#6ad6b4','#f6bd78','#bca6fb','#f58ca8','#8bd3e6','#e1db82'],
  Mono:['#f1f1f1','#aaa','#777','#c6c6c6','#999','#ddd'],
  Ocean:['#61d2cd','#60a9ef','#9991f6','#86dbb8','#93d7f1'],
  Ember:['#ffb878','#ed817f','#d59cd9','#ffda91','#c68c74']
};
function reportPaletteColors(visual){
  return visual.appearance?.brandPalette?.colors || chartPalettes[visual.palette];
}
const chartLibraries = new Map();
function chartLibrary(name,priority='auto') {
  const spec = name === 'workbook' ? ['XLSX','xlsx-0.20.3.min.js'] : ['echarts','echarts-6.0.0.min.js'];
  if (window[spec[0]]) return Promise.resolve(window[spec[0]]);
  if (!chartLibraries.has(name)) chartLibraries.set(name,new Promise((resolve,reject)=>{
    const script = document.createElement('script');
    script.fetchPriority=priority;
    script.src = 'vendor/charts/'+spec[1];
    script.onload = () => resolve(window[spec[0]]);
    script.onerror = () => {chartLibraries.delete(name);script.remove();reject(Error('Could not load the report tools. Try again.'));};
    document.head.append(script);
  }));
  return chartLibraries.get(name);
}

function newChartPage(name) { return {id:crypto.randomUUID(),name,visuals:[],filterField:'',filterValue:null}; }
function newChartReport() {return {version:1,source:{name:''},columns:[],rows:[],pages:[newChartPage('Page 1')]};}
function remapChartSource(report,ids) {
  const source=report.source;
  return {...report,source:{...source,sheetId:ids.get(source.sheetId) || source.sheetId,
    ...(source.joins?{joins:source.joins.map(join=>({...join,sheetId:ids.get(join.sheetId) || join.sheetId}))}:{})}};
}
function joinedReportData(left,right,step) {
  const a=left.columns.indexOf(step.left),b=right.columns.indexOf(step.right);
  if(a<0 || b<0)throw Error('A join field is missing from its worksheet.');
  const fields=step.fields.map(({from,to})=>{
    const index=right.columns.indexOf(from);
    if(index<0 || left.columns.includes(to))throw Error('The worksheet fields changed. Choose the data source again.');
    return index;
  });
  const index=new Map();
  for(const row of right.rows) {
    if(!row[b])continue;
    if(!index.has(row[b]))index.set(row[b],[]);
    index.get(row[b]).push(row);
  }
  if(step.uniqueRight && [...index.values()].some(matches=>matches.length>1)){
    throw Error('The worksheet key contains duplicates. Choose a unique key or allow multiple matches.');
  }
  const columns=[...left.columns,...step.fields.map(f=>f.to)],rows=[];
  const keepLeft=step.mode==='full' || step.mode==='left';
  const keepRight=step.mode==='full' || step.mode==='right';
  const matched=new Set();
  if(columns.length>128)throw Error('A joined report supports up to 128 fields.');
  for(const row of left.rows) {
    const found=index.get(row[a]);
    if(found)matched.add(row[a]);
    const matches=found || (keepLeft?[null]:[]);
    if(rows.length+matches.length>10000)throw Error('The join exceeds 10,000 rows. Choose a more specific key.');
    for(const match of matches) rows.push([...row,...fields.map(i=>match?.[i] ?? '')]);
  }
  if(keepRight)for(const row of right.rows){
    if(row[b] && matched.has(row[b]))continue;
    if(rows.length===10000)throw Error('The join exceeds 10,000 rows. Choose a more specific key.');
    const values=Array(left.columns.length).fill('');
    values[a]=row[b];
    rows.push([...values,...fields.map(i=>row[i])]);
  }
  if(new Blob([JSON.stringify([columns,rows])]).size>2*1024*1024)throw Error('The joined report exceeds 2 MB.');
  return {columns,rows};
}
function chartNumber(value) {
  let text=String(value ?? '').trim();
  if (!text) return null;
  const accounting=text.startsWith('(') && text.endsWith(')');
  if (accounting) text=text.slice(1,-1).trim();
  const percent=text.endsWith('%');
  if (percent) text=text.slice(0,-1).trim();
  text=text.replace(/^([+-]?)[$€£]\s*/, '$1');
  if (!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return null;
  const n=Number(text.replaceAll(',',''))*(accounting?-1:1)/(percent?100:1);
  return Number.isFinite(n) ? n : null;
}
function chartMeasures(report) {
  return report.columns.filter((_,i)=>{
    let found=false;
    for (const row of report.rows) {
      if (row[i]==='' || row[i]==null) continue;
      if (chartNumber(row[i])===null) return false;
      found=true;
    }
    return found;
  });
}
function reportKindBindings(report,visual,kind,measures=chartMeasures(report)) {
  const changes={kind};
  if(!reportUsesSeries(kind))changes.series='';
  if(!reportCategoryInteractive(kind))changes.drill='';
  if(reportNumericCategory(kind) && !measures.includes(visual.x) && measures.length)
    changes.x=measures.find(name=>name!==visual.y) || measures[0];
  if(reportSecondary(kind) && !measures.includes(visual.secondary))
    changes.secondary=measures.find(name=>name!==visual.y && name!==(changes.x || visual.x)) || measures.find(name=>name!==visual.y) || measures[0] || '';
  if(reportDistribution(kind)){
    changes.measure='';
    if(!measures.includes(visual.y))changes.y=measures[0] || '';
  }
  if(['heatmap','sankey'].includes(kind) && (!visual.series || visual.series===visual.x))
    changes.series=report.columns.find(name=>name!==visual.x && !measures.includes(name)) || '';
  if(kind==='candlestick'){
    const priceField=role=>measures.find(name=>name.toLowerCase()===role)
      || measures.find(name=>name.toLowerCase().split(/[ _-]+/).includes(role)) || '';
    changes.measure='';
    changes.ohlc=Object.fromEntries(['open','high','low','close'].map(role=>[
      role,measures.includes(visual.ohlc?.[role])?visual.ohlc[role]:priceField(role)
    ]));
  }
  return changes;
}
function newReportVisual(report,kind='column') {
  const measures=chartMeasures(report);
  const visual={id:crypto.randomUUID(),kind,title:'',x:report.columns.find(c=>!measures.includes(c)) || report.columns[0] || '',
    y:measures[0] || '',series:'',aggregate:measures.length?'Sum':'Count',sort:'Source order',palette:report.defaultPalette || 'Studio',
    ...(report.brandPalette?{appearance:{brandPalette:structuredClone(report.brandPalette)}}:{}),wide:false};
  return Object.assign(visual,reportKindBindings(report,visual,kind,measures));
}
function validChartReport(report) {
  const str=v=>typeof v==='string';
  const unique=items=>new Set(items.map(i=>i.id)).size===items.length;
  if(report?.source?.url){
    try{reportFeedURL(report.source.url);}catch{return false;}
    if(!['csv','json'].includes(report.source.format) || report.source.sheetId || report.source.grouping && (report.source.format!=='csv' || !validCSVGrouping(report.source.grouping)))return false;
  }
  if(report?.source?.databaseId && (typeof report.source.databaseId!=='string' ||
    !/^[a-z0-9][a-z0-9-]{0,63}$/.test(report.source.databaseId) || report.source.url || report.source.sheetId))return false;
  if(report?.refreshSeconds!==undefined && !reportRefreshIntervals.includes(report.refreshSeconds))return false;
  if(report?.preparation && (!Array.isArray(report.preparation) || report.preparation.length>30 ||
    !report.preparation.every(validReportPrep) || report.preparation.length && !validReportData(report.prepBase)))return false;
  if(report?.preparation?.length){
    try{prepareReportData({columns:report.prepBase.columns,rows:[]},report.preparation);}catch{return false;}
  }
  if(report?.measures && (!Array.isArray(report.measures) || report.measures.length>40 ||
    !Array.isArray(report.columns) || !report.measures.every(measure=>validReportMeasure(measure,report.columns)) || !unique(report.measures)))return false;
  if(report?.bookmarks && (!Array.isArray(report.bookmarks) || report.bookmarks.length>30 ||
    !report.bookmarks.every(item=>item && str(item.id) && str(item.name) && item.name.length<=80 && str(item.pageId) &&
      str(item.filterField) && (item.filterValue===null || str(item.filterValue)) &&
      Array.isArray(item.filters) && item.filters.every(validReportFilter)) || !unique(report.bookmarks)))return false;
  return report?.version===1 && (!report.calculations || Array.isArray(report.calculations) && report.calculations.every(validCalculation)) && str(report.source?.name) && Array.isArray(report.columns) &&
    validReportData(report) && reportOptional(report.brandPalette,validBrandPalette) &&
    reportOptional(report.defaultPalette,palette=>Object.hasOwn(chartPalettes,palette)) &&
    Array.isArray(report.pages) && report.pages.length>0 && report.pages.every(p=>p && str(p.id) && str(p.name) &&
      (!p.filters || Array.isArray(p.filters) && p.filters.every(validReportFilter)) && str(p.filterField) && (p.filterValue===null || str(p.filterValue)) && Array.isArray(p.visuals) && p.visuals.every(v=>v &&
        str(v.id) && str(v.title) && (!v.format || Object.hasOwn(reportFormats,v.format)) && (!v.drill || str(v.drill)) && (v.target==null || Number.isFinite(v.target) && v.target>0) && Object.hasOwn(chartKinds,v.kind) && Object.hasOwn(chartPalettes,v.palette) && chartAggregates.includes(v.aggregate) &&
        (!v.measure || !reportDistribution(v.kind) && report.measures?.some(measure=>measure.id===v.measure)) &&
        (v.secondary===undefined || str(v.secondary)) &&
        (!v.ohlc || ['open','high','low','close'].every(role=>str(v.ohlc[role]))) &&
        (v.filters===undefined || Array.isArray(v.filters) && v.filters.length<=30 && v.filters.every(validReportFilter)) &&
        (v.filterMode===undefined || ['all','any'].includes(v.filterMode)) &&
        reportOptional(v.appearance,validChartAppearance) && reportOptional(v.analytics,validChartAnalytics) &&
        reportOptional(v.errorBars,validChartErrorBars) && reportOptional(v.facets,validChartFacets) &&
        [v.x,v.y,v.series].every(str)) && unique(p.visuals)) && unique(report.pages);
}
function validReportData(data){
  return Boolean(Array.isArray(data?.columns) && data.columns.length<=128 &&
    data.columns.every(column=>typeof column==='string') && new Set(data.columns).size===data.columns.length &&
    Array.isArray(data.rows) && data.rows.length<=10000 &&
    data.rows.every(row=>Array.isArray(row) && row.length===data.columns.length && row.every(cell=>typeof cell==='string')) &&
    new Blob([JSON.stringify([data.columns,data.rows])]).size<=2*1024*1024);
}
function validReportPrep(step){
  return Boolean(step && reportPrepOperations.includes(step.operation) &&
    ['field','match','value'].every(key=>typeof step[key]==='string' && step[key].length<=4000) &&
    (step.operation==='Unpivot columns'?Array.isArray(step.fields) && step.fields.length>=2 && step.fields.length<=128 &&
      new Set(step.fields).size===step.fields.length && step.fields.every(name=>typeof name==='string' && name) &&
      step.match.trim() && step.match.length<=100 && step.value.trim() && step.value.length<=100 && step.match!==step.value
      :step.field || ['Trim whitespace','Remove blank rows','Remove duplicates'].includes(step.operation)));
}
function prepareReportData(base,steps){
  let {columns,rows}=base;
  for(const step of steps){
    const index=columns.indexOf(step.field);
    if(!validReportPrep(step)){
      throw Error(step.operation==='Unpivot columns'?'Choose at least two columns and distinct output field names.':'Complete the preparation step.');
    }
    if(step.field && index<0)throw Error('A preparation step refers to an unavailable field.');
    const {operation,match,value}=step;
    if(operation==='Unpivot columns'){
      const picked=step.fields.map(field=>columns.indexOf(field));
      if(picked.includes(-1))throw Error('An unpivot column is missing. Edit that preparation step.');
      const indices=columns.flatMap((_,i)=>picked.includes(i)?[]:[i]);
      const next=indices.map(i=>columns[i]);
      if(next.includes(match) || next.includes(value))throw Error('Choose unique names for the unpivot output fields.');
      if(rows.length*picked.length>10000)throw Error('Unpivot would exceed 10,000 rows. Filter the data first.');
      const encoder=new TextEncoder(),expanded=[];
      let bytes=encoder.encode(JSON.stringify([[...next,match,value],[]])).length;
      for(const row of rows){
        const retained=indices.map(i=>row[i]);
        for(const i of picked){
          const output=[...retained,columns[i],row[i]];
          bytes+=encoder.encode(JSON.stringify(output)).length+1;
          if(bytes>2*1024*1024)throw Error('Unpivot would exceed the 2 MB report data limit.');
          expanded.push(output);
        }
      }
      columns=[...next,match,value];rows=expanded;
    }else if(operation==='Remove duplicates'){
      const seen=new Set();
      rows=rows.filter(row=>{
        const key=index===-1?JSON.stringify(row):row[index];
        if(seen.has(key))return false;
        seen.add(key);return true;
      });
    }else if(operation==='Remove blank rows'){
      rows=rows.filter(row=>index===-1?row.some(cell=>cell.trim()):row[index].trim());
    }else if(operation==='Keep matching rows'){
      rows=rows.filter(row=>row[index]===match);
    }else{
      const change=cell=>{
        switch(operation){
          case 'Trim whitespace':return cell.trim();
          case 'Lowercase':return cell.toLowerCase();
          case 'Uppercase':return cell.toUpperCase();
          case 'Fill blanks':return cell.trim()?cell:value;
          case 'Replace values':return cell===match?value:cell;
        }
      };
      if(bytesAfterPreparation(rows,columns,index,change)>2*1024*1024)throw Error('This step exceeds the 2 MB report data limit.');
      rows=rows.map(row=>row.map((cell,i)=>index===-1 || i===index?change(cell):cell));
    }
  }
  return {columns,rows};
}
function bytesAfterPreparation(rows,columns,index,change){
  const encoder=new TextEncoder();
  let bytes=encoder.encode(JSON.stringify([columns,[]])).length;
  for(const row of rows){
    bytes+=encoder.encode(JSON.stringify(row.map((cell,i)=>index===-1 || i===index?change(cell):cell))).length+1;
    if(bytes>2*1024*1024)return bytes;
  }
  return bytes;
}
function validReportMeasure(measure,columns){
  return Boolean(measure && typeof measure.id==='string' && measure.id &&
    typeof measure.name==='string' && measure.name.trim() && measure.name.length<=80 &&
    reportMeasureOperations.includes(measure.operation) && columns.includes(measure.left) &&
    (['Median','Percentile'].includes(measure.operation) || columns.includes(measure.right)) &&
    (measure.operation!=='Percentile' || Number.isFinite(measure.percentile) && measure.percentile>=0 && measure.percentile<=100));
}
function chartDataset(matrix,{allowEmpty=false}={}) {
  const data = matrix.filter(row=>row.some(c=>c!=null && String(c).trim()!==''));
  if (data.length<(allowEmpty?1:2)) throw Error(allowEmpty?'Include a header row with field names.':'Include a header row and at least one data row.');
  const width = data.reduce((max,row)=>Math.max(max,row.length),0);
  if (width>128 || data.length>10001) throw Error('Use up to 128 fields and 10,000 data rows per report.');
  const used=new Set();
  const columns=Array.from({length:width},(_,i)=>{
    const base=String(data[0][i] ?? '').trim() || 'Field '+(i+1);
    let name=base, suffix=2;
    while (used.has(name)) name=base+' ('+(suffix++)+')';
    used.add(name);return name;
  });
  const rows=data.slice(1).map(row=>columns.map((_,i)=>String(row[i] ?? '')));
  if (new Blob([JSON.stringify([columns,rows])]).size>2*1024*1024) throw Error('The report data exceeds 2 MB. Choose a smaller worksheet or CSV.');
  return {columns,rows};
}

const reportRefreshIntervals=[0,30,60,300,900];
function reportFeedURL(value){
  if(typeof value!=='string' || value.length>2048)throw Error('Enter a valid data feed URL.');
  let url;
  try{url=new URL(value);}catch{throw Error('Enter a valid data feed URL.');}
  const loopback=url.protocol==='http:' && url.origin===location.origin && ['localhost','127.0.0.1'].includes(url.hostname);
  if((url.protocol!=='https:' && !loopback) || url.username || url.password || url.hash){
    throw Error('Use an HTTPS feed URL without embedded credentials or fragments.');
  }
  return url;
}
async function requestReportFeed(source,signal,bearer){
  const url=reportFeedURL(source.url);
  let response;
  try{
    response=await fetch(url,{signal,cache:'no-store',credentials:'omit',redirect:'error',
      referrerPolicy:'no-referrer',headers:{...(bearer?{Authorization:'Bearer '+bearer}:{}),Accept:source.format==='json'?'application/json':'text/csv'}});
  }catch(error){
    if(signal?.aborted)throw error;
    throw Error('The feed could not be reached. Check its URL and browser access settings.');
  }
  if(!response.ok || !response.body)throw Error('The feed returned HTTP '+response.status+'.');
  return response.body;
}
async function readReportFeedText(source,signal,bearer){
  const body=await requestReportFeed(source,signal,bearer);
  const reader=body.getReader(),decoder=new TextDecoder();
  let bytes=0,text='';
  try{
    while(true){
      const {value,done}=await reader.read();
      if(done)break;
      bytes+=value.byteLength;
      if(bytes>4*1024*1024){
        await reader.cancel();throw Error('The feed is larger than 4 MB.');
      }
      text+=decoder.decode(value,{stream:true});
    }
  }finally{reader.releaseLock();}
  return text+decoder.decode();
}
async function readReportFeed(source,signal,bearer){
  if(source.grouping){
    const stream=await requestReportFeed(source,signal,bearer);
    return (await readGroupedCSV({stream:()=>stream},source.grouping,signal,64*1024*1024)).matrix;
  }
  return reportFeedMatrix(source,await readReportFeedText(source,signal,bearer));
}
async function readReportDatabase(source,signal,scheduled=false){
  const path='/api/report-sources/'+encodeURIComponent(source.databaseId)+(scheduled?'?scheduled=1':'');
  const response=await fetch(path,{cache:'no-store',signal});
  const result=await response.json();
  if(!response.ok)throw Error(result.error || 'The database connection is unavailable.');
  return {matrix:[result.columns,...result.rows],fetchedAt:result.fetchedAt,refreshError:result.refreshError};
}

async function chartWorkbook(file,sourceBlob) {
  if(file.responseSourceForm){
    const rows=await linkedFormRows(file);
    return {names:['Responses'],read:()=>rows};
  }
  if (!file.officeBlob) {
    const sheets=workbookSheets(file.content);
    return {names:sheets.map(s=>s.name),read:name=>{
      const sheet=sheets.find(s=>s.name===name);
      if (!sheet) throw Error('The worksheet is missing.');
      return evaluateSheet(sheet.rows,sheets,name);
    }};
  }
  const XLSX=await chartLibrary('workbook');
  const blob=sourceBlob || await savedOfficeBlob(file);
  if (blob.size>24*1024*1024) throw Error('Choose a workbook smaller than 24 MB.');
  const book=XLSX.read(await blob.arrayBuffer(),{type:'array',cellDates:true,dense:true,sheetRows:10002});
  async function queryTables(){
    const archive=await readOfficeArchive(blob),tables=[];
    let total=0;
    async function xml(path){
      const part=await archive.read(path,2*1024*1024);if(!part)return null;
      const text=await part.text();if(/<!DOCTYPE/i.test(text))return null;
      return new DOMParser().parseFromString(text,'application/xml');
    }
    const nodes=(root,name)=>Array.from(root?.getElementsByTagNameNS('*',name) || []);
    async function relationships(path){
      const slash=path.lastIndexOf('/')+1;
      const doc=await xml(path.slice(0,slash)+'_rels/'+path.slice(slash)+'.rels');
      return new Map(nodes(doc,'Relationship').filter(r=>r.getAttribute('TargetMode')!=='External').map(r=>{
        const target=new URL(r.getAttribute('Target'),'https://package.invalid/'+path);
        return [r.getAttribute('Id'),target.origin==='https://package.invalid'?target.pathname.slice(1):null];
      }));
    }
    function addRange(name,sheet,ref,headers,dropHead=0,dropTail=0){
      if(!/^\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?$/i.test(ref) || !book.Sheets[sheet])return;
      const range=XLSX.utils.decode_range(ref.replace(/\$/g,''));
      const width=range.e.c-range.s.c+1,height=range.e.r-range.s.r+1;
      total+=width*height;
      if(width>128 || height>10001 || total>1000000)throw Error('Workbook query tables exceed the supported size.');
      const columns=headers || Array.from({length:width},(_,i)=>'Column'+(i+1));
      if(columns.length!==width)throw Error('The workbook table has inconsistent headings.');
      const values=XLSX.utils.sheet_to_json(book.Sheets[sheet],{header:1,range,raw:true,blankrows:true,defval:null,UTC:true});
      tables.push({name,kind:headers?'Table':'DefinedName',columns,rows:values.slice(dropHead,Math.max(dropHead,values.length-dropTail))});
    }
    const main='xl/workbook.xml',rels=await relationships(main);
    for(const sheet of nodes(await xml(main),'sheet')){
      const path=rels.get(sheet.getAttributeNS(officeRelationships,'id'));if(!path)continue;
      const sheetRels=await relationships(path);
      for(const tablePath of sheetRels.values()){
        if(!tablePath || !/(?:^|\/)tables\/[^/]+\.xml$/i.test(tablePath))continue;
        const root=(await xml(tablePath))?.documentElement;if(root?.localName!=='table')continue;
        addRange(root.getAttribute('displayName') || root.getAttribute('name'),sheet.getAttribute('name'),root.getAttribute('ref'),
          nodes(root,'tableColumn').map(c=>c.getAttribute('name')),Number(root.getAttribute('headerRowCount') ?? 1),Number(root.getAttribute('totalsRowCount') || 0));
      }
    }
    for(const defined of book.Workbook?.Names || []){
      if(defined.Name.startsWith('_xlnm.'))continue;
      const m=/^(?:'((?:''|[^'])+)'|([^!]+))!(.+)$/.exec(defined.Ref || '');
      if(m)addRange(defined.Name,(m[1] ?? m[2]).replace(/''/g,"'"),m[3]);
    }
    return tables;
  }
  function querySheets(){
    let cells=0;
    return book.SheetNames.map((name,index)=>{
      const sheet=book.Sheets[name],ref=sheet['!fullref'] || sheet['!ref'];
      const range=ref && XLSX.utils.decode_range(ref);
      if(range){
        cells+=(range.e.r-range.s.r+1)*(range.e.c-range.s.c+1);
        if(range.e.r-range.s.r>10000 || range.e.c-range.s.c>=128 || cells>1000000)throw Error('Use up to 10,000 rows and 128 fields per source sheet.');
      }
      return {name,hidden:Boolean(book.Workbook?.Sheets?.[index]?.Hidden),
        rows:range?XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:true,defval:null,range,UTC:true}):[]};
    });
  }
  return {names:book.SheetNames,queryTables,querySheets,read:name=>{
    const sheet=book.Sheets[name];
    if (!sheet) throw Error('The worksheet is missing.');
    const range=XLSX.utils.decode_range(sheet['!fullref'] || sheet['!ref'] || 'A1');
    if (range.e.r-range.s.r>=10001 || range.e.c-range.s.c>=128) throw Error('Use up to 128 fields and 10,000 data rows per report.');
    const raw=XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:false,defval:''});
    return raw.map(row=>row.map(v=>v instanceof Date ? XLSX.SSF.format('yyyy-mm-dd hh:mm:ss',v).replace(/ 00:00:00$/,'') : v));
  }};
}
const reportNumericFilterOps=['Greater than','Less than','At least','At most'];
const reportBlankFilterOps=['Is blank','Is not blank'];
const reportFilterOps=['Equals','Does not equal','Contains','Does not contain',...reportNumericFilterOps,...reportBlankFilterOps];
function validReportFilter(f) {
  return f && typeof f.field==='string' && reportFilterOps.includes(f.op) && typeof f.value==='string';
}
function matchesReportFilter(cell,rule) {
  if (rule.op==='Is blank') return cell==='';
  if (rule.op==='Is not blank') return cell!=='';
  if (rule.op==='Equals') return cell===rule.value;
  if (rule.op==='Does not equal') return cell!==rule.value;
  if (rule.op==='Contains' || rule.op==='Does not contain') {
    return cell.toLowerCase().includes(rule.value.toLowerCase())===(rule.op==='Contains');
  }
  const x=chartNumber(cell),y=chartNumber(rule.value);
  if (x===null || y===null) return false;
  return rule.op==='Greater than'?x>y:rule.op==='Less than'?x<y:rule.op==='At least'?x>=y:x<=y;
}
function chartFilteredRows(report,page,selection) {
  const field=report.columns.indexOf(page.filterField),selected=report.columns.indexOf(selection?.field);
  const rules=(page.filters || []).map(f=>({...f,i:report.columns.indexOf(f.field)}));
  return report.rows.filter(row=>rules.every(rule=>matchesReportFilter(row[rule.i] ?? '',rule)) && (field<0 || page.filterValue===null || row[field]===page.filterValue) &&
    (selected<0 || row[selected]===selection.value) && (!selection?.parent || row[report.columns.indexOf(selection.parent.field)]===selection.parent.value));
}
function chartVisualRows(report,visual,rows) {
  if(!visual.filters?.length)return rows;
  const rules=visual.filters.map(rule=>({...rule,index:report.columns.indexOf(rule.field)}));
  const match=visual.filterMode==='any'?'some':'every';
  return rows.filter(row=>rules[match](rule=>rule.index>=0 && matchesReportFilter(row[rule.index] ?? '',rule)));
}
function chartFacets(report,visual,rows){
  if(!visual.facets || !reportFacetKinds.includes(visual.kind))return null;
  const index=report.columns.indexOf(visual.facets.field);
  if(index<0)return {issue:'Choose a small multiples field that exists in the data.'};
  const groups=new Map();
  for(const row of chartVisualRows(report,visual,rows)){
    const label=row[index] ?? '';
    if(!groups.has(label))groups.set(label,[]);
    if(groups.size>reportFacetLimit)return {issue:'Filter to '+reportFacetLimit+' groups or fewer for small multiples.'};
    groups.get(label).push(row);
  }
  if(!groups.size)return {issue:'No matching data for small multiples.'};
  return {columns:visual.facets.columns,sharedScale:visual.facets.sharedScale,
    groups:[...groups].sort(([a],[b])=>a.localeCompare(b,undefined,{numeric:true}))
      .map(([label,group])=>({label,points:chartGroups(report,{...visual,filters:undefined},group)}))};
}
function chartGroups(report,visual,rows) {
  rows=chartVisualRows(report,visual,rows);
  const xi=report.columns.indexOf(visual.x),yi=report.columns.indexOf(visual.y),si=reportUsesSeries(visual.kind)?report.columns.indexOf(visual.series):-1;
  if(visual.kind==='histogram')return reportHistogram(rows,yi);
  if(visual.kind==='boxplot')return reportBoxPlot(rows,xi,yi);
  if(visual.kind==='candlestick'){
    const fields=['open','close','low','high'].map(role=>report.columns.indexOf(visual.ohlc?.[role]));
    if(fields.includes(-1))return [];
    const periods=new Map();
    for(const row of rows){
      const x=row[xi] || '';
      const [open,close,low,high]=fields.map(index=>chartNumber(row[index]));
      if([open,close,low,high].some(value=>value===null) || low>Math.min(open,close) || high<Math.max(open,close))
        return [{x,series:'',value:null,ohlc:null}];
      const point=periods.get(x);
      if(point){
        point.ohlc[1]=point.value=close;
        point.ohlc[2]=Math.min(point.ohlc[2],low);
        point.ohlc[3]=Math.max(point.ohlc[3],high);
      }else periods.set(x,{x,series:'',value:close,ohlc:[open,close,low,high]});
    }
    return [...periods.values()];
  }
  const whole=reportWholeMeasure(visual.kind);
  const secondary=reportSecondary(visual.kind)?report.columns.indexOf(visual.secondary):-1;
  const custom=report.measures?.find(measure=>measure.id===visual.measure);
  const left=custom?report.columns.indexOf(custom.left):-1,right=custom?report.columns.indexOf(custom.right):-1;
  const error=reportSupportsErrorBars(visual.kind)?visual.errorBars:null;
  const low=error?.mode==='Fields'?report.columns.indexOf(error.lower):-1;
  const high=error?.mode==='Fields'?report.columns.indexOf(error.upper):-1;
  const buckets=new Map();
  for (const row of rows) {
    const x=whole ? '' : row[xi] ?? '', series=whole ? '' : row[si] ?? '';
    const key=JSON.stringify([x,series]);
    if (!buckets.has(key)) buckets.set(key,custom?{x,series,left:0,right:0,a:0,b:0,product:0,weight:0,values:[]}:
      {x,series,sum:0,count:0,min:Infinity,max:-Infinity,numeric:0,distinct:new Set()});
    const b=buckets.get(key);
    if(low>=0 && high>=0){
      const lower=chartNumber(row[low]),upper=chartNumber(row[high]);
      if(lower!==null && upper!==null && lower<=upper){
        b.interval??={count:0,low:0,high:0,min:Infinity,max:-Infinity};
        b.interval.count++;b.interval.low+=lower;b.interval.high+=upper;
        b.interval.min=Math.min(b.interval.min,lower);b.interval.max=Math.max(b.interval.max,upper);
      }
    }
    if(secondary>=0){
      const value=chartNumber(row[secondary]);
      if(value!==null && (visual.kind!=='bubble' || value>=0))b.secondary=(b.secondary || 0)+value;
    }
    if(custom){
      const a=chartNumber(row[left]),c=chartNumber(row[right]);
      if(a!==null){b.left+=a;b.a++;if(right===-1)b.values.push(a);}
      if(c!==null){b.right+=c;b.b++;}
      if(a!==null && c!==null){b.product+=a*c;b.weight+=c;}
      continue;
    }
    const raw=row[yi],n=chartNumber(raw);
    if (yi===-1 || (raw!=='' && raw!=null)) {b.count++;if (yi>=0) b.distinct.add(raw);}
    if (n!==null) {b.sum+=n;b.min=Math.min(b.min,n);b.max=Math.max(b.max,n);b.numeric++;}
  }
  function measure(b) {
    if(custom){
      let result;
      if(['Median','Percentile'].includes(custom.operation)){
        if(!b.values.length)return null;
        b.values.sort((a,c)=>a-c);
        const index=(b.values.length-1)*(custom.operation==='Median'?0.5:custom.percentile/100);
        const floor=Math.floor(index);
        result=b.values[Math.ceil(index)]*(index-floor)+b.values[floor]*(1-index+floor);
      }else if(custom.operation==='Weighted average')result=b.product/b.weight;
      else if(b.a && b.b){
        if(custom.operation==='Difference of sums')result=b.left-b.right;
        else if(custom.operation==='Percent change')result=(b.left-b.right)/Math.abs(b.right);
        else result=b.left/b.right;
      }
      return Number.isFinite(result)?result:null;
    }
    if (visual.aggregate==='Count') return b.count;
    if (visual.aggregate==='Distinct count') return b.distinct.size;
    if (!b.numeric) return null;
    switch (visual.aggregate) {
      case 'Average': return b.sum/b.numeric;
      case 'Min': return b.min;
      case 'Max': return b.max;
      default: return b.sum;
    }
  }
  const points=[...buckets.values()].map(b=>{
    const point={x:b.x,series:b.series,value:measure(b)};
    if(reportSecondary(visual.kind))point.secondary=Number.isFinite(b.secondary)?b.secondary:null;
    if(error && Number.isFinite(point.value)){
      let interval;
      if(error.mode==='Percent'){
        const offset=Math.abs(point.value)*error.percent/100;
        interval=[point.value-offset,point.value+offset];
      }else if(b.interval){
        const {low,high,min,max,count}=b.interval;
        interval=error.aggregate==='Range'?[min,max]:error.aggregate==='Sum'?[low,high]:[low/count,high/count];
      }
      if(interval?.every(Number.isFinite) && interval[0]<=point.value && interval[1]>=point.value)point.interval=interval;
    }
    return point;
  });
  if (!custom && !points.length && whole && ['Count','Distinct count'].includes(visual.aggregate)) points.push({x:'',series:'',value:0});
  if(visual.kind==='pareto')return points.sort((a,b)=>(b.value || 0)-(a.value || 0));
  if (visual.sort==='Category A–Z') points.sort((a,b)=>a.x.localeCompare(b.x,undefined,{numeric:true}));
  if (visual.sort==='Value descending' || visual.sort==='Value ascending') {
    const sums=new Map();
    for (const p of points) sums.set(p.x,(sums.get(p.x)||0)+(p.value||0));
    points.sort((a,b)=>(sums.get(a.x)-sums.get(b.x))*(visual.sort==='Value descending'?-1:1));
  }
  return points;
}
function reportHistogram(rows,measure) {
  const values=rows.map(row=>chartNumber(row[measure])).filter(value=>value!==null);
  if(!values.length)return [];
  const min=Math.min(...values),max=Math.max(...values);
  if(min===max)return [{x:String(min),series:'',value:values.length}];
  const count=Math.min(30,Math.ceil(Math.sqrt(values.length))), width=(max-min)/count;
  if(!Number.isFinite(width) || !width)return [];
  const format=new Intl.NumberFormat(undefined,{maximumSignificantDigits:12});
  const points=Array.from({length:count},(_,index)=>({
    x:format.format(min+index*width)+' – '+format.format(index===count-1?max:min+(index+1)*width),
    series:'',value:0
  }));
  for(const value of values)points[Math.max(0,Math.min(count-1,Math.floor((value-min)/width)))].value++;
  return points;
}
function reportBoxPlot(rows,category,measure) {
  const groups=new Map();
  for(const row of rows){
    const value=chartNumber(row[measure]);
    if(value===null)continue;
    const label=row[category] ?? '';
    if(!groups.has(label))groups.set(label,[]);
    groups.get(label).push(value);
  }
  return [...groups].map(([x,values])=>{
    values.sort((a,b)=>a-b);
    const quantile=portion=>{
      const index=portion*(values.length-1), low=Math.floor(index);
      return values[low]*(1-(index-low))+values[Math.ceil(index)]*(index-low);
    };
    const box=[values[0],quantile(.25),quantile(.5),quantile(.75),values.at(-1)];
    return {x,series:'',value:box[2],box};
  });
}
function chartTitle(v,report) {
  if(v.title)return v.title;
  if(v.kind==='histogram')return 'Distribution of '+(v.y || 'values');
  if(v.kind==='candlestick')return v.x?'Price range by '+v.x:'Price range';
  if(v.kind==='boxplot')return (v.y || 'Values')+' distribution'+(v.x?' by '+v.x:'');
  const name=report?.measures?.find(measure=>measure.id===v.measure)?.name;
  return (name || (v.aggregate==='Count' && !v.y ? 'Row count' : v.aggregate+' of '+v.y))+(v.x && !reportWholeMeasure(v.kind)?' by '+v.x:'');
}
const reportFormats = {
  Number:new Intl.NumberFormat(undefined,{maximumFractionDigits:3}),Integer:new Intl.NumberFormat(undefined,{maximumFractionDigits:0}),
  Percent:new Intl.NumberFormat(undefined,{style:'percent',maximumFractionDigits:2}),
  USD:new Intl.NumberFormat(undefined,{style:'currency',currency:'USD'}),EUR:new Intl.NumberFormat(undefined,{style:'currency',currency:'EUR'})
};
function chartFormat(n,format='Number') {return n==null?'—':(reportFormats[format] || reportFormats.Number).format(n);}
function chartReportText(report) {
  return report.pages.map(page=>{
    const rows=chartFilteredRows(report,page);
    return [page.name,...page.visuals.map(v=>chartTitle(v,report)+'\n'+chartGroups(report,v,rows).slice(0,100).map(p=>[p.x,p.series,chartFormat(p.value,v.format)].filter(Boolean).join(' · ')).join('\n'))].join('\n\n');
  }).join('\n\n');
}
function chartExportCsv(name,rows) {
  const quote=v=>{
    const raw=String(v??'');
    const safe=/^[\s]*[=+@-]/.test(raw) && chartNumber(raw)===null ? "'"+raw : raw;
    return '"'+safe.replaceAll('"','""')+'"';
  };
  downloadFile(name+'.csv','text/csv;charset=utf-8',rows.map(r=>r.map(quote).join(',')).join('\r\n'));
}

const reportOperations=['Add','Subtract','Multiply','Divide','Month','Year'];
function validCalculation(calc) {
  return calc && ['name','left','right'].every(k=>typeof calc[k]==='string') && reportOperations.includes(calc.op);
}
function addReportCalculation(data,calc) {
  const a=data.columns.indexOf(calc.left),b=data.columns.indexOf(calc.right),date=['Month','Year'].includes(calc.op);
  if(!validCalculation(calc) || a<0 || (!date && b<0))throw Error('Choose fields available in this source.');
  if(!calc.name || data.columns.includes(calc.name))throw Error('Choose a unique field name.');
  if(data.columns.length>=128)throw Error('A report supports up to 128 fields.');
  data.rows=data.rows.map(row=>{
    const x=chartNumber(row[a]),y=chartNumber(row[b]);
    let value='';
    if(date) {
      const iso=/^(\d{4})-(0[1-9]|1[0-2])(?:-|$)/.exec(row[a]);
      if(iso)value=calc.op==='Year'?iso[1]:iso[1]+'-'+iso[2];
    } else if(x!==null && y!==null) {
      const n=calc.op==='Add'?x+y:calc.op==='Subtract'?x-y:calc.op==='Multiply'?x*y:x/y;
      if(Number.isFinite(n))value=String(n);
    }
    return [...row,value];
  });
  if(data.rows.length && data.rows.every(row=>row.at(-1)===''))throw Error(date?'Choose an ISO date field such as 2026-12-03.':'These fields produce no numeric results.');
  data.columns=[...data.columns,calc.name];
  if(new Blob([JSON.stringify([data.columns,data.rows])]).size>2*1024*1024)throw Error('This calculated field exceeds the 2 MB report data limit.');
}

function reportPlotIssue(v,points) {
  if(v.kind==='candlestick'){
    if(!points.length && ['open','high','low','close'].some(role=>!v.ohlc?.[role]))return 'Choose the open, high, low and close fields in Build visual.';
    if(points.some(point=>!point.ohlc))return 'Each price row needs four numeric prices, with open and close between low and high.';
  }
  if(!points.length || points.every(p=>p.value===null && (v.kind!=='combo' || p.secondary===null)))return 'No matching numeric data.';
  if(v.appearance?.scale==='Logarithmic' && reportLogKinds.includes(v.kind) &&
    points.some(point=>typeof point.value==='number' && point.value<=0))return 'A logarithmic axis requires positive values. Choose Linear or filter out zero and negative values.';
  if(reportNumericCategory(v.kind) && points.every(p=>chartNumber(p.x)===null || p.value===null))return 'Choose a numeric category.';
  if(reportSecondary(v.kind) && !v.secondary)return v.kind==='bubble'?'Choose a bubble size field.':'Choose a line field.';
  if(v.kind==='bubble' && points.every(p=>!(p.secondary>0)))return 'Choose a bubble size field with positive values.';
  if(v.kind==='heatmap' && !v.series)return 'Choose a Series field to set the heatmap rows.';
  if(v.kind==='sankey' && !v.series)return 'Choose a Series field to set the flow destinations.';
  if(v.kind==='sankey' && new Set(points.map(p=>p.x)).size+new Set(points.map(p=>p.series)).size>80)return 'Filter to 80 combined source and destination categories or fewer.';
  if((reportAreaWeighted(v.kind) || ['radar','gauge'].includes(v.kind)) && points.some(p=>p.value<0))return chartKinds[v.kind]+' requires nonnegative values.';
  if(reportAreaWeighted(v.kind) && !points.some(p=>p.value>0)){
    return chartKinds[v.kind]+' needs at least one positive value.';
  }
  if(v.kind==='radar' && new Set(points.map(p=>p.x)).size<3)return 'Choose a category with at least three values for the radar axes.';
  if(v.kind==='radar' && new Set(points.map(p=>p.x)).size>24)return 'Filter to 24 categories or fewer for the radar axes.';
  const groups=new Set(points.map(p=>p.series)).size;
  if(groups>80 || groups*new Set(points.map(p=>p.x)).size>60000)return 'Filter the page or choose a series with fewer distinct values to draw this visual.';
  return '';
}
function reportPlotOption(v,points,messages=[],referenceKey=[]) {
  const option=baseReportPlotOption(v,points);
  applyChartAppearance(option,v);
  if(v.panelColors){
    const colors=v.appearance?.color?[v.appearance.color,...reportPaletteColors(v).slice(1)]:reportPaletteColors(v);
    option.color=option.series.map(series=>colors[(v.panelColors.get(series.name) ?? v.panelColors.get('') ?? 0)%colors.length]);
  }
  applyChartTrend(option,v,points);
  const before=option.series.length;
  applyReportTimeAnalytics(option,v,points,messages);
  if(option.series.length>before && v.appearance?.legend!=='Hidden')reportOverlayLegend(option);
  applyReportErrorBars(option,v,points,messages);
  applyChartReferences(option,v,points,referenceKey);
  return option;
}
function reportPanelVisual(visual,panels){
  const names=[...new Set(panels.groups.flatMap(group=>group.points.map(point=>point.series)))].sort();
  visual={...visual,panelColors:new Map(names.map((name,index)=>[name,index]))};
  if(!panels.sharedScale)return visual;
  const appearance={...visual.appearance};
  let min=Infinity,max=-Infinity;
  const include=value=>{
    if(!Number.isFinite(value) || appearance.scale==='Logarithmic' && value<=0)return;
    min=Math.min(min,value);max=Math.max(max,value);
  };
  for(const {points} of panels.groups){
    const categories=[...new Set(points.map(point=>point.x))];
    const forecasts=visual.analytics?.forecast,series=new Map();
    const canForecast=forecasts && appearance.scale!=='Logarithmic' && reportTimeKinds.includes(visual.kind) &&
      reportFutureCategories(categories,forecasts);
    for(const point of points){
      include(point.value);for(const bound of point.interval || [])include(bound);
      if(canForecast){
        if(!series.has(point.series))series.set(point.series,new Map());
        series.get(point.series).set(point.x,point.value);
      }
    }
    for(const values of series.values())for(const prediction of reportForecast(categories.map(x=>values.get(x)),forecasts,visual.analytics.seasonLength)){
      include(prediction[2]);include(prediction[3]);
    }
  }
  for(const reference of visual.analytics?.references || []){
    if(reference.axis==='horizontal')continue;
    include(reference.value);include(reference.end);
  }
  if(!Number.isFinite(min) || !Number.isFinite(max))return visual;
  if(appearance.scale==='Logarithmic'){
    min=10**Math.floor(Math.log10(min));max=10**Math.ceil(Math.log10(max));
    if(min===max)max*=10;
  }else{
    min=Math.min(0,min);max=Math.max(0,max);
    if(min===max)max=1;
  }
  min=appearance.minimum ?? min;max=appearance.maximum ?? max;
  if(!Number.isFinite(min) || !Number.isFinite(max) || min>=max)return visual;
  return {...visual,appearance:{...appearance,minimum:min,maximum:max}};
}
function baseReportPlotOption(v,points) {
  const grouped=new Map(),categories=[...new Set(points.map(p=>p.x))];
  for (const point of points) {
    if (!grouped.has(point.series)) grouped.set(point.series,new Map());
    grouped.get(point.series).set(point.x,point.value);
  }
  const axis={axisLine:{lineStyle:{color:'#565656'}},axisLabel:{color:'#bdbdbd',hideOverlap:true},splitLine:{lineStyle:{color:'#252525'}}};
  const option={animation:false,color:reportPaletteColors(v),backgroundColor:'#080808',
    textStyle:{fontFamily:'Instrument Sans, sans-serif',color:'#ddd'},
    tooltip:{valueFormatter:n=>chartFormat(n,v.format),trigger:'item',renderMode:'richText',backgroundColor:'#202020',borderColor:'#444',textStyle:{color:'#fff'},confine:true},
    legend:{show:Boolean(v.series),bottom:0,type:'scroll',textStyle:{color:'#bbb'},pageTextStyle:{color:'#bbb'}}};
  if (['pie','solidPie','rose','funnel','treemap','sunburst','sankey','gauge','radar'].includes(v.kind)) {
    option.legend.show=false;
    const marks=points.filter(p=>p.value!==null).map(p=>({name:[p.x || '(blank)',p.series].filter(Boolean).join(' · '),value:p.value,category:p.x}));
    const label={color:'#eee',overflow:'truncate'};
    if(['pie','solidPie','rose'].includes(v.kind)){
      option.series=[{type:'pie',radius:v.kind==='pie'?['39%','66%']:v.kind==='rose'?['12%','66%']:'64%',
        roseType:v.kind==='rose'?'area':undefined,stillShowZeroSum:false,label:{...label,width:75},data:marks}];
    } else if(v.kind==='funnel'){
      option.series=[{type:'funnel',sort:'none',left:'15%',width:'65%',top:10,bottom:10,gap:3,label:{...label,position:'inside'},data:marks}];
    } else if(v.kind==='treemap' || v.kind==='sunburst'){
      const branches=new Map();
      for(const {x:category,series,value} of points){
        if(!(value>0))continue;
        if(!branches.has(category))branches.set(category,{name:category || '(blank)',category,value:0,children:[]});
        const branch=branches.get(category);
        branch.value+=value;
        if(v.series)branch.children.push({name:series || '(blank)',value,category});
      }
      const hierarchy=[...branches.values()].map(({children,...item})=>children.length?{...item,children}:item);
      const settings=v.kind==='treemap'?{roam:false,nodeClick:false,breadcrumb:{show:false},left:4,right:4,top:6,bottom:6}
        :{radius:['12%','86%'],nodeClick:false};
      option.series=[{type:v.kind,...settings,label,data:hierarchy}];
    } else if(v.kind==='sankey'){
      const nodes=new Map(), links=[];
      for(const {x,series,value} of points){
        if(!(value>0))continue;
        const source='Source: '+(x || '(blank)'), target='Destination: '+(series || '(blank)');
        nodes.set(source,{name:source,category:x,depth:0});
        nodes.set(target,{name:target,depth:1});
        links.push({source,target,value,category:x});
      }
      option.series=[{type:'sankey',left:8,right:94,top:8,bottom:8,draggable:false,
        label:{...label,width:80,formatter:entry=>entry.name.replace(/^(Source|Destination): /,'')},
        lineStyle:{color:'gradient',opacity:.35},data:[...nodes.values()],links}];
    } else if(v.kind==='gauge'){
      const value=marks[0]?.value ?? 0, target=v.target || (v.format==='Percent'?1:100), max=Math.max(value,target);
      option.series=[{type:'gauge',min:0,max,radius:'88%',progress:{show:true},pointer:{show:false},
        axisTick:{show:false},splitLine:{show:false},axisLabel:{show:false},detail:{color:'#eee',fontSize:22,
          formatter:n=>chartFormat(n,v.format)+' / '+chartFormat(target,v.format)},data:[{value}]}];
    } else {
      option.legend.show=Boolean(v.series);
      option.radar={radius:'62%',indicator:categories.map(x=>({name:x || '(blank)',max:Math.max(1,...points.filter(p=>p.x===x).map(p=>p.value))})),
        axisName:{color:'#bbb'},splitArea:{show:false},splitLine:axis.splitLine};
      option.tooltip={...option.tooltip,valueFormatter:undefined};
      option.series=[{type:'radar',areaStyle:{opacity:.12},data:[...grouped].map(([name,values])=>({
        name:name || v.y || 'Rows',value:categories.map(x=>values.get(x) ?? null)
      }))}];
    }
    return option;
  }
  const category={...axis,type:'category',data:categories,axisLabel:{...axis.axisLabel,width:85,overflow:'truncate',formatter:value=>value || '(blank)'}};
  const valueAxis={...axis,type:'value',axisLabel:{...axis.axisLabel,formatter:n=>chartFormat(n,v.format)}};
  const horizontal=reportHorizontalKinds.includes(v.kind),scatter=reportNumericCategory(v.kind);
  option.grid={left:12,right:20,top:18,bottom:v.series?38:12,containLabel:true};
  option.xAxis=scatter?{...axis,type:'value'}:horizontal?valueAxis:category;
  option.yAxis=horizontal ? category : valueAxis;
  if (horizontal) option.yAxis.inverse=true;
  if(v.kind==='bubble'){
    let maximum=0;
    const series=new Map();
    for(const point of points){
      const x=chartNumber(point.x);
      if(x===null || point.value===null || !(point.secondary>0))continue;
      maximum=Math.max(maximum,point.secondary);
      if(!series.has(point.series))series.set(point.series,[]);
      series.get(point.series).push({category:point.x,value:[x,point.value,point.secondary]});
    }
    option.tooltip={...option.tooltip,valueFormatter:undefined,formatter:info=>{
      const [x,y,size]=info.value;
      return 'Horizontal '+chartFormat(x)+'\nValue '+chartFormat(y,v.format)+'\nSize '+chartFormat(size);
    }};
    option.series=[...series].map(([name,data])=>({type:'scatter',name, data,
      symbolSize:point=>Math.max(4,Math.sqrt(point[2]/maximum)*36),itemStyle:{opacity:.72}}));
    return option;
  }
  if(v.kind==='heatmap'){
    const heatSeries=[...grouped.keys()];
    const values=points.map(p=>p.value).filter(Number.isFinite);
    const min=values.length?Math.min(...values):0, max=values.length?Math.max(...values):0;
    const categoryIndex=new Map(categories.map((name,index)=>[name,index]));
    const seriesIndex=new Map(heatSeries.map((name,index)=>[name,index]));
    option.legend.show=false;
    option.yAxis={...axis,type:'category',data:heatSeries.map(name=>name || '(blank)')};
    option.grid.bottom=38;
    option.visualMap={show:true,min,max:max===min?min+1:max,dimension:2,orient:'horizontal',left:'center',bottom:2,
      textStyle:{color:'#bbb'},inRange:{color:[reportPaletteColors(v)[0],reportPaletteColors(v)[1],reportPaletteColors(v)[2]]}};
    option.tooltip.valueFormatter=undefined;
    option.series=[{type:'heatmap',data:points.filter(p=>p.value!==null).map(p=>({
      value:[categoryIndex.get(p.x),seriesIndex.get(p.series),p.value],category:p.x
    }))}];
    return option;
  }
  if (categories.length>18 && !scatter) {
    option.dataZoom=[{type:'slider',[horizontal?'yAxisIndex':'xAxisIndex']:0,startValue:0,endValue:17,height:12,width:horizontal?12:undefined,
      ...(horizontal?{right:0,height:'80%'}:{bottom:v.series?26:2}),backgroundColor:'#141414',borderColor:'#333',showDetail:false}];
    if (!horizontal) option.grid.bottom+=18;
  }
  if(v.kind==='combo'){
    const shared=v.appearance?.sharedValueAxis===true;
    option.grid.right=32;option.grid.bottom+=20;
    option.legend.show=true;
    option.yAxis=shared?[valueAxis]:[valueAxis,{...axis,type:'value',splitLine:{show:false}}];
    option.series=[{type:'bar',name:v.y || 'Row count',data:points.map(point=>({category:point.x,value:point.value}))},
      {type:'line',name:'Sum of '+v.secondary,yAxisIndex:shared?0:1,data:points.map(point=>({category:point.x,value:point.secondary})),
        tooltip:{valueFormatter:value=>chartFormat(value)}}];
    return option;
  }
  if(v.kind==='candlestick'){
    const [up,down]=reportPaletteColors(v);
    option.tooltip.valueFormatter=undefined;
    option.yAxis.scale=true;
    option.series=[{type:'candlestick',name:'Price',itemStyle:{color:v.appearance?.color || up,color0:down,borderColor:v.appearance?.color || up,borderColor0:down},
      data:points.map(point=>({category:point.x,value:point.ohlc}))}];
    return option;
  }
  if(v.kind==='boxplot'){
    option.tooltip.valueFormatter=undefined;
    option.series=[{type:'boxplot',data:points.map(p=>({value:p.box,category:p.x}))}];
    return option;
  }
  if(v.kind==='pareto'){
    let cumulative=0;
    const total=points.reduce((sum,point)=>sum+(point.value || 0),0);
    option.grid.right=41;
    option.yAxis=[valueAxis,{...valueAxis,min:0,max:1,splitLine:{show:false},axisLabel:{...valueAxis.axisLabel,formatter:n=>chartFormat(n,'Percent')}}];
    option.series=[{type:'bar',name:v.y || 'Rows',data:points.map(p=>({value:p.value,category:p.x}))},
      {type:'line',name:'Cumulative percentage',yAxisIndex:1,data:points.map(p=>{
        cumulative+=p.value || 0;
        return {value:cumulative/total,category:p.x};
      }),tooltip:{valueFormatter:n=>chartFormat(n,'Percent')}}];
    return option;
  }
  if(v.kind==='waterfall'){
    let running=0;
    option.tooltip.valueFormatter=undefined;
    option.series=[{type:'custom',encode:{x:0,y:[1,2],tooltip:3},
      renderItem(params,api){
        const start=api.coord([api.value(0),api.value(1)]),end=api.coord([api.value(0),api.value(2)]);
        const width=Math.min(54,api.size([1,0])[0]*.62), bounds=params.coordSys;
        const x=Math.max(bounds.x,start[0]-width/2),right=Math.min(bounds.x+bounds.width,start[0]+width/2);
        const y=Math.max(bounds.y,Math.min(start[1],end[1])),bottom=Math.min(bounds.y+bounds.height,Math.max(start[1],end[1]));
        if(right<=x || bottom<=y)return;
        return {type:'rect',shape:{x,y,width:right-x,height:bottom-y},
          style:{fill:api.value(3)>=0?(v.appearance?.color || reportPaletteColors(v)[0]):reportPaletteColors(v)[1]}};
      },
      data:points.map((p,index)=>{
        const start=running;
        running+=p.value ?? 0;
        return {name:p.x || '(blank)',value:[index,start,running,p.value],category:p.x};
      })}];
    return option;
  }
  const percent=reportPercentStack(v.kind);
  const totals=percent?new Map(categories.map(x=>[x,[...grouped.values()].reduce((sum,values)=>sum+(values.get(x) || 0),0)])):null;
  if(percent){
    option[horizontal?'xAxis':'yAxis']={...valueAxis,min:0,max:1,axisLabel:{...valueAxis.axisLabel,formatter:n=>chartFormat(n,'Percent')}};
    option.tooltip.valueFormatter=n=>chartFormat(n,'Percent');
  }
  const line=['line','step','area','stackArea','percentArea'].includes(v.kind);
  option.series=[...grouped].map(([series,values])=>({
    name:series || (v.kind==='histogram'?'Frequency':v.y || 'Rows'),type:scatter || v.kind==='dot'?'scatter':line?'line':'bar',
    stack:percent || ['stack','stackBar','stackArea'].includes(v.kind)?'values':undefined,
    step:v.kind==='step'?'middle':undefined,areaStyle:['area','stackArea','percentArea'].includes(v.kind)?{opacity:.22}:undefined,
    encode:v.kind==='dot'?{x:0,y:1,tooltip:0}:undefined,
    symbolSize:scatter?9:5,barMaxWidth:v.kind==='histogram'?undefined:60,barCategoryGap:v.kind==='histogram'?'0%':undefined,
    data:categories.filter(x=>!scatter || chartNumber(x)!==null && values.get(x)!=null)
      .map(x=>({value:scatter?[chartNumber(x),values.get(x)]:v.kind==='dot'?[values.get(x)??null,x]:percent?(totals.get(x)?(values.get(x) || 0)/totals.get(x):0):values.get(x)??null,
        category:v.kind==='histogram'?undefined:x}))
  }));
  return option;
}
