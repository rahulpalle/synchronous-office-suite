// Reports persist their data snapshot alongside the field bindings so a saved report can reopen offline.
const chartKinds = {
  column:'Column',bar:'Bar',stack:'Stacked column',stackBar:'Stacked bar',percentStack:'100% stacked column',
  line:'Line',step:'Step line',area:'Area',stackArea:'Stacked area',waterfall:'Waterfall',pareto:'Pareto',
  pie:'Donut',solidPie:'Pie',rose:'Rose chart',funnel:'Funnel',treemap:'Treemap',sunburst:'Sunburst',sankey:'Sankey',
  scatter:'Scatter',dot:'Dot plot',heatmap:'Heatmap',histogram:'Histogram',boxplot:'Box plot',radar:'Radar',
  gauge:'Gauge',table:'Summary table',kpi:'KPI'
};
const reportVisualFamilies = {
  'Comparison and trends':['column','bar','stack','stackBar','percentStack','line','step','area','stackArea','waterfall','pareto'],
  'Parts and hierarchy':['pie','solidPie','rose','funnel','treemap','sunburst','sankey'],
  'Distribution and relationships':['scatter','dot','heatmap','histogram','boxplot','radar'],
  'Totals and tables':['gauge','kpi','table']
};
const reportWholeMeasure = kind => ['kpi','gauge'].includes(kind);
const reportAreaWeighted = kind => ['pie','solidPie','rose','funnel','treemap','sunburst','sankey','percentStack','pareto'].includes(kind);
const reportCategoryInteractive = kind => !['histogram','kpi','gauge'].includes(kind);
const reportUsesSeries = kind => !['pie','solidPie','rose','funnel','waterfall','pareto','histogram','boxplot','gauge','kpi'].includes(kind);
const chartAggregates = ['Sum','Average','Count','Distinct count','Min','Max'];
const chartPalettes = {
  Studio:['#8ab4ff','#6ad6b4','#f6bd78','#bca6fb','#f58ca8','#8bd3e6','#e1db82'],
  Mono:['#f1f1f1','#aaa','#777','#c6c6c6','#999','#ddd'],
  Ocean:['#61d2cd','#60a9ef','#9991f6','#86dbb8','#93d7f1'],
  Ember:['#ffb878','#ed817f','#d59cd9','#ffda91','#c68c74']
};
const chartLibraries = new Map();
function chartLibrary(name) {
  const spec = name === 'workbook' ? ['XLSX','xlsx-0.20.3.min.js'] : ['echarts','echarts-6.0.0.min.js'];
  if (window[spec[0]]) return Promise.resolve(window[spec[0]]);
  if (!chartLibraries.has(name)) chartLibraries.set(name,new Promise((resolve,reject)=>{
    const script = document.createElement('script');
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
  const columns=[...left.columns,...step.fields.map(f=>f.to)],rows=[];
  if(columns.length>128)throw Error('A joined report supports up to 128 fields.');
  for(const row of left.rows) {
    const matches=index.get(row[a]) || (step.mode==='left'?[null]:[]);
    if(rows.length+matches.length>10000)throw Error('The join exceeds 10,000 rows. Choose a more specific key.');
    for(const match of matches) rows.push([...row,...fields.map(i=>match?.[i] ?? '')]);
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
function newReportVisual(report,kind='column') {
  const measures=chartMeasures(report);
  return {id:crypto.randomUUID(),kind,title:'',x:report.columns.find(c=>!measures.includes(c)) || report.columns[0] || '',
    y:measures[0] || '',series:'',aggregate:measures.length?'Sum':'Count',sort:'Source order',palette:'Studio',wide:false};
}
function validChartReport(report) {
  const str=v=>typeof v==='string';
  const unique=items=>new Set(items.map(i=>i.id)).size===items.length;
  if(report?.source?.url){
    try{reportFeedURL(report.source.url);}catch{return false;}
    if(!['csv','json'].includes(report.source.format) || report.source.sheetId)return false;
  }
  if(report?.source?.databaseId && (typeof report.source.databaseId!=='string' ||
    !/^[a-z0-9][a-z0-9-]{0,63}$/.test(report.source.databaseId) || report.source.url || report.source.sheetId))return false;
  if(report?.refreshSeconds!==undefined && !reportRefreshIntervals.includes(report.refreshSeconds))return false;
  return report?.version===1 && (!report.calculations || Array.isArray(report.calculations) && report.calculations.every(validCalculation)) && str(report.source?.name) && Array.isArray(report.columns) &&
    report.columns.every(str) && new Set(report.columns).size===report.columns.length &&
    Array.isArray(report.rows) && report.rows.length<=10000 && report.columns.length<=128 &&
    report.rows.every(row=>Array.isArray(row) && row.length===report.columns.length && row.every(str)) &&
    new Blob([JSON.stringify([report.columns,report.rows])]).size<=2*1024*1024 &&
    Array.isArray(report.pages) && report.pages.length>0 && report.pages.every(p=>p && str(p.id) && str(p.name) &&
      (!p.filters || Array.isArray(p.filters) && p.filters.every(validReportFilter)) && str(p.filterField) && (p.filterValue===null || str(p.filterValue)) && Array.isArray(p.visuals) && p.visuals.every(v=>v &&
        str(v.id) && str(v.title) && (!v.format || Object.hasOwn(reportFormats,v.format)) && (!v.drill || str(v.drill)) && (v.target==null || Number.isFinite(v.target) && v.target>0) && Object.hasOwn(chartKinds,v.kind) && Object.hasOwn(chartPalettes,v.palette) && chartAggregates.includes(v.aggregate) &&
        [v.x,v.y,v.series].every(str)) && unique(p.visuals)) && unique(report.pages);
}
function chartDataset(matrix,{allowEmpty=false}={}) {
  const data = matrix.filter(row=>row.some(c=>c!=null && String(c).trim()!==''));
  if (data.length<(allowEmpty?1:2)) throw Error('Include a header row and at least one data row.');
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
async function readReportFeed(source,signal){
  const url=reportFeedURL(source.url);
  let response;
  try{
    response=await fetch(url,{signal,cache:'no-store',credentials:'omit',redirect:'error',
      referrerPolicy:'no-referrer',headers:{Accept:source.format==='json'?'application/json':'text/csv'}});
  }catch(error){
    if(signal?.aborted)throw error;
    throw Error('The feed could not be reached. Check its URL and browser access settings.');
  }
  if(!response.ok || !response.body)throw Error('The feed returned HTTP '+response.status+'.');
  const reader=response.body.getReader(),decoder=new TextDecoder();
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
  text+=decoder.decode();
  if(source.format==='csv')return parseCSV(text);
  let records;
  try{records=JSON.parse(text);}catch{throw Error('This feed did not return valid JSON.');}
  if(Array.isArray(records) && !records.length && Array.isArray(source.feedFields) && source.feedFields.length){
    return [source.feedFields];
  }
  if(!Array.isArray(records) || !records.length || records.length>10000 ||
    records.some(item=>!item || Array.isArray(item) || typeof item!=='object' ||
      Object.values(item).some(value=>value!==null && !['string','number','boolean'].includes(typeof value)))){
    throw Error('Use a JSON array of up to 10,000 flat records.');
  }
  const fields=new Set();
  for(const item of records)for(const key of Object.keys(item)){
    fields.add(key);
    if(fields.size>128)throw Error('Use up to 128 fields.');
  }
  const columns=[...fields];
  return [columns,...records.map(item=>columns.map(key=>Object.hasOwn(item,key)?item[key]:''))];
}
async function readReportDatabase(source,signal,scheduled=false){
  const path='/api/report-sources/'+encodeURIComponent(source.databaseId)+(scheduled?'?scheduled=1':'');
  const response=await fetch(path,{cache:'no-store',signal});
  const result=await response.json();
  if(!response.ok)throw Error(result.error || 'The database connection is unavailable.');
  return {matrix:[result.columns,...result.rows],fetchedAt:result.fetchedAt,refreshError:result.refreshError};
}

async function chartWorkbook(file) {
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
  const blob=await savedOfficeBlob(file);
  if (blob.size>24*1024*1024) throw Error('Choose a workbook smaller than 24 MB.');
  const book=XLSX.read(await blob.arrayBuffer(),{type:'array',cellDates:true,dense:true,sheetRows:10002});
  return {names:book.SheetNames,read:name=>{
    const sheet=book.Sheets[name];
    if (!sheet) throw Error('The worksheet is missing.');
    const range=XLSX.utils.decode_range(sheet['!fullref'] || sheet['!ref'] || 'A1');
    if (range.e.r-range.s.r>=10001 || range.e.c-range.s.c>=128) throw Error('Use up to 128 fields and 10,000 data rows per report.');
    const raw=XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,blankrows:false,defval:''});
    return raw.map(row=>row.map(v=>v instanceof Date ? XLSX.SSF.format('yyyy-mm-dd hh:mm:ss',v).replace(/ 00:00:00$/,'') : v));
  }};
}
const reportFilterOps=['Equals','Contains','Greater than','Less than','At least','At most','Is blank'];
function validReportFilter(f) {
  return f && typeof f.field==='string' && reportFilterOps.includes(f.op) && typeof f.value==='string';
}
function matchesReportFilter(cell,rule) {
  if (rule.op==='Is blank') return cell==='';
  if (rule.op==='Equals') return cell===rule.value;
  if (rule.op==='Contains') return cell.toLowerCase().includes(rule.value.toLowerCase());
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
function chartGroups(report,visual,rows) {
  const xi=report.columns.indexOf(visual.x),yi=report.columns.indexOf(visual.y),si=reportUsesSeries(visual.kind)?report.columns.indexOf(visual.series):-1;
  if(visual.kind==='histogram')return reportHistogram(rows,yi);
  if(visual.kind==='boxplot')return reportBoxPlot(rows,xi,yi);
  const whole=reportWholeMeasure(visual.kind);
  const buckets=new Map();
  for (const row of rows) {
    const x=whole ? '' : row[xi] ?? '', series=whole ? '' : row[si] ?? '';
    const key=JSON.stringify([x,series]);
    if (!buckets.has(key)) buckets.set(key,{x,series,sum:0,count:0,min:Infinity,max:-Infinity,numeric:0,distinct:new Set()});
    const b=buckets.get(key),raw=row[yi],n=chartNumber(raw);
    if (yi===-1 || (raw!=='' && raw!=null)) {b.count++;if (yi>=0) b.distinct.add(raw);}
    if (n!==null) {b.sum+=n;b.min=Math.min(b.min,n);b.max=Math.max(b.max,n);b.numeric++;}
  }
  function measure(b) {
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
  const points=[...buckets.values()].map(b=>({x:b.x,series:b.series,value:measure(b)}));
  if (!points.length && whole && ['Count','Distinct count'].includes(visual.aggregate)) points.push({x:'',series:'',value:0});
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
function chartTitle(v) {
  if(v.title)return v.title;
  if(v.kind==='histogram')return 'Distribution of '+(v.y || 'values');
  if(v.kind==='boxplot')return (v.y || 'Values')+' distribution'+(v.x?' by '+v.x:'');
  return (v.aggregate==='Count' && !v.y ? 'Row count' : v.aggregate+' of '+v.y)+(v.x && !reportWholeMeasure(v.kind)?' by '+v.x:'');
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
    return [page.name,...page.visuals.map(v=>chartTitle(v)+'\n'+chartGroups(report,v,rows).slice(0,100).map(p=>[p.x,p.series,chartFormat(p.value,v.format)].filter(Boolean).join(' · ')).join('\n'))].join('\n\n');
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
  if(!points.length || points.every(p=>p.value===null))return 'No matching numeric data.';
  if(v.kind==='scatter' && points.every(p=>chartNumber(p.x)===null || p.value===null))return 'Choose a numeric category for the scatter plot.';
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
  const horizontal=['bar','stackBar','dot'].includes(v.kind),scatter=v.kind==='scatter';
  option.grid={left:12,right:20,top:18,bottom:v.series?38:12,containLabel:true};
  option.xAxis=scatter?{...axis,type:'value'}:horizontal?valueAxis:category;
  option.yAxis=horizontal ? category : valueAxis;
  if (horizontal) option.yAxis.inverse=true;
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
      textStyle:{color:'#bbb'},inRange:{color:[chartPalettes[v.palette][0],chartPalettes[v.palette][1],chartPalettes[v.palette][2]]}};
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
          style:{fill:chartPalettes[v.palette][api.value(3)>=0?0:1]}};
      },
      data:points.map((p,index)=>{
        const start=running;
        running+=p.value ?? 0;
        return {name:p.x || '(blank)',value:[index,start,running,p.value],category:p.x};
      })}];
    return option;
  }
  const percent=v.kind==='percentStack';
  const totals=percent?new Map(categories.map(x=>[x,[...grouped.values()].reduce((sum,values)=>sum+(values.get(x) || 0),0)])):null;
  if(percent){
    option.yAxis={...valueAxis,max:1,axisLabel:{...valueAxis.axisLabel,formatter:n=>chartFormat(n,'Percent')}};
    option.tooltip.valueFormatter=n=>chartFormat(n,'Percent');
  }
  const line=['line','step','area','stackArea'].includes(v.kind);
  option.series=[...grouped].map(([series,values])=>({
    name:series || (v.kind==='histogram'?'Frequency':v.y || 'Rows'),type:scatter || v.kind==='dot'?'scatter':line?'line':'bar',
    stack:['stack','stackBar','stackArea','percentStack'].includes(v.kind)?'values':undefined,
    step:v.kind==='step'?'middle':undefined,areaStyle:['area','stackArea'].includes(v.kind)?{opacity:.22}:undefined,
    encode:v.kind==='dot'?{x:0,y:1,tooltip:0}:undefined,
    symbolSize:scatter?9:5,barMaxWidth:v.kind==='histogram'?undefined:60,barCategoryGap:v.kind==='histogram'?'0%':undefined,
    data:categories.filter(x=>!scatter || chartNumber(x)!==null && values.get(x)!=null)
      .map(x=>({value:scatter?[chartNumber(x),values.get(x)]:v.kind==='dot'?[values.get(x)??null,x]:percent?(totals.get(x)?(values.get(x) || 0)/totals.get(x):0):values.get(x)??null,
        category:v.kind==='histogram'?undefined:x}))
  }));
  return option;
}
