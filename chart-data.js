// Reports persist their data snapshot alongside the field bindings so a saved report can reopen offline.
const chartKinds = {column:'Column',bar:'Bar',line:'Line',area:'Area',stack:'Stacked column',pie:'Donut',scatter:'Scatter',table:'Summary table',kpi:'KPI'};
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
function remapChartSource(report, ids) {return {...report,source:{...report.source,sheetId:ids.get(report.source.sheetId) || report.source.sheetId}};}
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
  return report?.version===1 && (!report.calculations || Array.isArray(report.calculations) && report.calculations.every(validCalculation)) && str(report.source?.name) && Array.isArray(report.columns) &&
    report.columns.every(str) && new Set(report.columns).size===report.columns.length &&
    Array.isArray(report.rows) && report.rows.length<=10000 && report.columns.length<=128 &&
    report.rows.every(row=>Array.isArray(row) && row.length===report.columns.length && row.every(str)) &&
    new Blob([JSON.stringify([report.columns,report.rows])]).size<=2*1024*1024 &&
    Array.isArray(report.pages) && report.pages.length>0 && report.pages.every(p=>p && str(p.id) && str(p.name) &&
      (!p.filters || Array.isArray(p.filters) && p.filters.every(validReportFilter)) && str(p.filterField) && (p.filterValue===null || str(p.filterValue)) && Array.isArray(p.visuals) && p.visuals.every(v=>v &&
        str(v.id) && str(v.title) && (!v.format || Object.hasOwn(reportFormats,v.format)) && (!v.drill || str(v.drill)) && Object.hasOwn(chartKinds,v.kind) && Object.hasOwn(chartPalettes,v.palette) && chartAggregates.includes(v.aggregate) &&
        [v.x,v.y,v.series].every(str)) && unique(p.visuals)) && unique(report.pages);
}
function chartDataset(matrix) {
  const data = matrix.filter(row=>row.some(c=>c!=null && String(c).trim()!==''));
  if (data.length<2) throw Error('Include a header row and at least one data row.');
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

async function chartWorkbook(file) {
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
  const xi=report.columns.indexOf(visual.x),yi=report.columns.indexOf(visual.y),si=report.columns.indexOf(visual.series);
  const buckets=new Map();
  for (const row of rows) {
    const x=visual.kind==='kpi' ? '' : row[xi] ?? '', series=row[si] ?? '';
    const key=JSON.stringify([x,visual.kind==='kpi'?'':series]);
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
  if (!points.length && visual.kind==='kpi' && ['Count','Distinct count'].includes(visual.aggregate)) points.push({x:'',series:'',value:0});
  if (visual.sort==='Category A–Z') points.sort((a,b)=>a.x.localeCompare(b.x,undefined,{numeric:true}));
  if (visual.sort==='Value descending' || visual.sort==='Value ascending') {
    const sums=new Map();
    for (const p of points) sums.set(p.x,(sums.get(p.x)||0)+(p.value||0));
    points.sort((a,b)=>(sums.get(a.x)-sums.get(b.x))*(visual.sort==='Value descending'?-1:1));
  }
  return points;
}
function chartTitle(v) {return v.title || ((v.aggregate==='Count' && !v.y ? 'Row count' : v.aggregate+' of '+v.y)+(v.x && v.kind!=='kpi'?' by '+v.x:''));}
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
  if(data.rows.every(row=>row.at(-1)===''))throw Error(date?'Choose an ISO date field such as 2026-12-03.':'These fields produce no numeric results.');
  data.columns=[...data.columns,calc.name];
  if(new Blob([JSON.stringify([data.columns,data.rows])]).size>2*1024*1024)throw Error('This calculated field exceeds the 2 MB report data limit.');
}
