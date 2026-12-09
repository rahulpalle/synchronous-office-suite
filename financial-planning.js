// Illustrative management accounts, in USD thousands. All projections reference editable assumptions.
const planningMonths = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const planningCases = ['Base','Downside','Upside'];
const planningColors = ['#65D6BF','#8EA8FF','#F2B87B'];

const planningCellStyle = {font:'Arial',size:10,fill:'#000000',color:'#E6E6E6',border:'grid'};

function planningWorkbook() {
  const statements = ['Month','Subscriptions','Services','Subscription cost','Service cost','Payroll','Other opex','Capex','Working capital use','Revenue plan','EBITDA plan','Revenue','Gross profit','EBITDA','Cash generation','Closing cash','EBITDA margin','Revenue variance','EBITDA variance'];
  const drivers = [
    ['Driver','Base','Downside','Upside','Basis'],
    ['Subscription growth',.18,.07,.25,'Year-over-year growth in each month'],
    ['Services growth',.06,-.08,.14,'Year-over-year growth in each month'],
    ['Subscription gross margin',.78,.74,.80,'Gross profit / subscription revenue'],
    ['Services gross margin',.43,.36,.47,'Gross profit / services revenue'],
    ['Payroll growth',.12,.12,.15,'Year-over-year growth in each month'],
    ['Other opex growth',.07,.09,.08,'Year-over-year growth in each month'],
    ['Capex / sales',.065,.075,.07,'Monthly investment as a share of revenue'],
    ['Working capital use / sales',.025,.045,.03,'Net cash absorbed each month'],
    ['Opening cash FY26',1900,'','','USD thousands before January FY26'],
    ['Minimum cash reserve',2200,'','','Shared monthly liquidity threshold, USD thousands']
  ];
  const actual = [statements], forecast = [statements], plan = [statements];
  const inputRows = [
    [570,221,139,129,336,101,49,20,800,85],[579,205,141,123,340,103,54,19,800,85],
    [594,244,145,139,345,105,62,25,830,95],[610,231,145,132,350,105,56,22,840,100],
    [624,247,148,138,355,107,69,25,862,108],[643,279,154,158,360,109,78,32,900,120],
    [655,243,156,142,369,110,62,26,900,120],[669,231,159,137,373,111,56,25,910,120],
    [690,292,164,164,380,114,85,34,962,139],[706,271,167,154,384,115,72,30,966,140],
    [728,284,172,160,390,116,76,31,996,148],[752,318,177,176,395,119,91,37,1030,155]
  ];
  function results(r, opening) {
    return ['=B'+r+'+C'+r,'=L'+r+'-D'+r+'-E'+r,'=M'+r+'-F'+r+'-G'+r,'=N'+r+'-H'+r+'-I'+r,
      '='+opening+'+O'+r,'=IFERROR(N'+r+'/L'+r+',0)','=L'+r+'-J'+r,'=N'+r+'-K'+r];
  }
  inputRows.forEach((input,i)=>{
    const r=i+2;
    actual.push([planningMonths[i],...input,...results(r,i?'P'+(r-1):'Drivers!B10')]);
    // The approved budget stays fixed when the rolling-forecast drivers change.
    const refs=['B'+r+'*1.15','C'+r+'*1.09'];
    plan.push([planningMonths[i],...refs.map(ref=>'=Actuals!'+ref),'=B'+r+'*0.23','=C'+r+'*0.58',
      '=Actuals!F'+r+'*1.10','=Actuals!G'+r+'*1.06','=L'+r+'*0.06','=L'+r+'*0.025','=L'+r,'=N'+r,
      ...results(r,i?'P'+(r-1):'Actuals!P13')]);
  });
  planningCases.forEach((_,s)=>planningMonths.forEach((month,i)=>{
    const r=forecast.length+1, a=i+2, d=columnName(s+1);
    forecast.push([month,'=Actuals!B'+a+'*(1+Drivers!'+d+'2)','=Actuals!C'+a+'*(1+Drivers!'+d+'3)',
      '=B'+r+'*(1-Drivers!'+d+'4)','=C'+r+'*(1-Drivers!'+d+'5)','=Actuals!F'+a+'*(1+Drivers!'+d+'6)',
      '=Actuals!G'+a+'*(1+Drivers!'+d+'7)','=L'+r+'*Drivers!'+d+'8','=L'+r+'*Drivers!'+d+'9',
      '=Budget!L'+a,'=Budget!N'+a,...results(r,i?'P'+(r-1):'Actuals!P13')]);
  }));
  const cases=[['Period / case','Revenue','Gross profit','EBITDA','Margin','Capex','Working capital','Cash generation','Ending cash','Lowest cash','Reserve cushion']];
  const blocks=[['FY26 actual','Actuals',2],['FY27 budget','Budget',2],...planningCases.map((v,i)=>[v,'Forecast',2+i*12])];
  for(const [name,tab,start] of blocks){
    const r=cases.length+1, last=start+11;
    const sum = col => '=SUM('+tab+'!'+col+start+':'+col+last+')';
    cases.push([name,sum('L'),sum('M'),sum('N'),'=IFERROR(D'+r+'/B'+r+',0)',sum('H'),sum('I'),sum('O'),
      '='+tab+'!P'+last,'=MIN('+tab+'!P'+start+':P'+last+')','=J'+r+'-Drivers!B11']);
  }
  const quarterly=[['Period','FY26 revenue','Budget revenue','Base revenue','Budget EBITDA','Base EBITDA','Downside EBITDA','Base closing cash','Downside cash','Cash floor']];
  for(let i=0;i<4;i++){
    const start=i*3+2,end=start+2;
    const sum=(tab,c,shift=0)=>'=SUM('+tab+'!'+c+(start+shift)+':'+c+(end+shift)+')';
    quarterly.push(['Q'+(i+1),sum('Actuals','L'),sum('Budget','L'),sum('Forecast','L'),sum('Budget','N'),sum('Forecast','N'),sum('Forecast','N',12),
      '=Forecast!P'+end,'=Forecast!P'+(end+12),'=Drivers!B11']);
  }
  const dataset=[['Month','Quarter','Case','Subscriptions','Services','Revenue','Gross profit','EBITDA','Capex','Working capital','Cash generation','Closing cash','Budget revenue','Budget EBITDA','Revenue variance','EBITDA variance','Reserve','Headroom','Payroll','Other opex']];
  for(const [name,tab,start] of blocks.filter(b=>b[0]!=='FY27 budget')){
    for(let i=0;i<12;i++){
      const row=start+i, pointer=c=>'='+tab+'!'+c+row;
      dataset.push([planningMonths[i],'Q'+(Math.floor(i/3)+1),name,...['B','C','L','M','N','H','I','O','P','J','K','R','S'].map(pointer),
        '=Drivers!B11','='+tab+'!P'+row+'-Drivers!B11',pointer('F'),pointer('G')]);
    }
  }
  const dash=[['NORTHLINE SYSTEMS','FY2027 OPERATING PLAN'],['Management dashboard','USD thousands, except margin. Illustrative data.'],[],
    ['Metric','FY26 actual','FY27 budget','FY27 base','vs budget','Downside','Upside']];
  for(const [label,col] of [['Revenue','B'],['Gross profit','C'],['EBITDA','D'],['EBITDA margin','E'],['Capital expenditure','F'],['Cash generation¹','H'],['Year-end cash','I'],['Minimum cash cushion','K']]){
    const row=dash.length+1;
    dash.push([label,...[2,3,4].map(r=>'=Cases!'+col+r),'=D'+row+'-C'+row,'=Cases!'+col+'5','=Cases!'+col+'6']);
  }
  dash.push([],['¹ EBITDA less capex and working capital. Excludes interest, taxes, financing and distributions.']);
  const checks=[['Reconciliation / USD thousands','FY26 actual','FY27 budget','Base','Downside','Upside'],
    ['Revenue less streams'],['Profit bridge residual'],['Closing cash less cash roll-forward'],['Annual less quarterly base sales']];
  blocks.forEach(([,tab,start],i)=>{
    const r=i+2, last=start+11, agg=c=>'SUM('+tab+'!'+c+start+':'+c+last+')';
    checks[1].push('=Cases!B'+r+'-'+agg('B')+'-'+agg('C'));
    checks[2].push('=Cases!D'+r+'-Cases!C'+r+'+'+agg('F')+'+'+agg('G'));
    checks[3].push('=Cases!I'+r+'-'+(i?'Actuals!P13':'Drivers!B10')+'-Cases!H'+r);
    checks[4].push(i===2?'=Cases!B4-SUM(Quarterly!D2:D5)':'');
  });
  const guide=[['MODEL GUIDE','Northline Systems | illustrative operating plan'],
    ['Scope','FY26 monthly actuals and FY27 budget, forecast and scenarios. All amounts in USD thousands.'],
    ['Update inputs','Edit FY26 posted amounts on Actuals and growth, margin or cash assumptions on Drivers.'],
    ['Budget','Approved FY27 assumptions are fixed in Budget. Forecast cases have independent drivers.'],
    ['Cash definition','Beginning cash + EBITDA less capex and working-capital investment. This is a management cash proxy.'],
    ['Liquidity threshold','Compare the lowest monthly cash with the reserve on Drivers, not just December cash.'],
    ['Control checks','Reconciliations should be zero within rounding. Checks are stated in USD thousands.'],
    ['Report','Refresh the Performance dashboard after saving the workbook. Sales, profitability and cash use the ReportData tab.'],
    ['Board review','The board deck is a dated snapshot. Its charts and their source data can be edited in Slides.']];
  function sheet(name,rows,widths,formats={}){
    const styles={};
    rows.forEach((row,r)=>row.forEach((v,c)=>{
      const highlight=r===0 || name==='Dashboard' && r===3;
      const input=name==='Drivers' && c>0 && c<4 && typeof v==='number' || name==='Actuals' && c>0 && c<=10;
      styles[columnName(c)+(r+1)]={font:'Arial',size:highlight?11:10,bold:highlight || c===0,border:'grid',fill:highlight?'#262626':r%2?'#121212':'#191919',
        color:highlight?'#FFFFFF':input?'#6DDECA':'#E6E6E6',format:typeof v==='number'||String(v).startsWith('=')?'Integer':'General',...formats[r+1]?.[c]};
    }));
    return {name,rows,widths,styles,hideGridlines:false,freezeRows:name==='Dashboard'?0:1,rowHeights:{0:22}};
  }
  const summary=sheet('Dashboard',dash,[36,20,21,21,18,18,18]);
  summary.rowHeights=[30,21,9,24,...Array(8).fill(20),8,18];
  summary.styles.A1.size=15;
  summary.styles.B1.size=13;
  for(const c of 'BCDEFG')summary.styles[c+'8'].format='Percentage';
  summary.charts=[
    {title:'Quarterly revenue | USD thousands',kind:'column',columns:[0,1,2,3],source:'Quarterly',anchor:[0,16,472,244],colors:planningColors,format:'Integer'},
    {title:'Quarter-end liquidity | USD thousands',kind:'line',columns:[0,7,8,9],source:'Quarterly',anchor:[3,16,472,244],colors:planningColors,format:'Integer'}
  ];
  const assumptionSheet=sheet('Drivers',drivers,[33,16,16,16,61]);
  for(let r=2;r<=9;r++)for(const c of 'BCD')assumptionSheet.styles[c+r].format='Percentage';
  const caseSheet=sheet('Cases',cases,[23,...Array(10).fill(20)]);
  for(let r=2;r<=6;r++)caseSheet.styles['E'+r].format='Percentage';
  const monthly=[['Actuals',actual],['Budget',plan],['Forecast',forecast]].map(([name,rows])=>{
    const tab=sheet(name,rows,[15,...statements.slice(1).map(s=>Math.max(16,s.length+3)),...(name==='Forecast'?[15]:[])]);
    if(name==='Forecast'){
      // Keep the input arrays independent. All three statement tabs use the common heading list.
      tab.rows=rows.map((row,r)=>[...row,r?planningCases[Math.floor((r-1)/12)]:'Case']);
    }
    for(let r=2;r<=rows.length;r++)tab.styles['Q'+r].format='Percentage';
    return tab;
  });
  return {defaultCellStyle:{...planningCellStyle},worksheets:[summary,assumptionSheet,...monthly,caseSheet,sheet('Quarterly',quarterly,[17,...Array(9).fill(21)]),
    sheet('ReportData',dataset,dataset[0].map(s=>Math.max(14,s.length+3))),sheet('Checks',checks,[45,...Array(5).fill(20)]),sheet('Guide',guide,[29,110])]};
}

function planningReport(sheet, matrix) {
  const report=Object.assign(newChartReport(),chartDataset(matrix),{
    source:{name:sheet.name,sheetId:sheet.id,tab:'ReportData',stamp:String(sheet.updated)},
    defaultPalette:'Ocean',refreshSeconds:30
  });
  const margin={id:crypto.randomUUID(),name:'EBITDA margin',operation:'Ratio of sums',left:'EBITDA',right:'Revenue'};
  const gross={id:crypto.randomUUID(),name:'Gross margin',operation:'Ratio of sums',left:'Gross profit',right:'Revenue'};
  report.measures=[margin,gross];
  function visual(kind,title,x,y,options={}) {
    return {...newReportVisual(report,kind),kind,title,x,y,format:'Integer',...options};
  }
  function section(name,plots,filters=[]) {
    return {...newChartPage(name),filters,visuals:plots};
  }
  const base=[{field:'Case',op:'Equals',value:'Base'}];
  report.pages=[
    section('Executive dashboard',[
      visual('combo','Revenue vs approved budget · $000','Quarter','Revenue',{secondary:'Budget revenue',appearance:{sharedValueAxis:true}}),
      visual('column','EBITDA above budget · $000','Quarter','EBITDA variance'),
      visual('kpi','Full-year revenue · $000','','Revenue'),
      visual('kpi','Full-year EBITDA margin','','EBITDA',{measure:margin.id,format:'Percent'})
    ],base),
    section('Operating drivers',[
      visual('combo','Subscriptions and services · $000','Month','Subscriptions',{secondary:'Services',appearance:{sharedValueAxis:true}}),
      visual('line','Gross margin by month','Month','Gross profit',{measure:gross.id,format:'Percent'}),
      visual('bar','Payroll by quarter · $000','Quarter','Payroll'),
      visual('column','Other operating expenses · $000','Quarter','Other opex')
    ],base),
    section('Liquidity',[
      visual('line','Monthly closing cash · $000','Month','Closing cash',{series:'Case'}),
      visual('bar','Lowest reserve cushion · $000','Case','Headroom',{aggregate:'Min'}),
      visual('column','Quarterly cash generation · $000','Quarter','Cash generation',{series:'Case'}),
      visual('table','Working capital absorbed · $000','Quarter','Working capital',{series:'Case'})
    ],[{field:'Case',op:'Does not equal',value:'FY26 actual'}]),
    section('Scenario comparison',[
      visual('bar','Annual revenue · $000','Case','Revenue'),
      visual('bar','Annual EBITDA · $000','Case','EBITDA'),
      visual('line','Quarterly EBITDA margin','Quarter','EBITDA',{series:'Case',measure:margin.id,format:'Percent'}),
      visual('table','Quarterly revenue · $000','Quarter','Revenue',{series:'Case'})
    ])
  ];
  return report;
}

function planningDeck(read) {
  const cases=read('Cases'), quarters=read('Quarterly'), drivers=read('Drivers');
  const forecast=read('Forecast');
  if(!cases || !quarters || !drivers || !forecast || cases[0]?.[1]!=='Revenue' || quarters[0]?.[3]!=='Base revenue')
    throw Error('The board review needs the Cases, Quarterly, Drivers and Forecast tables from this model.');
  const getCase=n=>cases.find(r=>r[0]===n);
  const [actual,budget,base,down,up]=['FY26 actual','FY27 budget',...planningCases].map(getCase);
  if(![actual,budget,base,down,up].every(r=>r?.length>=11 && r.slice(1,11).every(v=>v!=='' && Number.isFinite(Number(v)))) ||
      quarters.length<5 || drivers.length<11)throw Error('Check the model for missing rows or formula errors before creating a snapshot.');
  const millions=n=>'$'+(Number(n)/1000).toFixed(2)+'m';
  const thousands=n=>'$'+Math.abs(Number(n)).toLocaleString('en-US',{maximumFractionDigits:0})+'k';
  const pct=n=>(Number(n)*100).toFixed(1)+'%';
  const threshold=Number(drivers[10][1]);
  const breach=forecast.slice(1).find(r=>r[19]==='Downside' && Number(r[15])<threshold);
  const gap=Number(base[3])-Number(budget[3]);
  const totalSub=forecast.slice(1).filter(r=>r[19]==='Base').reduce((a,r)=>a+Number(r[1]),0);
  const slides=[];
  const white='F4F4F4',muted='B6B6B6',mint='73DBC4',gold='F1B777',panel='171717';
  const text=(value,x,y,w,h,size,opts={})=>({kind:'text',text:String(value),x,y,w,h,size,color:white,...opts});
  const rect=(x,y,w,h,fill)=>({kind:'rect',x,y,w,h,fill});
  const rule=(x,y,w)=>rect(x,y,w,1,'383838');
  function page(section,title,description=''){
    const objects=[text('NORTHLINE SYSTEMS    /    FINANCE',40,23,420,16,11,{bold:true,color:mint}),
      text(section.toUpperCase(),682,23,235,16,11,{color:muted}),rule(40,49,880),
      text(title,40,66,881,68,33,{bold:true}),rule(40,496,880),
      text('FY2027 OPERATING PLAN     /     ILLUSTRATIVE MANAGEMENT CASE',40,509,660,15,9,{color:muted}),
      text(String(slides.length+1).padStart(2,'0'),892,508,30,15,10,{color:mint})];
    const slide=[title,description,'standard','',{background:'000000',composition:objects}];
    slides.push(slide);return objects;
  }
  function metric(o,x,y,w,label,value,note){
    o.push(rect(x,y,w,116,panel),rect(x,y,3,116,mint),text(label,x+14,y+10,w-25,21,13,{color:muted}),
      text(value,x+14,y+35,w-25,41,30,{bold:true}),text(note,x+14,y+82,w-24,27,12,{color:muted}));
  }
  function sectionText(o,x,y,w,heading,description){
    o.push(text(heading,x,y,w,25,17,{bold:true,color:mint}),text(description,x,y+31,w,93,16,{color:white}));
  }
  function plot(o,title,kind,matrix){
    o.push({kind:'chart',name:title,x:40,y:145,w:559,h:324,chart:{title,kind,matrix,colors:planningColors,format:'Integer'}});
  }
  const qMatrix=columns=>quarters.slice(0,5).map((r,i)=>columns.map((c,j)=>i && j?Number(r[c]):r[c]));
  function table(o,headers,rows,widths,y=156,rowHeight=45){
    o.push({kind:'table',name:headers[0],matrix:[headers,...rows],widths,rowHeight,x:40,y,w:880,h:32+rows.length*rowHeight});
  }
  let o=page('Board review','FY2027 operating plan');
  o.push(text('Growth, margin and the cash reserve',40,152,875,65,38,{bold:true}),
    text('A decision on the operating budget and the conditions for releasing capital.',40,231,810,61,21,{color:muted}));
  metric(o,40,342,273,'Base revenue',millions(base[1]),'FY27 forecast');
  metric(o,340,342,273,'EBITDA margin',pct(base[4]),'Full-year weighted margin');
  metric(o,640,342,280,'Year-end liquidity',millions(base[8]),'Base-case cash balance');
  o=page('Decision','Approve the base plan with a cash trigger');
  sectionText(o,40,151,411,'Operating envelope','Authorize the '+millions(base[1])+' revenue plan and '+millions(base[3])+' EBITDA target. Review monthly against the approved budget.');
  sectionText(o,496,151,417,'Capital release','Stage '+thousands(base[5])+' of capex around delivery milestones. Reassess the next commitment if projected cash falls below '+millions(threshold)+'.');
  o.push(rule(40,300,880),text('Downside reserve position',40,330,370,25,15,{color:muted}),
    text(thousands(down[10])+(down[10]<0?' shortfall':' cushion'),40,364,420,58,33,{color:down[10]<0?gold:mint,bold:true}),
    text(breach?'The first projected breach is in '+breach[0]+'. Treasury should test the next 13 weeks before each release.':'Each downside month clears the reserve. Continue monitoring working capital before each release.',490,339,423,105,18));
  o=page('Prior-year close','FY26 established the operating baseline');
  metric(o,40,150,273,'Revenue',millions(actual[1]),'Fiscal 2026 actual');
  metric(o,340,150,273,'EBITDA',millions(actual[3]),pct(actual[4])+' margin');
  metric(o,640,150,280,'Cash generation',thousands(actual[7]),'Before financing and tax');
  sectionText(o,40,309,412,'Conversion','The business reinvested '+thousands(actual[5])+' in capex and absorbed '+thousands(actual[6])+' of working capital.');
  sectionText(o,499,309,413,'Starting liquidity','December closed at '+millions(actual[8])+'. All FY27 cases start from this same cash balance.');
  o=page('Revenue','Subscriptions carry the growth plan');
  plot(o,'Quarterly sales | USD thousands','column',qMatrix([0,1,2,3]));
  sectionText(o,627,157,282,'FY27 sales mix',pct(totalSub/base[1])+' of base revenue comes from subscriptions. Services account for the remainder.');
  sectionText(o,627,319,282,'Management readout','The full-year base forecast is '+pct(base[1]/actual[1]-1)+' above FY26. Compare bookings and delivery each month.');
  o=page('Profitability','Margin expansion depends on delivery costs');
  plot(o,'Quarterly EBITDA | USD thousands','column',qMatrix([0,4,5,6]));
  sectionText(o,627,157,282,'Budget variance','Base EBITDA is '+thousands(gap)+(gap<0?' below':' above')+' approved budget.');
  sectionText(o,627,319,282,'Unit economics','Base subscription gross margin is '+pct(drivers[3][1])+'. Services carry a '+pct(drivers[4][1])+' gross margin assumption.');
  o=page('Treasury','Test liquidity at every month-end');
  plot(o,'Quarter-end cash and reserve | USD thousands','line',qMatrix([0,7,8,9]));
  sectionText(o,627,157,282,'Base minimum','The lowest monthly base cash balance is '+millions(base[9])+', against a '+millions(threshold)+' reserve.');
  sectionText(o,627,319,282,'Downside trigger',breach?'Cash first falls below the reserve in '+breach[0]+'. Slower collections and fixed payroll pressure liquidity.':'All modeled months clear the reserve. Review the lowest month alongside year-end cash.');
  o=page('Capital allocation','What converts EBITDA into cash?');
  table(o,['FY27 base bridge','USD thousands','Interpretation'],[
    ['Opening cash',thousands(actual[8]),'December FY26 closing balance'],
    ['EBITDA','+ '+thousands(base[3]),'Operating earnings before D&A'],
    ['Capital investment','− '+thousands(base[5]),'Maintenance and growth capex'],
    ['Working capital','− '+thousands(base[6]),'Incremental cash absorbed'],
    ['Closing cash',thousands(base[8]),'Before interest, tax and financing']
  ],[277,204,399]);
  o=page('Sensitivities','Three cases quantify the range of outcomes');
  table(o,['FY27 case','Revenue','EBITDA','Margin','Lowest cash','vs reserve'],
    [down,base,up].map(r=>[r[0],millions(r[1]),millions(r[3]),pct(r[4]),millions(r[9]),(r[10]<0?'−':'+')+thousands(r[10])]),
    [156,143,137,126,161,157],162,51);
  o.push(text('Margin is annual EBITDA divided by annual sales. Reserve headroom uses the lowest monthly closing cash.',40,404,866,64,16,{color:muted}));
  o=page('Assumptions','The operating levers behind each case');
  table(o,['Driver','Downside','Base','Upside'],[1,2,3,4,5,7,8].map(i=>[drivers[i][0],pct(drivers[i][2]),pct(drivers[i][1]),pct(drivers[i][3])]),[400,160,160,160],144,40);
  o=page('Execution','Four decisions for the next operating review');
  table(o,['Owner','Action','Trigger or timing'],[
    ['FP&A','Reforecast subscriptions and services','At each monthly close'],
    ['Treasury','Update the 13-week cash view','Weekly and before capex release'],
    ['Operations','Sequence hiring and supplier spend','When demand tracks downside'],
    ['Finance committee','Release the next capital tranche','Only with reserve headroom']
  ],[190,365,325],159,55);
  o=page('Model basis','How to read and reproduce this review');
  sectionText(o,40,149,411,'Sources','The workbook contains monthly FY26 actuals, a fixed FY27 budget and three rolling forecast cases. Change the scenario drivers to test another plan.');
  sectionText(o,496,149,410,'Checks','Revenue, profit and cash reconcile on the Checks tab. Quarterly base sales must also tie to the annual figure.');
  sectionText(o,40,317,411,'Scope','All figures are illustrative. Sales and cash are in USD. Working capital is modeled as an investment, not a full balance sheet.');
  sectionText(o,496,317,410,'Refresh','The Charts report reads the saved workbook. Use Build board snapshot in the project to produce a new deck from the latest model.');
  const notes=[
    'The committee is reviewing the FY27 base operating plan. The prepared figures are illustrative. Keep the decision about operating targets separate from approval of individual capital commitments.',
    'Record the operating targets and the cash threshold as separate decisions. If the downside path develops, Treasury should bring the next release back to the committee.',
    'Actuals are monthly operating inputs. Validate the FY26 close before revising growth or margin assumptions because each forecast month uses the same month last year.',
    'Ask Sales to show renewed subscriptions and contracted services separately before revising the outlook.',
    'Use the EBITDA variance schedule to distinguish margin pressure from timing of fixed costs. Gross margin assumptions are specific to the two revenue streams.',
    'Quarter-end points summarize the trend. The minimum and reserve breach are calculated from all twelve monthly closes, so a month-end breach can precede a quarter-end breach.',
    'Reconcile the cash bridge from opening to closing. Management cash generation excludes interest, tax, financing and distributions. Treasury should overlay those items for funding decisions.',
    'Compare the annual P&L and lowest cash balance together. A profitable scenario can still require contingency funding.',
    'Downside retains base payroll growth and has weaker services revenue. Check whether committed staffing and supplier contracts can actually be flexed.',
    'Confirm one owner for each action and record the next review date. Escalate a reserve breach before committing discretionary spend.',
    'The workbook is the source of the forecast. Save changes, refresh Charts and create a dated board snapshot to preserve the previously circulated version.'
  ];
  slides.forEach((slide,i)=>{slide[4].speakerNotes=notes[i];});
  return slides;
}

function openFinancialPlan(target='project') {
  if (!closeEditor(()=>openFinancialPlan(target))) return;
  let project=files.find(f=>f.planningPack===1 && f.type==='Project' && !f.trash && !f.parent);
  if(!project){
    project={...create('Project','Northline Systems · FY2027 operating plan'),parent:null,planningPack:1};
    const child=(type,name,content,role)=>({...create(type,name,content),parent:project.id,planningRole:role,planningTheme:2});
    const workbook=child('Sheet','Operating model',planningWorkbook(),'workbook');
    const tabs=workbook.content.worksheets;
    const read=name=>evaluateSheet(tabs.find(s=>s.name===name).rows,tabs,name);
    const report=child('Chart','Performance dashboard',planningReport(workbook,read('ReportData')),'dashboard');
    const deck=child('Slide','Board presentation',planningDeck(read),'presentation');
    if(!save([...files,project,workbook,report,deck]))return;
  }
  const needsTheme=f=>f.parent===project.id && ['workbook','presentation'].includes(f.planningRole) && !f.officeBlob && !f.trash && f.planningTheme!==2;
  if(files.some(needsTheme)){
    // Only migrate the template's original colors. Saved Office binaries own their formatting.
    const fills={'#192E32':'#262626','#11181D':'#121212','#162025':'#191919'};
    const sceneColors={'11191C':'171717','344245':'383838','A9B9BD':'B6B6B6','F4F6F5':'F4F4F4'};
    const upgraded=files.map(file=>{
      if(!needsTheme(file))return file;
      const content=structuredClone(file.content);
      if(file.planningRole==='workbook'){
        content.defaultCellStyle={...planningCellStyle,...content.defaultCellStyle};
        for(const sheet of content.worksheets){
          sheet.hideGridlines=false;
          for(const style of Object.values(sheet.styles || {})){
            if(fills[style.fill]){style.fill=fills[style.fill];style.border??='grid';}
          }
        }
      }else for(const slide of content){
        const style=slide[4];
        if(style?.background==='080D0F')style.background='000000';
        for(const item of style?.composition || [])for(const key of ['fill','color'])if(sceneColors[item[key]])item[key]=sceneColors[item[key]];
      }
      return {...file,content,planningTheme:2};
    });
    if(!save(upgraded))return;
  }
  navigate('Home',project.id);
  if(target!=='project'){
    const file=files.find(f=>f.parent===project.id && f.planningRole===target && !f.trash);
    if(file)openWorkspaceFile(file);
  }
}

function planningProjectHome(project) {
  const section=element('section','','finance-project');
  section.append(element('h2','FY2027 operating plan'),element('p','Northline Systems · Illustrative financials in USD thousands'));
  const entries=element('div','','finance-files');
  const children=files.filter(f=>f.parent===project.id && !f.trash);
  for(const [role,description] of [['workbook','Actuals, budget, three forecast cases and reconciliations'],
    ['dashboard','Explore operating performance, scenarios and liquidity'],['presentation','Board review with editable charts and capital decisions']]){
    const file=children.find(f=>f.planningRole===role);
    if(!file)continue;
    const item=button('',()=>openWorkspaceFile(file));
    item.append(icon(file.type),element('strong',file.name),element('small',description));
    entries.append(item);
  }
  section.append(entries);
  const model=children.find(f=>f.planningRole==='workbook');
  if(model){
    const snapshot=button('Build board snapshot',async()=>{
      snapshot.disabled=true;
      try{
        const source=await chartWorkbook(model);
        const deck=planningDeck(source.read);
        if(!files.some(f=>f.id===model.id && f.updated===model.updated && !f.trash) ||
            !files.some(f=>f.id===project.id && !f.trash))throw Error('The source changed. Reopen the project and try again.');
        const stamp=new Date().toLocaleString(undefined,{dateStyle:'medium',timeStyle:'short'});
        const file={...create('Slide','Board snapshot · '+stamp,deck),parent:project.id};
        if(save([...files,file]))openWorkspaceFile(file);
      }catch(error){workspaceAlert(error.message);}finally{snapshot.disabled=false;}
    });
    section.append(button('Update with Scout',()=>{
      openAssistantThread(null,false,project);
      $('assistant-prompt').value='Update the board pack from the saved workbook.';
      $('assistant-prompt').focus();
    }),snapshot);
  }
  return section;
}
function openFinancialPlanLink(){
  const route=/^#financial-planning(?:\/(workbook|dashboard|presentation))?$/.exec(location.hash);
  if(!route)return;
  history.replaceState(null,'',location.pathname+location.search);
  openFinancialPlan(route[1] || 'project');
}
