// Translate a financial project brief into one shared model. Monetary values use USD thousands.
function scoutFinanceIntent(prompt) {
  return /^\s*(?:(?:scout|please|can you|could you|would you)[,\s]+)*(?:build|create|generate|make|assemble)\b/i.test(prompt) &&
    /\bproject\b/i.test(prompt) && /\b(?:financial|finance|operating)\s+(?:planning|model|plan)\b/i.test(prompt) &&
    /\bdashboards?\b/i.test(prompt) && /\b(?:decks?|presentations?|slides)\b/i.test(prompt);
}

function scoutFinanceBrief(prompt) {
  const name=(prompt.match(/\b(?:named|called|titled)\s+["“]([^"”\n]+)["”]/i) ||
    prompt.match(/\b(?:named|called|titled)\s+([^.\n]{1,100})/i))?.[1]?.trim();
  if(!name || name.length>120)throw Error('Give the new financial project a name in quotation marks.');
  const money=String.raw`\$\s*([\d,]+(?:\.\d+)?)\s*(million|thousand|[mk])?\b`;
  const amount=m=>Number(m[1].replaceAll(',',''))*({m:1000,million:1000,k:1,thousand:1}[m[2]?.toLowerCase()] ?? .001);
  const quarters=prompt.match(/\bquarterly (?:sales|revenue)\s*(?:of|is|are|=|:)?\s*((?:\$\s*[\d,.]+\s*(?:million|thousand|[mk])?(?:\s*,?\s*(?:and\s+)?)){4})/i);
  const revenue=Array.from((quarters?.[1] || '').matchAll(new RegExp(money,'gi')),amount);
  function value(before,after) {
    const match=prompt.match(new RegExp('(?:'+before+')\\s*(?:of|is|=|:)?\\s*'+money,'i')) ||
      prompt.match(new RegExp(money+'\\s+(?:'+after+')','i'));
    return match?amount(match):NaN;
  }
  const opening=value('opening (?:FY\\d{2,4} )?cash','opening cash');
  const floor=value('(?:minimum )?cash (?:reserve|floor)','(?:minimum )?cash (?:reserve|floor)');
  const capital=value('(?:proposed )?(?:expansion|investment)(?: budget)?','(?:proposed )?(?:expansion|investment)');
  if(revenue.length!==4 || ![...revenue,opening,floor,capital].every(n=>Number.isFinite(n)&&n>=0) || revenue.some(n=>n===0))
    throw Error('Include four quarterly revenue amounts, opening cash, a minimum cash reserve and a proposed investment in dollars (for example $750k).');
  const yearMatch=prompt.match(/opening FY(\d{2,4}) cash/i) || name.match(/FY(\d{2,4})/i);
  const year=yearMatch?Number(yearMatch[1])+(yearMatch[1].length===2?2000:0):new Date().getFullYear()+1;
  const counts={one:1,two:2,three:3,four:4,five:5,six:6,seven:7,eight:8,nine:9,ten:10,eleven:11,twelve:12};
  function count(unit,noun,fallback,max) {
    const match=prompt.match(new RegExp('\\b(\\d+|'+Object.keys(counts).join('|')+')[ -]'+unit+'\\s+(?:'+noun+')','i'));
    const n=match?counts[match[1].toLowerCase()]??Number(match[1]):fallback;
    if(n<1 || n>max)throw Error('This workflow supports up to '+max+' '+unit+'s for the '+noun.split('|')[0]+'.');
    return n;
  }
  return {name,year,revenue,opening,floor,capital,board:count('slide','board',12,12),treasury:count('slide','treasury',8,8),
    memo:count('page','investment',4,4),playbook:count('page','close',3,3),drawing:count('page','editable drawing|drawing',3,3),regions:count('region','logistics|business|company|operator',3,6)};
}

function scoutFinanceModel(p) {
  const fy='FY'+String(p.year).slice(-2),prior='FY'+String(p.year-1).slice(-2);
  const regions=['Atlantic','Central','Pacific','Northern','Southern','Mountain'].slice(0,p.regions);
  const weights=[.45,.33,.22,.18,.12,.08].slice(0,p.regions),weight=weights.reduce((a,b)=>a+b,0);
  const base=[['Quarter',prior+' revenue'],...p.revenue.map((v,i)=>['Q'+(i+1),v])];
  const drivers=[['Editable assumption','Base','Downside','Upside','Source / unit'],
    ['Demand growth',.08,-.055,.15,'Illustrative forecast assumption'],
    ['Contribution margin',.34,.28,.38,'After variable delivery costs'],
    ['Quarterly fixed cost',Math.round(p.revenue[0]*.25),Math.round(p.revenue[0]*.26),Math.round(p.revenue[0]*.25),'Illustrative fixed operating cost, $000'],
    ['Working capital / sales',.055,.095,.04,'Quarterly investment in working capital'],
    ['Opening cash',p.opening,p.opening,p.opening,'Provided in brief, $000'],
    ['Cash reserve',p.floor,p.floor,p.floor,'Provided in brief, $000'],
    ['Capital envelope',p.capital,p.capital,p.capital,'Provided in brief, $000'],
    ['First-quarter tranche',.55,.55,.55,'55% in Q1, 25% in Q2, 15% in Q3, balance in Q4'],
    ['','Regional share','Variable cost rate','','Illustrative allocations; shares sum to 100%'],
    ...regions.map((region,i)=>[region,weights[i]/weight,[.61,.67,.75,.63,.69,.66][i]])];
  const ledger=[['Quarter','Region','Revenue','Delivery cost','Contribution']];
  for(let q=0;q<4;q++)regions.forEach((region,i)=>{
    const r=ledger.length+1;
    ledger.push(['Q'+(q+1),region,'=Actuals!B'+(q+2)+'*Drivers!B'+(11+i),'=C'+r+'*Drivers!C'+(11+i),'=C'+r+'-D'+r]);
  });
  const forecast=[['Case','Quarter','Revenue','Contribution','Fixed cost','Operating profit','Capex','WC use','Net cash','Closing cash','Reserve','Headroom','Opening cash']];
  for(const [s,scenario] of ['Base','Downside','Upside'].entries())for(let q=0;q<4;q++){
    const c=columnName(s+1),r=forecast.length+1,driver=n=>'Drivers!'+c+n;
    forecast.push([scenario,'Q'+(q+1),'=Actuals!B'+(q+2)+'*(1+'+driver(2)+')','=C'+r+'*'+driver(3),'='+driver(4),'=D'+r+'-E'+r,
      '='+driver(8)+'*'+[driver(9),'0.25','0.15','(0.60-'+driver(9)+')'][q],'=C'+r+'*'+driver(5),'=F'+r+'-G'+r+'-H'+r,
      '=M'+r+'+I'+r,'='+driver(7),'=J'+r+'-K'+r,q?'=J'+(r-1):'='+driver(6)]);
  }
  const cases=[['Scenario','Revenue','Operating profit','Capex','WC use','Net cash','Year-end cash','Lowest cash','Reserve buffer']];
  ['Base','Downside','Upside'].forEach((s,i)=>{
    const a=2+i*4,z=a+3,sum=c=>'=SUM(Forecast!'+c+a+':'+c+z+')';
    cases.push([s,...['C','F','G','H','I'].map(sum),'=Forecast!J'+z,'=MIN(Forecast!J'+a+':J'+z+')','=H'+(i+2)+'-Drivers!'+columnName(i+1)+'7']);
  });
  const summary=[['Investment review',fy+' expansion','USD thousands'],['Decision metric','Base','Downside','Upside'],
    ...['Revenue','Operating profit','Investment','Cash after investment','Year-end liquidity','Lowest quarterly cash','Cushion above reserve'].map((label,i)=>
      [label,...[2,3,4].map(r=>'=Cases!'+['B','C','D','F','G','H','I'][i]+r)]),
    [],['Basis','Revenue, opening cash, reserve and expansion budget from brief. Other drivers illustrative.']];
  const sensitivity=[['Year-end cash / $000','Growth →'],['Margin ↓',-.10,-.05,0,.05,.10,.15],
    ...[.26,.30,.34,.38,.42].map((m,i)=>[m,...'BCDEFG'.split('').map(c=>'=Drivers!B6+SUM(Actuals!B2:B5)*(1+'+c+'2)*(A'+(i+3)+'-Drivers!B5)-4*Drivers!B4-Drivers!B8')])];
  const checks=[['Reconciliation','Residual ($000)','Tolerance','Exception (0 = pass)'],
    ['Regional ledger to actuals','=SUM(Ledger!C2:C'+ledger.length+')-SUM(Actuals!B2:B5)'],
    ['Gross contribution bridge','=SUM(Ledger!E2:E'+ledger.length+')-SUM(Ledger!C2:C'+ledger.length+')+SUM(Ledger!D2:D'+ledger.length+')'],
    ...[2,3,4].flatMap((r,i)=>[[cases[r-1][0]+' cash roll-forward','=Cases!G'+r+'-Drivers!'+columnName(i+1)+'6-Cases!F'+r],
      [cases[r-1][0]+' capital allocated','=Cases!D'+r+'-Drivers!'+columnName(i+1)+'8']])];
  for(let i=1;i<checks.length;i++)checks[i].push(.00001,'=MAX(0,B'+(i+1)+'-C'+(i+1)+',-B'+(i+1)+'-C'+(i+1)+')');
  function sheet(name,rows,widths,percentage=()=>false) {
    const styles={};
    rows.forEach((row,i)=>row.forEach((v,j)=>{
      const head=i===0 || name==='Summary'&&i===1;
      styles[columnName(j)+(i+1)]={...planningCellStyle,bold:head||!j,fill:head?'#292929':'#101010',color:head?'#FFFFFF':typeof v==='number'?'#79D9C6':'#E9E9E9',
        format:percentage(i,j)?'Percentage':typeof v==='number'||String(v).startsWith('=')?'Number':'General'};
    }));
    return {name,rows,widths,styles,hideGridlines:false,freezeRows:1,rowHeights:{0:24}};
  }
  const pivot=[['Quarter','Sum of Revenue','Sum of Contribution'],...p.revenue.map((v,q)=>['Q'+(q+1),v,
    regions.reduce((a,_,i)=>a+v*weights[i]/weight*(1-drivers[10+i][2]),0)])];
  const pt=sheet('Regional Pivot',pivot,[24,24,26]);
  pt.pivot={name:'RegionalPerformance',source:'Ledger',group:0,values:[2,4]};
  pt.charts=['column','line'].map((kind,i)=>({title:i?'Quarterly contribution ($000)':'Quarterly sales ($000)',kind,source:pt.name,
    columns:[0,i?2:1],anchor:[4,2+i*14,480,245],colors:planningColors,format:'Integer'}));
  const sheets=[sheet('Summary',summary,[32,26,23,20]),sheet('Actuals',base,[20,22]),sheet('Drivers',drivers,[31,19,19,19,73],(i,j)=>j>0&&j<4&&([1,2,4,8].includes(i)||i>=10)),
    sheet('Ledger',ledger,[18,23,21,23,23]),sheet('Forecast',forecast,[20,17,...Array(11).fill(20)]),sheet('Cases',cases,[20,...Array(8).fill(23)]),
    sheet('Sensitivity',sensitivity,[25,...Array(6).fill(18)],(i,j)=>i===1&&j>0 || i>=2&&!j),sheet('Controls',checks,[36,22,18,18]),pt];
  const read=name=>{const s=sheets.find(s=>s.name===name);return evaluateSheet(s.rows,sheets,name);};
  sheets[0].charts=[{title:'Cash at the low point vs year end ($000)',kind:'column',source:'Cases',columns:[0,7,6],anchor:[0,13,670,276],colors:planningColors,format:'Integer'}];
  if(!read('Controls').slice(1).every(r=>r[3]!==''&&Number(r[3])===0))throw Error('The model reconciliation failed before saving.');
  return {workbook:{worksheets:sheets,defaultCellStyle:planningCellStyle},read,fy,prior};
}

function scoutFinanceReport(model,read,liquidity) {
  const tab=liquidity?'Forecast':'Ledger';
  const r={...newChartReport(),...chartDataset(read(tab)),source:{name:model.name,sheetId:model.id,tab,stamp:String(model.updated)},defaultPalette:'Ocean',refreshSeconds:60};
  function page(name,plots){
    return {...newChartPage(name),visuals:plots.map(([kind,title,x,y,options])=>({...newReportVisual(r,kind),kind,title,x,y,format:'Integer',...options}))};
  }
  r.pages=liquidity?[
    page('Reserve monitor',[
      ['line','Closing cash by quarter ($000)','Quarter','Closing cash',{series:'Case'}],
      ['bar','Lowest cushion above reserve ($000)','Case','Headroom',{aggregate:'Min'}],
      ['column','Funding pressure by quarter ($000)','Quarter','Net cash',{series:'Case'}],
      ['table','Minimum cash by scenario ($000)','Case','Closing cash',{aggregate:'Min'}]]),
    page('Cash drivers',[
      ['bar','Operating profit available to fund expansion','Case','Operating profit'],
      ['stack','Working capital investment by quarter','Quarter','WC use',{series:'Case'}],
      ['column','Capital commitments by quarter','Quarter','Capex',{series:'Case'}],
      ['line','Demand trajectory by scenario','Quarter','Revenue',{series:'Case'}]])]:
    [page('Network performance',[
      ['stack','Regional sales by quarter ($000)','Quarter','Revenue',{series:'Region'}],
      ['bar','Regional contribution ($000)','Region','Contribution'],
      ['kpi','Annual network revenue ($000)','','Revenue'],
      ['line','Quarterly delivery cost ($000)','Quarter','Delivery cost',{series:'Region'}]]),
    page('Regional economics',[
      ['column','Revenue concentration by region','Region','Revenue'],
      ['line','Contribution by quarter and region','Quarter','Contribution',{series:'Region'}],
      ['bar','Annual delivery cost by region','Region','Delivery cost'],
      ['table','Regional contribution detail','Region','Contribution',{series:'Quarter'}]])];
  if(!validChartReport(r))throw Error('The generated report has an invalid field binding.');
  return r;
}

function scoutFinanceStory(p,model) {
  const {read,fy,prior}=model,cases=read('Cases').slice(1).map(r=>r.map((v,i)=>i?Number(v):v));
  const [base,down,up]=cases,forecast=read('Forecast').slice(1).map(r=>r.map((v,i)=>i>1?Number(v):v));
  const ledger=read('Ledger').slice(1),regions=[...new Set(ledger.map(r=>r[1]))];
  const money=n=>(n<0?'−':'')+'$'+Math.abs(n).toLocaleString('en-US',{maximumFractionDigits:1})+'k';
  const pct=n=>(100*n).toFixed(1)+'%';
  const total=p.revenue.reduce((a,b)=>a+b,0);
  const regionRows=regions.map(region=>[region,...[2,3,4].map(c=>ledger.filter(r=>r[1]===region).reduce((v,row)=>v+Number(row[c]),0))]);
  const projection=(col,includeFloor=false)=>[['Quarter',...cases.map(r=>r[0]),...(includeFloor?['Reserve']:[])],
    ...p.revenue.map((v,i)=>['Q'+(i+1),...cases.map((_,s)=>forecast[4*s+i][col]),...(includeFloor?[p.floor]:[])])];
  const formatTable=matrix=>[matrix[0],...matrix.slice(1).map(row=>row.map((v,i)=>i&&typeof v==='number'?money(v):v))];
  const low=forecast.slice(0,4).reduce((a,b)=>b[9]<a[9]?b:a),short=Math.max(0,p.floor-low[9]);
  const hold=Math.min(p.capital,Math.ceil(short)),gap=Math.max(0,-down[8]);
  const decision=base[6]<p.floor?'Secure funding before authorizing the expansion':hold?'Stage the expansion before releasing the full budget':'Authorize the base plan with a reserve test';
  const action=base[6]<p.floor?'Rephasing alone cannot restore the year-end reserve. Reduce the envelope or secure committed financing.':
    hold?'Move at least '+money(hold)+' of early disbursements until after '+low[1]+'. Require a fresh cash test before release.':'Test the reserve before contracting each tranche.';
  const projectionRows=[['Quarter','Opening','Earnings','Investment','WC use','Closing'],...forecast.slice(0,4).map(r=>[r[1],r[12],r[5],r[6],r[7],r[9]])];
  const compare=[['Case','Revenue','Op. profit','Ending cash','Lowest cash'],...cases.map(r=>[r[0],r[1],r[2],r[6],r[7]])];
  const metrics=[['Opening liquidity',money(p.opening)],['Proposed expansion',money(p.capital)],['Minimum reserve',money(p.floor)]];
  const gate=[['Owner','Evidence','Release rule'],['Controller','Actuals / ledger','Tie all four quarters'],['Treasury','Cash bridge','Forecast above reserve'],['Operations','Vendor milestones','Confirm ability to defer'],['Committee','Signed decision','Release, hold or resize']];
  const drivers=read('Drivers');
  function view(title,kind,matrix,insight,detail){return {title,kind,matrix,insight,detail};}
  const revenue=view('Revenue and regional mix','column',[['Quarter',...regions],...p.revenue.map((_,q)=>['Q'+(q+1),...ledger.filter(r=>r[0]==='Q'+(q+1)).map(r=>Number(r[2]))])],
    prior+' sales total '+money(total)+'. The quarterly inputs in the brief drive the regional allocations.',
    'Regional weights and cost rates are illustrative. Replace both with signed regional submissions at close.');
  const regional=view('Regional delivery economics','bar',[['Region','Revenue','Delivery cost','Contribution'],...regionRows],
    regions[0]+' accounts for '+pct(regionRows[0][1]/total)+' of sales and contributes '+money(regionRows[0][3])+'.',
    'Contribution excludes central fixed costs. The regional ledger reconciles to the network sales baseline.');
  const sales=view('Demand under three operating cases','line',projection(2),'Base sales reach '+money(base[1])+' versus '+money(down[1])+' in the downside.',
    'The same prior-year quarter is the comparison base. Growth assumptions are editable on Drivers.');
  const profit=view('Operating earnings before investment','column',projection(5),'Annual base operating profit is '+money(base[2])+'. The downside produces '+money(down[2])+'.',
    'Contribution less quarterly fixed costs. Compare the earnings path with actual payments before authorizing capex.');
  const cash=view('Quarter-end liquidity against the reserve','line',projection(9,true),'Base cash reaches its low of '+money(low[9])+' in '+low[1]+'. Policy requires '+money(p.floor)+'.',action);
  const capex=view('Timing of capital calls','column',[['Quarter','Capital spend','Working capital use'],...forecast.slice(0,4).map(r=>[r[1],r[6],r[7]])],
    'The proposal calls for '+money(forecast[0][6])+' in Q1 out of '+money(p.capital)+' for the year.','Match purchase orders and payment dates to milestones. A deferral improves timing but does not lower total spend.');
  const funding=view('Downside funding exposure','bar',[['Case','Minimum cash','Reserve'],...cases.map(r=>[r[0],r[7],p.floor])],
    'The downside reserve shortfall is '+money(gap)+'. Its year-end cash balance is '+money(down[6])+'.','Size any facility to the low point and test its actual availability. No interest, taxes or financing proceeds are assumed.');
  const bridge=view('Base cash bridge','table',formatTable(projectionRows),'Starting cash of '+money(p.opening)+' becomes '+money(base[6])+' at year end.','Opening cash + operating profit − capital spending − working capital = closing cash.');
  const scenarios=view('Scenario comparison','table',formatTable(compare),'The lowest quarter-end balances range from '+money(down[7])+' to '+money(up[7])+'.','The scenario drivers change operating conditions. All three cases face the same reserve and capital envelope.');
  const assumptions=view('What changes between cases','table',[['Assumption','Base','Downside','Upside'],...[1,2,3,4].map(i=>[drivers[i][0],...drivers[i].slice(1,4).map(v=>i===3?money(+v):pct(+v))])],
    'The growth, contribution and working-capital assumptions are illustrative.','FP&A owns the demand case. Treasury owns the cash reserve and working-capital overlay.');
  const controls=view('Approval gates and accountabilities','table',gate,action,'Record the evidence and the owner of each open exception before the committee releases funds.');
  const sensitivity=read('Sensitivity');
  const stress=view('Margin and demand sensitivity','table',[['Margin / growth',...sensitivity[1].slice(1).map(v=>pct(+v))],...sensitivity.slice(2).map(r=>[pct(+r[0]),...r.slice(1).map(v=>money(+v))])],
    'The grid varies annual growth and contribution margin while holding base fixed costs and working-capital policy constant.','Use the grid for year-end sensitivity. Use the quarterly reserve chart to identify the timing of any breach.');
  const board=[view(decision,'cover',metrics,action,'Decision requested from the investment committee'),revenue,regional,sales,profit,capex,cash,bridge,scenarios,stress,assumptions,controls];
  const treasury=[view('Funding and reserve review','cover',metrics,'Base minimum '+money(low[9])+' in '+low[1]+'. Downside funding gap '+money(gap)+'.','Treasury briefing for capital authorization'),cash,bridge,capex,funding,scenarios,stress,controls];
  const memo=[
    ['Investment recommendation',decision+'. '+action,[['Decision item','Amount'],...metrics,['Base minimum',money(low[9])],['Downside shortfall',money(gap)]],'Record authority for the full envelope separately from authority to disburse the next tranche.'],
    ['Demand and regional contribution',revenue.insight+' '+regional.insight,formatTable(regional.matrix),'Regional allocations are assumed until signed returns replace the estimates. Compare delivery margin by region before allocating capacity.'],
    ['Liquidity and downside funding',cash.insight+' '+funding.insight,formatTable(compare),bridge.detail+' Re-test before each commitment.'],
    ['Execution and monitoring',controls.insight,gate,'Finance must reconcile regional revenue and the cash roll-forward, log exceptions and return any unresolved reserve breach to the committee.']];
  const playbook=[
    ['Collect and validate the close','The controller collects one revenue and delivery-cost return per region and quarter. Freeze the source period before refreshing reports.',
      [['Evidence','Control','Owner'],['Quarterly sales','Tie to the signed close','Controller'],['Regional drivers','Shares sum to 100%','FP&A'],['Cost rates','Reconcile to delivery invoices','Operations']],'Log late returns and explain restatements. A missing region blocks publication.'],
    ['Reconcile and publish','Save the model, refresh both worksheet sources and compare the refreshed values to the Controls tab.',
      [['Step','Pass condition'],['Revenue','Quarter totals match ledger'],['Contribution','Revenue less delivery cost'],['Cash','Opening + movements = closing'],['Capital','Four tranches equal approval']],'Dashboard reports follow saved worksheet values. The decks and documents capture the decision as of the review date.'],
    ['Escalate exceptions and release funds','Treasury documents each breach, identifies an owner and records a funding or rescheduling proposal. '+action,gate,'The committee secretary records the decision and schedules the next review. Treasury confirms liquidity again at payment.']];
  const diagram=[
    ['Regional close and reconciliation',[['Regional controller','Collect signed quarterly returns'],['FP&A','Reconcile weights and network sales'],['Controller','Investigate any residual'],['Reporting lead','Save and refresh linked reports']]],
    ['Capital approval and release',[['Sponsor','Submit the '+money(p.capital)+' envelope'],['Treasury','Test forecast against '+money(p.floor)],['Investment committee','Approve, resize or defer'],['Procurement','Release only the authorized tranche']]],
    ['Downside funding response',[['Treasury','Quantify a '+money(gap)+' reserve gap'],['Operations','Rephase discretionary commitments'],['Finance director','Compare committed funding alternatives'],['Committee','Approve response and monitor weekly']]]];
  return {board,treasury,memo,playbook,diagram,decision,action};
}

function scoutFinanceDeck(p,views,audience) {
  const ink='F5F5F5',muted='BDBDBD',accent='78DCCE';
  const text=(value,x,y,w,h,size,color=ink,bold=false)=>({kind:'text',text:value,x,y,w,h,size,color,bold});
  const rectangle=(x,y,w,h,fill)=>({kind:'rect',x,y,w,h,fill});
  return views.map((v,i)=>{
    const items=[text(p.name.toUpperCase(),38,23,600,20,12,accent,true),text(audience,697,23,228,20,12,muted),
      rectangle(38,49,884,1,'474747'),text(v.title,38,70,880,67,31,ink,true),rectangle(38,493,884,1,'474747'),
      text('ILLUSTRATIVE FINANCIALS  /  USD THOUSANDS',38,507,640,19,10,muted),text((i+1)+' / '+views.length,858,505,64,20,12,accent)];
    if(v.kind==='cover'){
      items.push(text(v.insight,40,157,850,108,25),text(v.detail,40,280,840,32,17,muted));
      v.matrix.forEach(([label,value],j)=>{const x=40+j*297;items.push(rectangle(x,353,272,98,'222222'),text(label,x+14,364,250,24,15,muted),text(value,x+14,401,249,40,29,accent,true));});
    }else if(v.kind==='table'){
      const n=v.matrix[0].length,first=n>=5?161:243;
      items.push({kind:'table',name:v.title,matrix:v.matrix,widths:[first,...Array(n-1).fill((880-first)/(n-1))],rowHeight:34,x:40,y:147,w:880,h:32+(v.matrix.length-1)*34},
        text(v.insight,40,396,875,74,17,muted));
    }else{
      items.push({kind:'chart',name:v.title,x:38,y:151,w:562,h:318,chart:{title:v.title,kind:v.kind,matrix:v.matrix,colors:planningColors,format:'Integer'}},
        text('Interpretation',625,155,280,27,17,accent,true),text(v.insight,625,191,279,118,17),
        text('Decision use',625,322,278,26,17,accent,true),text(v.detail,625,356,279,113,15,muted));
    }
    return [v.title,v.insight,'standard','',{background:'000000',composition:items,speakerNotes:v.insight+' '+v.detail}];
  });
}

function scoutFinanceDocument(p,sections,edition) {
  const html=sections.map(([title,body,matrix,decision],i)=>'<h1>'+xml(title)+'</h1><p><b>'+xml(p.name+'  /  '+edition+'  /  '+(i+1)+' of '+sections.length)+'</b></p><hr><p>'+xml(body)+'</p>'+
    '<h2>Review evidence</h2><table>'+matrix.map((r,j)=>'<tr>'+r.map(v=>'<td>'+(j?xml(v):'<b>'+xml(v)+'</b>')+'</td>').join('')+'</tr>').join('')+
    '</table><h2>Action at review</h2><p>'+xml(decision)+'</p><p><i>Illustrative management case. Financial amounts are USD thousands.</i></p>').join('');
  return {html,chapterPages:true};
}

// Store the diagram as editable ODF shapes, connectors and named pages.
function scoutFinanceDrawing(name,pages) {
  const ns='urn:oasis:names:tc:opendocument:xmlns:';
  const namespaces=['office','draw','style','text','svg','fo'].map(prefix=>' xmlns:'+prefix+'="'+ns+({draw:'drawing',svg:'svg-compatible',fo:'xsl-fo-compatible'}[prefix]||prefix)+':1.0"').join('');
  const normal=(label,value,x,y,w,h,style,id)=>'<draw:rect draw:id="'+id+'" draw:name="'+xml(label)+'" draw:style-name="'+style+'" svg:x="'+x+'cm" svg:y="'+y+'cm" svg:width="'+w+'cm" svg:height="'+h+'cm"><text:p text:style-name="nodeTitle">'+xml(label)+'</text:p><text:p text:style-name="nodeText">'+xml(value)+'</text:p><draw:glue-point draw:id="4" svg:x="0%" svg:y="50%" draw:escape-direction="down"/><draw:glue-point draw:id="5" svg:x="0%" svg:y="-50%" draw:escape-direction="up"/></draw:rect>';
  const styles='<style:style style:name="canvas" style:family="drawing-page"><style:drawing-page-properties draw:fill="solid" draw:fill-color="#101010"/></style:style>'+
    ['header','step'].map((s,i)=>'<style:style style:name="'+s+'" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="'+(i?'#262626':'#17332f')+'" draw:stroke="solid" svg:stroke-color="'+(i?'#555555':'#66cab9')+'" svg:stroke-width="0.025cm" draw:textarea-vertical-align="middle" fo:padding-left="0.45cm"/></style:style>').join('')+
    '<draw:marker draw:name="Tip" svg:viewBox="0 0 20 30" svg:d="M10 30l-10-30h20z"/><style:style style:name="arrow" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#8fd6c9" svg:stroke-width="0.05cm" draw:marker-end="Tip" draw:marker-end-width="0.32cm"/></style:style>'+
    [['nodeTitle',16,'#ffffff','bold'],['nodeText',12,'#d0dfdc','normal']].map(([n,size,color,weight])=>'<style:style style:name="'+n+'" style:family="paragraph"><style:paragraph-properties fo:margin="0cm"/><style:text-properties fo:font-family="Arial" fo:font-size="'+size+'pt" fo:color="'+color+'" fo:font-weight="'+weight+'"/></style:style>').join('');
  const drawings=pages.map(([title,steps],i)=>{
    const node=j=>'p'+i+'n'+j;
    const header=normal(title,name,1,.7,22,2,'header',node(0));
    const nodes=steps.map(([owner,detail],j)=>normal((j+1)+'. '+owner,detail,2.6,3.55+j*2.92,18.8,2.15,'step',node(j+1)));
    const arrows=steps.slice(1).map((_,j)=>'<draw:connector draw:style-name="arrow" draw:type="line" draw:start-shape="'+node(j+1)+'" draw:start-glue-point="4" draw:end-shape="'+node(j+2)+'" draw:end-glue-point="5" svg:x1="12cm" svg:y1="'+(5.7+j*2.92)+'cm" svg:x2="12cm" svg:y2="'+(6.47+j*2.92)+'cm"/>');
    return '<draw:page draw:name="'+xml(title)+'" draw:master-page-name="Canvas" draw:style-name="canvas">'+header+nodes.join('')+arrows.join('')+'</draw:page>';
  });
  const mime=nativeExport.Drawing[2];
  return zipOffice({mimetype:new TextEncoder().encode(mime),
    'META-INF/manifest.xml':'<manifest:manifest xmlns:manifest="'+ns+'manifest:1.0" manifest:version="1.3">'+[['/',mime],['content.xml','text/xml'],['styles.xml','text/xml']].map(([path,type])=>'<manifest:file-entry manifest:full-path="'+path+'" manifest:media-type="'+type+'"/>').join('')+'</manifest:manifest>',
    'styles.xml':'<office:document-styles '+namespaces+' office:version="1.3"><office:styles/><office:automatic-styles><style:page-layout style:name="layout"><style:page-layout-properties fo:page-width="24cm" fo:page-height="15.8cm" style:print-orientation="landscape"/></style:page-layout></office:automatic-styles><office:master-styles><style:master-page style:name="Canvas" style:page-layout-name="layout"/></office:master-styles></office:document-styles>',
    'content.xml':'<office:document-content '+namespaces+' office:version="1.3"><office:automatic-styles>'+styles+'</office:automatic-styles><office:body><office:drawing>'+drawings.join('')+'</office:drawing></office:body></office:document-content>'});
}

async function buildScoutFinanceProject(prompt,parent,id,request) {
  if(!assistantActionsEnabled())throw Error('Enable workspace actions in Scout settings to create the project.');
  const p=scoutFinanceBrief(prompt),key=prompt.trim().replace(/\s+/g,' ');
  const existingProject=()=>files.find(f=>f.type==='Project' && !f.trash && f.parent===(parent||null) && f.scoutFinancePrompt===key);
  function linkExisting(prior){
    const existing=files.filter(f=>!f.trash&&f.parent===prior.id);
    const links=[prior,...existing].map(({id,name})=>({id,name}));
    if(!writeAssistantMessage(assistantConversation(id),'assistant','This project already exists. Here are its current files.',{links}))throw Error('Could not save the project links.');
  }
  const prior=existingProject();
  if(prior)return linkExisting(prior);
  const project={...create('Project',p.name),parent:parent||null,scoutFinancePrompt:key};
  const child=(type,name,content)=>({...create(type,name,content),parent:project.id});
  const model=scoutFinanceModel(p),story=scoutFinanceStory(p,model);
  const workbook=child('Sheet','Financial model',model.workbook);
  const ops=child('Chart','Operations dashboard',scoutFinanceReport(workbook,model.read,false));
  const liquidity=child('Chart','Liquidity dashboard',scoutFinanceReport(workbook,model.read,true));
  const board=child('Slide','Board decision deck',scoutFinanceDeck(p,story.board.slice(0,p.board),'Investment committee'));
  const treasury=child('Slide','Treasury funding deck',scoutFinanceDeck(p,story.treasury.slice(0,p.treasury),'Treasury review'));
  const memo=child('Doc','Investment memorandum',scoutFinanceDocument(p,story.memo.slice(0,p.memo),'Investment committee'));
  const playbook=child('Doc','Close and controls playbook',scoutFinanceDocument(p,story.playbook.slice(0,p.playbook),'Financial controls'));
  const drawing=child('Drawing','Close, capital and downside process maps',[]);
  const children=[workbook,ops,liquidity,board,treasury,memo,playbook,drawing];
  project.tasks=[
    ['Sign off the regional ledger','Controller','01-08',workbook],['Review delivery margin','Head of operations','01-10',ops],
    ['Test reserve headroom','Treasurer','01-12',liquidity],['Size contingency funding','Treasury lead','01-13',treasury],
    ['Record the expansion decision','Committee chair','01-15',board],['Release purchase orders against gates','Procurement lead','01-19',drawing],
    ['Document the investment conditions','FP&A lead','01-20',memo],['Confirm the close control schedule','Finance director','01-22',playbook]
  ].map(([title,assignee,date,file])=>({id:crypto.randomUUID(),title,assignee,due:p.year+'-'+date,status:'To do',fileId:file.id,description:''}));
  const stored=[],links=[project,...children].map(({id,name})=>({id,name}));
  let committed=false;
  try{
    for(const file of children.filter(f=>nativeExport[f.type])){
      request.signal.throwIfAborted();
      let blob=file===drawing?scoutFinanceDrawing(p.name,story.diagram.slice(0,p.drawing)):nativeExport[file.type][3](file);
      if(file===workbook){
        const pivot=model.workbook.worksheets.at(-1);
        blob=await workbookPivotCharts(blob,pivot.charts.map((_,index)=>({sheet:pivot.name,index,owner:pivot.name,pivot:pivot.pivot.name})),file.name+'.xlsx');
      }
      const stamp=crypto.randomUUID(),at=file.updated;
      await writeOfficeRevision(stamp,blob);stored.push(stamp);
      Object.assign(file,{officeBlob:stamp,officeExtension:officeDefaults[file.type],officeOriginal:{key:stamp,at},officeSavedAt:at,officeVersions:[]});
      if(file.type==='Sheet')file.content=[];
    }
    request.signal.throwIfAborted();
    const completed=existingProject();
    if(completed)return linkExisting(completed);
    const thread=assistantConversation(id);
    if(!thread || !assistantActionsEnabled() || project.parent&&!files.some(f=>f.id===project.parent&&!f.trash))throw Error('The destination or workspace permissions changed.');
    const text='Created '+p.name+' with 8 editable files and 8 assigned tasks. The workbook contains 9 worksheets, a regional PivotTable and 8 passing reconciliations. Both dashboards link to the workbook. The decks have '+p.board+' and '+p.treasury+' slides, the documents have '+p.memo+' and '+p.playbook+' pages, and the drawing has '+p.drawing+' pages. '+story.decision+'. '+story.action;
    const receipt={id:crypto.randomUUID(),role:'assistant',text,links,at:Date.now()};
    request.committing=true;
    committed=save([...files.map(f=>f.id===id?{...thread,updated:receipt.at,content:[...thread.content,receipt]}:f),project,...children]);
    if(!committed)throw Error('Could not save the financial project to this workspace.');
    if(window.betaAccount)await betaFlush();
  }finally{
    if(!committed)await Promise.allSettled(stored.map(removeUnusedOfficeBlob));
  }
}
