// Saved reports and published snapshots use the same bounded option schema.
const reportLegendPositions=['Auto','Hidden','Top','Bottom','Right'];
const reportLabelModes=['Auto','Hidden','Values','Name and value','Percent of total'];
const reportReferenceTypes=['Constant','Minimum','Maximum','Average','Median','Percentile','Band'];
const reportTrendTypes=['None','Linear','Moving average'];
const reportHexColor=value=>typeof value==='string' && /^#[a-f0-9]{6}$/i.test(value);
const reportAxisTitle=value=>typeof value==='string' && value.length<=120;
const reportFinite=value=>typeof value==='number' && Number.isFinite(value);
const reportOptional=(value,check)=>value===undefined || check(value);
const validBrandPalette=value=>Boolean(value && typeof value.name==='string' && value.name.length>0 && value.name.length<=70 &&
  Object.keys(value).every(key=>key==='name' || key==='colors') && Array.isArray(value.colors) &&
  value.colors.length===6 && value.colors.every(reportHexColor));
const reportAppearanceFields={
  legend:value=>reportLegendPositions.includes(value),labels:value=>reportLabelModes.includes(value),
  grid:value=>typeof value==='boolean',horizontalAxis:value=>typeof value==='boolean',
  verticalAxis:value=>typeof value==='boolean',tooltips:value=>typeof value==='boolean',
  markers:value=>typeof value==='boolean',smooth:value=>typeof value==='boolean',
  zoom:value=>typeof value==='boolean',horizontalTitle:reportAxisTitle,verticalTitle:reportAxisTitle,
  horizontalMinimum:reportFinite,horizontalMaximum:reportFinite,secondaryTitle:reportAxisTitle,
  secondaryAxis:value=>typeof value==='boolean',sharedValueAxis:value=>typeof value==='boolean',secondaryMinimum:reportFinite,secondaryMaximum:reportFinite,
  rotation:value=>[0,30,45,60,90].includes(value),minimum:reportFinite,maximum:reportFinite,
  scale:value=>['Linear','Logarithmic'].includes(value),
  color:reportHexColor,background:reportHexColor,
  brandPalette:validBrandPalette,
  threshold:reportFinite,thresholdColor:reportHexColor
};
function validChartAppearance(appearance){
  return Boolean(appearance && typeof appearance==='object' && !Array.isArray(appearance) &&
    Object.entries(appearance).every(([key,value])=>Object.hasOwn(reportAppearanceFields,key) && reportAppearanceFields[key](value)) &&
    [['minimum','maximum'],['horizontalMinimum','horizontalMaximum'],['secondaryMinimum','secondaryMaximum']]
      .every(([min,max])=>appearance[min]===undefined || appearance[max]===undefined || appearance[min]<appearance[max]) &&
    (appearance.scale!=='Logarithmic' || (appearance.minimum===undefined || appearance.minimum>0) &&
      (appearance.maximum===undefined || appearance.maximum>0)) &&
    ((appearance.threshold===undefined)===(appearance.thresholdColor===undefined)));
}
function validChartReference(reference){
  return Boolean(reference && typeof reference==='object' && Object.keys(reference).every(key=>
    ['type','label','color','style','value','end','percentile','axis'].includes(key)) && reportReferenceTypes.includes(reference.type) &&
    reportAxisTitle(reference.label) && reportHexColor(reference.color) && ['solid','dashed','dotted'].includes(reference.style) &&
    reportOptional(reference.axis,value=>['value','horizontal'].includes(value)) &&
    reportOptional(reference.value,reportFinite) && reportOptional(reference.end,reportFinite) && reportOptional(reference.percentile,reportFinite) &&
    (reference.type!=='Constant' || reportFinite(reference.value)) &&
    (reference.type!=='Band' || reportFinite(reference.value) && reportFinite(reference.end) && reference.value<reference.end) &&
    (reference.type!=='Percentile' || reportFinite(reference.percentile) && reference.percentile>=0 && reference.percentile<=100));
}
function validChartAnalytics(analytics){
  return Boolean(analytics && typeof analytics==='object' && !Array.isArray(analytics) &&
    Object.keys(analytics).every(key=>['references','trend','window','forecast','seasonLength','anomaly'].includes(key)) &&
    reportOptional(analytics.forecast,n=>Number.isInteger(n) && n>=1 && n<=60) &&
    reportOptional(analytics.seasonLength,n=>analytics.forecast && Number.isInteger(n) && n>=2 && n<=52) &&
    reportOptional(analytics.anomaly,settings=>settings && typeof settings==='object' &&
      Object.keys(settings).every(key=>['window','threshold'].includes(key)) &&
      Number.isInteger(settings.window) && settings.window>=5 && settings.window<=60 &&
      reportFinite(settings.threshold) && settings.threshold>=2 && settings.threshold<=10) &&
    Array.isArray(analytics.references) && analytics.references.length<=10 && analytics.references.every(validChartReference) &&
    reportTrendTypes.includes(analytics.trend) &&
    Number.isInteger(analytics.window) && analytics.window>=2 && analytics.window<=100);
}
function validChartErrorBars(settings){
  return Boolean(settings && (settings.mode==='Percent' && reportFinite(settings.percent) &&
    settings.percent>0 && settings.percent<=1000 ||
    settings.mode==='Fields' && [settings.lower,settings.upper].every(field=>typeof field==='string' && field) &&
    ['Average','Sum','Range'].includes(settings.aggregate)));
}
function validChartFacets(settings){
  return Boolean(settings && typeof settings.field==='string' && settings.field &&
    [1,2,3,4].includes(settings.columns) && typeof settings.sharedScale==='boolean');
}

const reportHorizontalKinds=['bar','stackBar','percentBar','dot'];
const reportReferenceKinds=['column','bar','line','step','area','scatter','bubble','dot','combo','histogram'];
const reportLogKinds=['column','bar','line','step','area','scatter','bubble','dot','combo'];
const reportLinearKinds=['line','step','area','combo','scatter','bubble'];
const reportMovingKinds=['line','step','area','combo'];
const reportTimeKinds=['line','step','area'];
const reportFacetKinds=['column','bar','line','step','area','scatter','dot','bubble'];
const reportFacetLimit=12;
const reportThresholdKinds=['column','bar','stack','stackBar','scatter','bubble','dot','combo','histogram'];
const reportPieKinds=['pie','solidPie','rose'];
const reportHasLegend=kind=>!['gauge','heatmap','treemap','sunburst','sankey'].includes(kind);
const reportHasLabels=kind=>!['gauge','radar','waterfall','candlestick'].includes(kind);
const reportCartesian=kind=>['column','bar','stack','stackBar','percentStack','percentBar','percentArea','candlestick','line','step','area','stackArea','combo',
  'waterfall','pareto','scatter','bubble','dot','heatmap','histogram','boxplot'].includes(kind);

function applyChartAppearance(option,visual){
  const settings=visual.appearance;
  if(!settings)return;
  const axes=value=>Array.isArray(value)?value:[value].filter(Boolean);
  const x=axes(option.xAxis),y=axes(option.yAxis);
  const horizontal=reportHorizontalKinds.includes(visual.kind),valueAxis=(horizontal?x:y)[0];
  if(settings.background){
    const rgb=settings.background.slice(1).match(/../g).map(hex=>parseInt(hex,16));
    const light=rgb[0]*.2126+rgb[1]*.7152+rgb[2]*.0722>150;
    const text=light?'#252525':'#ddd';
    option.backgroundColor=settings.background;option.textStyle.color=text;
    if(option.legend)option.legend.textStyle.color=text;
    for(const axis of [...x,...y]){
      axis.axisLabel={...axis.axisLabel,color:text};
      axis.axisLine={...axis.axisLine,lineStyle:{color:light?'#999':'#565656'}};
      axis.splitLine={...axis.splitLine,lineStyle:{color:light?'#ddd':'#252525'}};
    }
    for(const series of option.series)if(series.label)series.label={...series.label,color:text};
  }
  if(settings.color && option.color)option.color=[settings.color,...option.color.slice(1)];
  if(option.tooltip && settings.tooltips!==undefined)option.tooltip.show=settings.tooltips;
  if(valueAxis && valueAxis.type==='value' && !reportPercentStack(visual.kind)){
    if(settings.minimum!==undefined)valueAxis.min=settings.minimum;
    if(settings.maximum!==undefined)valueAxis.max=settings.maximum;
    if(settings.scale==='Logarithmic' && reportLogKinds.includes(visual.kind))valueAxis.type='log';
  }
  if(reportNumericCategory(visual.kind)){
    if(settings.horizontalMinimum!==undefined)x[0].min=settings.horizontalMinimum;
    if(settings.horizontalMaximum!==undefined)x[0].max=settings.horizontalMaximum;
  }
  for(const [items,show,title] of [[x,settings.horizontalAxis,settings.horizontalTitle],[y,settings.verticalAxis,settings.verticalTitle]]){
    for(const axis of items){
      if(show!==undefined && axis===items[0])axis.show=show;
      if(settings.grid!==undefined && ['value','log'].includes(axis.type))axis.splitLine={...axis.splitLine,show:settings.grid};
    }
    if(items[0] && title && show!==false){
      const isHorizontal=items===x;
      Object.assign(items[0],{name:title,nameLocation:'middle',nameGap:isHorizontal?(settings.rotation?60:34):44,
        nameTextStyle:{color:option.textStyle.color}});
      if(option.grid){
        const side=isHorizontal?'bottom':'left';
        option.grid[side]+=(isHorizontal && settings.rotation?55:32);
      }
    }
  }
  const secondary=y[1];
  if(secondary){
    if(settings.secondaryAxis!==undefined)secondary.show=settings.secondaryAxis;
    if(settings.secondaryTitle && secondary.show!==false){
      Object.assign(secondary,{name:settings.secondaryTitle,nameLocation:'middle',nameGap:44,
        nameTextStyle:{color:option.textStyle.color}});
      option.grid.right+=32;
    }
    if(visual.kind==='combo'){
      if(settings.secondaryMinimum!==undefined)secondary.min=settings.secondaryMinimum;
      if(settings.secondaryMaximum!==undefined)secondary.max=settings.secondaryMaximum;
    }
  }
  if(settings.rotation!==undefined && x[0]?.type==='category'){
    x[0].axisLabel={...x[0].axisLabel,rotate:settings.rotation};
  }
  if(settings.legend && settings.legend!=='Auto' && option.legend && reportHasLegend(visual.kind)){
    const legend=option.legend;
    legend.show=settings.legend!=='Hidden';
    if(legend.show){
      const position=settings.legend.toLowerCase();
      delete legend.bottom;
      legend[position]=0;
      if(position==='right'){legend.orient='vertical';legend.top='middle';}
      if(option.grid){
        if(position==='right')option.grid.right+=94;
        else option.grid[position]+=24;
      }else if(position==='right'){
        for(const series of option.series){
          if(['pie','sunburst'].includes(series.type))series.center=['40%','50%'];
        }
      }
    }
  }
  if(settings.zoom===false)delete option.dataZoom;
  if(settings.zoom===true && option.grid && !option.dataZoom){
    option.dataZoom=[{type:'slider',[horizontal?'yAxisIndex':'xAxisIndex']:0,
      ...(horizontal?{width:12,right:0,height:'75%'}:{height:12,bottom:2}),
      showDetail:false,backgroundColor:'#171717',borderColor:'#444'}];
    if(horizontal)option.grid.right+=16;else option.grid.bottom+=18;
  }
  if(option.dataZoom && settings.legend==='Bottom' && !horizontal){
    for(const control of option.dataZoom)control.bottom=Math.max(control.bottom || 0,24);
  }
  for(const [index,series] of option.series.entries()){
    if(series.type==='line'){
      if(settings.markers!==undefined)series.showSymbol=settings.markers;
      if(settings.smooth!==undefined && visual.kind!=='step')series.smooth=settings.smooth;
    }
    if(settings.labels && settings.labels!=='Auto' && reportHasLabels(visual.kind)){
      series.label={...series.label,show:settings.labels!=='Hidden',color:option.textStyle.color,
        formatter:info=>{
          if(series.type==='sankey')return info.name.replace(/^(Source|Destination): /,'');
          const value=chartFormat(chartMarkValue(info,visual),reportPercentStack(visual.kind) || visual.kind==='pareto' && index===1?'Percent':
            visual.kind==='combo' && index===1?'Number':visual.format);
          if(series.type==='pie' && settings.labels==='Percent of total')return chartFormat(info.percent/100,'Percent');
          if(series.type==='pie' && settings.labels==='Name and value')return [info.name,value].join(' · ');
          return value;
        }};
      series.labelLayout={...series.labelLayout,hideOverlap:true};
    }
    if(settings.threshold!==undefined && reportThresholdKinds.includes(visual.kind) && ['bar','scatter'].includes(series.type)){
      series.itemStyle={...series.itemStyle,color:info=>{
        const value=chartMarkValue(info,visual);
        return Number.isFinite(value) && value>=settings.threshold?settings.thresholdColor:option.color[index%option.color.length];
      }};
    }
  }
}
function chartMarkValue(info,visual){
  if(visual.kind==='boxplot')return info.value[2];
  return Array.isArray(info.value)?info.value[visual.kind==='dot'?0:visual.kind==='heatmap'?2:1]:info.value;
}

// Keep the reference key in the chart's SVG so image exports use the same layout.
const reportReferenceLayouts=new WeakMap();
function drawReportPlot(plot,visual,points,messages){
  const entries=[];
  const option=reportPlotOption(visual,points,messages,entries);
  if(entries.length){
    const grid=option.grid;
    const layout=width=>{
      const left=12,swatch=16,textOffset=swatch+6,lineHeight=16;
      const right=width-(option.legend.orient==='vertical'?grid.right:12);
      const available=Math.max(1,right-left-textOffset);
      const children=[];
      let x=left,y=0,rowHeight=0;
      for(const entry of entries){
        const style={text:entry.text,font:'12px '+option.textStyle.fontFamily,fill:option.textStyle.color,lineHeight};
        const measure=new echarts.graphic.Text({style});
        let bounds=measure.getBoundingRect();
        if(bounds.width>available){
          const wrap={width:available,overflow:'break'};
          measure.setStyle(wrap);
          Object.assign(style,wrap);
          bounds=measure.getBoundingRect();
        }
        const itemWidth=textOffset+Math.ceil(bounds.width);
        if(x>left && x+itemWidth>right){x=left;y+=rowHeight+4;rowHeight=0;}
        const top=grid.top-13+y,mid=top+lineHeight/2;
        if(entry.style==='band'){
          children.push({type:'rect',shape:{x,y:mid-3,width:swatch,height:6},style:{fill:entry.color,opacity:.55}});
        }else{
          const lineDash=entry.style==='dashed'?[5,3]:entry.style==='dotted'?[2,2]:null;
          children.push({type:'line',shape:{x1:x,y1:mid,x2:x+swatch,y2:mid},style:{stroke:entry.color,lineWidth:1.5,lineDash}});
        }
        children.push({type:'text',x:x+textOffset,y:top,style});
        x+=itemWidth+16;
        rowHeight=Math.max(rowHeight,Math.ceil(bounds.height));
      }
      const height=y+rowHeight+4;
      plot.getDom().style.setProperty('--report-key-height',height+'px');
      const elements=children.map((item,index)=>({...item,id:'reference-key-'+index,silent:true,$action:'replace'}));
      return {grid:{...grid,top:grid.top+height},graphic:{elements}};
    };
    const width=plot.getWidth();
    reportReferenceLayouts.set(plot,{layout,width});
    plot.setOption({...option,...layout(width)});
    plot.resize();
  }else plot.setOption(option);
}
function resizeReportPlot(plot){
  if(!plot)return;
  const key=reportReferenceLayouts.get(plot),width=plot.getDom().clientWidth;
  if(key && width>0 && width!==key.width){
    key.width=width;
    plot.setOption(key.layout(width));
  }
  plot.resize();
}

function applyChartReferences(option,visual,points,referenceKey){
  const references=visual.analytics?.references;
  if(!references?.length || !option.series.length || !reportReferenceKinds.includes(visual.kind))return;
  const valueAxis=reportHorizontalKinds.includes(visual.kind)?'xAxis':'yAxis';
  const numeric=reportNumericCategory(visual.kind);
  const visible=points.filter(point=>!numeric || chartNumber(point.x)!==null &&
    Number.isFinite(point.value) && (visual.kind!=='bubble' || point.secondary>0));
  const sorted=read=>visible.map(read).filter(Number.isFinite).sort((a,b)=>a-b);
  const values=sorted(point=>point.value),coordinates=numeric?sorted(point=>chartNumber(point.x)):[];
  const lines=[],bands=[];
  for(const reference of references){
    const {type,label,color,style}=reference;
    if(reference.axis==='horizontal' && !numeric)continue;
    const axis=reference.axis==='horizontal'?'xAxis':valueAxis;
    if(type==='Band'){
      if(label)referenceKey.push({text:label,color,style:'band'});
      bands.push([{name:label,itemStyle:{color,opacity:.17},label:{show:false},
        [axis]:reference.value},{[axis]:reference.end}]);
      continue;
    }
    const value=reportReferenceValue(reference,reference.axis==='horizontal'?coordinates:values);
    if(!Number.isFinite(value))continue;
    const name=label || (type==='Constant'?'':type);
    const formatted=chartFormat(value,numeric && axis==='xAxis'?'Number':visual.format);
    referenceKey.push({text:[name,formatted].filter(Boolean).join(' · '),color,style});
    lines.push({name,[axis]:value,lineStyle:{color,type:style,width:1.5}});
  }
  if(!lines.length && !bands.length)return;
  // Benchmarks belong to the plot and stay visible when any data series is hidden.
  const overlay={id:'report-references',type:'line',silent:true,data:[],tooltip:{show:false}};
  if(lines.length)overlay.markLine={silent:true,symbol:['none','none'],label:{show:false},data:lines};
  if(bands.length)overlay.markArea={silent:true,data:bands};
  option.series.push(overlay);
}
function applyChartTrend(option,visual,points){
  const analytics=visual.analytics;
  if(!analytics || !option.series.length)return;
  if(analytics.trend==='None' || !reportLinearKinds.includes(visual.kind) ||
    analytics.trend==='Moving average' && !reportMovingKinds.includes(visual.kind))return;
  const numeric=reportNumericCategory(visual.kind),categories=option.xAxis?.data || [];
  const positions=new Map(categories.map((category,index)=>[category,index]));
  const groups=new Map();
  for(const point of points){
    if(!Number.isFinite(point.value) || visual.kind==='bubble' && !(point.secondary>0))continue;
    const x=numeric?chartNumber(point.x):positions.get(point.x);
    if(x==null)continue;
    if(!groups.has(point.series))groups.set(point.series,[]);
    groups.get(point.series).push([x,point.value]);
  }
  for(const [name,pairs] of groups){
    const series=analytics.trend==='Linear'?reportLinearTrend(pairs,numeric,categories):
      reportMovingAverage(pairs,categories,analytics.window);
    if(series.length)option.series.push({type:'line',name:[analytics.trend,name].filter(Boolean).join(' · '),
      data:series,symbol:'none',silent:true,lineStyle:{type:'dashed',width:2}});
  }
}
function reportReferenceValue({type,value,percentile},sorted){
  if(type==='Constant')return value;
  if(!sorted.length)return null;
  if(type==='Minimum')return sorted[0];
  if(type==='Maximum')return sorted.at(-1);
  if(type==='Average')return sorted.reduce((sum,value)=>sum+value/sorted.length,0);
  const index=(sorted.length-1)*(type==='Median'?.5:percentile/100),fraction=index-Math.floor(index);
  return sorted[Math.floor(index)]*(1-fraction)+sorted[Math.ceil(index)]*fraction;
}
function reportLinearTrend(pairs,numeric,categories){
  if(pairs.length<2)return [];
  const meanX=pairs.reduce((sum,[x])=>sum+x/pairs.length,0),meanY=pairs.reduce((sum,[,y])=>sum+y/pairs.length,0);
  let covariance=0,variance=0,min=Infinity,max=-Infinity;
  for(const [x,y] of pairs){
    covariance+=(x-meanX)*(y-meanY);variance+=(x-meanX)**2;
    min=Math.min(min,x);max=Math.max(max,x);
  }
  const slope=covariance/variance;
  if(!Number.isFinite(slope))return [];
  const predict=x=>{
    const value=meanY+slope*(x-meanX);return Number.isFinite(value)?value:null;
  };
  if(numeric)return [[min,predict(min)],[max,predict(max)]];
  return categories.map((_,i)=>i>=min && i<=max?predict(i):null);
}
function reportMovingAverage(pairs,categories,length){
  const values=new Map(pairs);
  return categories.map((_,index)=>{
    if(index<length-1)return null;
    let average=0;
    for(let offset=0;offset<length;offset++){
      const value=values.get(index-offset);
      if(value===undefined)return null;
      average+=value/length;
    }
    return average;
  });
}

// Use calendar steps for ISO months and fixed UTC steps for days and numbers.
function reportFutureCategories(categories,length){
  if(categories.length<4)return null;
  const numbers=categories.map(chartNumber);
  if(numbers.every(Number.isFinite)){
    const step=numbers[1]-numbers[0];
    if(!Number.isFinite(step) || !(step>0) || numbers.some((x,i)=>Math.abs(x-(numbers[0]+i*step))>Math.abs(step)*1e-7))return null;
    const future=Array.from({length},(_,i)=>String(Number((numbers.at(-1)+(i+1)*step).toPrecision(14))));
    return future.every(value=>Number.isFinite(Number(value)) && Number(value)>numbers.at(-1)) &&
      new Set([...categories,...future]).size===categories.length+length?future:null;
  }
  const month=/^\d{4}-(0[1-9]|1[0-2])$/,day=/^\d{4}-(0[1-9]|1[0-2])-\d{2}$/;
  const monthly=categories.every(x=>month.test(x)),daily=categories.every(x=>day.test(x));
  if(!monthly && !daily)return null;
  const dates=categories.map(x=>new Date((monthly?x+'-01':x)+'T00:00:00Z'));
  if(dates.some((date,i)=>!Number.isFinite(+date) || date.toISOString().slice(0,monthly?7:10)!==categories[i]))return null;
  const months=dates.map(date=>date.getUTCFullYear()*12+date.getUTCMonth());
  const monthStep=months[1]-months[0];
  const monthEnd=daily && dates.every(date=>{
    const next=new Date(+date+86400000);
    return next.getUTCDate()===1;
  });
  const calendar=(monthly || monthEnd || dates.every(date=>date.getUTCDate()===1)) &&
    monthStep>0 && months.every((value,i)=>value===months[0]+i*monthStep);
  const dayStep=+dates[1]-dates[0];
  if(!calendar && (monthly || dayStep<=0 || dates.some((date,i)=>+date!==+dates[0]+dayStep*i)))return null;
  const next=Array.from({length},(_,i)=>{
    const date=new Date(dates.at(-1));
    if(calendar){
      date.setUTCDate(1);
      date.setUTCMonth(date.getUTCMonth()+(i+1)*monthStep+Number(monthEnd));
      if(monthEnd)date.setUTCDate(0);
    }
    else date.setTime(+date+(i+1)*dayStep);
    return date;
  });
  if(next.some(date=>!Number.isFinite(+date) || date.getUTCFullYear()>9999))return null;
  return next.map(date=>date.toISOString().slice(0,monthly?7:10));
}
function reportForecast(values,length,seasonLength=1){
  const n=values.length,df=n-seasonLength-1;
  if(df<2 || n<2*seasonLength || !values.every(Number.isFinite))return [];
  const phases=Array.from({length:seasonLength},()=>({count:0,x:0,y:0}));
  for(const [index,value] of values.entries()){
    const phase=phases[index%seasonLength];
    phase.count++;
    phase.x+=(index-phase.x)/phase.count;phase.y+=(value-phase.y)/phase.count;
  }
  let variance=0,covariance=0;
  for(const [index,value] of values.entries()){
    const phase=phases[index%seasonLength],offset=index-phase.x;
    variance+=offset**2;covariance+=offset*(value-phase.y);
  }
  const slope=covariance/variance;
  const predict=index=>{
    const phase=phases[index%seasonLength];
    return phase.y+slope*(index-phase.x);
  };
  const error=Math.sqrt(values.reduce((sum,value,index)=>sum+(value-predict(index))**2/df,0));
  const critical=[0,12.706,4.303,3.182,2.776,2.571,2.447,2.365,2.306,2.262,2.228,
    2.201,2.179,2.160,2.145,2.131,2.120,2.110,2.101,2.093,2.086,2.080,2.074,2.069,
    2.064,2.060,2.056,2.052,2.048,2.045,2.042][df] ?? (1.96+2.373/df+2.822/df**2);
  const forecasts=Array.from({length},(_,i)=>{
    const index=n+i,value=predict(index),phase=phases[index%seasonLength];
    const margin=critical*error*Math.sqrt(1+1/phase.count+(index-phase.x)**2/variance);
    return [index,value,value-margin,value+margin];
  });
  return forecasts.every(row=>row.every(Number.isFinite))?forecasts:[];
}
function reportAnomalies(values,{window,threshold}){
  const anomalies=[];
  let checked=0;
  const median=values=>reportReferenceValue({type:'Median'},values.sort((a,b)=>a-b));
  for(let i=window;i<values.length;i++){
    const history=values.slice(i-window,i);
    if(!Number.isFinite(values[i]) || !history.every(Number.isFinite))continue;
    checked++;
    const expected=median(history),distance=Math.abs(values[i]-expected);
    const spread=1.4826*median(history.map(value=>Math.abs(value-expected)));
    if(distance>threshold*spread && distance>Number.EPSILON*Math.max(1,Math.abs(expected)))anomalies.push([i,values[i],expected]);
  }
  return {anomalies,checked};
}
function reportOverlayLegend(option){
  if(option.legend.show===false && option.legend.bottom===0){
    option.legend.show=true;
    option.grid.bottom+=24;
    for(const zoom of option.dataZoom || [])if(zoom.xAxisIndex===0)zoom.bottom=24;
  }
}
function applyReportTimeAnalytics(option,visual,points,messages){
  const {forecast,anomaly,seasonLength}=visual.analytics || {};
  if(!reportTimeKinds.includes(visual.kind) || (!forecast && !anomaly))return;
  const categories=option.xAxis.data,series=new Map();
  for(const point of points){
    if(!series.has(point.series))series.set(point.series,new Map());
    series.get(point.series).set(point.x,point.value);
  }
  if(anomaly){
    const marked=[];
    let checked=0;
    for(const [name,marks] of series){
      const values=categories.map(category=>marks.get(category));
      const result=reportAnomalies(values,anomaly);checked+=result.checked;
      for(const [index,value,expected] of result.anomalies)marked.push({
        value:[index,value],category:categories[index],name,expected
      });
    }
    if(marked.length)option.series.push({type:'scatter',name:'Anomalies',data:marked,symbol:'diamond',symbolSize:12,z:8,
      itemStyle:{color:'#f182aa'},tooltip:{formatter:info=>[info.data.category,info.data.name,
        'Observed '+chartFormat(info.value[1],visual.format),'Baseline '+chartFormat(info.data.expected,visual.format)].filter(Boolean).join(' · ')}});
    else messages.push(!checked?'Anomaly detection needs a complete lookback window before a point can be checked.':
      'No anomalies found in windows with complete data.');
  }
  if(!forecast)return;
  const future=reportFutureCategories(categories,forecast);
  if(!future || option.yAxis.type==='log'){
    messages.push(option.yAxis.type==='log'?'Forecasting requires a linear value axis.':
      'Forecasting needs at least four equally spaced dates or numbers in chronological order.');
    return;
  }
  const overlays=[];
  for(const [name,marks] of series){
    const values=categories.map(category=>marks.get(category));
    const predictions=reportForecast(values,forecast,seasonLength);
    if(predictions.length)overlays.push({name,values,predictions});
  }
  if(overlays.length<series.size)messages.push(seasonLength?
    'A seasonal forecast needs at least two complete cycles and enough observations to estimate the trend.' :
    'Forecasting requires a value at every historical position in each series.');
  if(!overlays.length)return;
  option.xAxis.data=[...categories,...future];
  for(const {name,values,predictions} of overlays){
    const label=['Forecast',name].filter(Boolean).join(' · '),color=option.color[[...series.keys()].indexOf(name)%option.color.length];
    const last=values.at(-1);
    const path=[[categories.length-1,last,last,last],...predictions];
    option.series.push({
      type:'custom',name:label,silent:true,clip:true,z:1,encode:{x:[0,3],y:[1,2,4,5]},
      data:path.slice(1).map(([i,,low,high],index)=>{
        const [previous,,previousLow,previousHigh]=path[index];
        return [previous,previousLow,previousHigh,i,low,high];
      }),
      renderItem(params,api){
        const at=(x,y)=>api.coord([api.value(x),api.value(y)]);
        return {type:'polygon',shape:{points:[at(0,1),at(3,4),at(3,5),at(0,2)]},style:{fill:color,opacity:.18}};
      }
    },{
      type:'line',name:label,data:path.map(([i,value,low,high])=>({value:[i,value],low,high})),
      symbol:'circle',symbolSize:5,showSymbol:false,itemStyle:{color},lineStyle:{color,type:'dashed',width:2},z:6,
      tooltip:{formatter:info=>[option.xAxis.data[info.value[0]],label,chartFormat(info.value[1],visual.format),
        '95% prediction interval '+chartFormat(info.data.low,visual.format)+' to '+chartFormat(info.data.high,visual.format)].join(' · ')}
    });
  }
}
function applyReportErrorBars(option,visual,points,messages){
  if(!reportSupportsErrorBars(visual.kind))return;
  const horizontal=reportHorizontalKinds.includes(visual.kind),numeric=reportNumericCategory(visual.kind);
  const axis=horizontal?'xAxis':'yAxis',categories=(horizontal?option.yAxis:option.xAxis).data || [];
  const positions=new Map(categories.map((value,index)=>[value,index]));
  const series=[...new Set(points.map(point=>point.series))],indices=new Map(series.map((name,i)=>[name,i]));
  const bars=visual.kind==='column' || visual.kind==='bar';
  const data=[];
  for(const point of points){
    const x=numeric?chartNumber(point.x):positions.get(point.x);
    if(x==null || !point.interval || option[axis].type==='log' && point.interval[0]<=0)continue;
    data.push({value:[x,...point.interval,indices.get(point.series)],category:point.x});
  }
  if(!data.length){
    if(visual.errorBars)messages.push('No error bars match the plotted values. Check the bounds and value scale.');
    return;
  }
  option.series.push({type:'custom',name:'Error bars',data,clip:true,z:7,
    encode:horizontal?{x:[1,2],y:0}:{x:0,y:[1,2]},
    tooltip:{formatter:info=>[info.data.category,'Error bars',chartFormat(info.value[1],visual.format)+' to '+chartFormat(info.value[2],visual.format)].join(' · ')},
    renderItem(params,api){
      const category=api.value(0),lower=api.value(1),upper=api.value(2);
      const a=api.coord(horizontal?[lower,category]:[category,lower]),b=api.coord(horizontal?[upper,category]:[category,upper]);
      const dimension=horizontal?1:0;
      if(bars){
        const layout=api.barLayout({count:series.length,barMaxWidth:60});
        const offset=layout?.[api.value(3)]?.offsetCenter || 0;
        a[dimension]+=offset;b[dimension]+=offset;
      }
      const line=(u,v)=>({type:'line',shape:{x1:u[0],y1:u[1],x2:v[0],y2:v[1]},style:{stroke:option.textStyle.color,lineWidth:1.5}});
      const cap=point=>{
        const start=point.slice(),end=point.slice();start[dimension]-=4;end[dimension]+=4;
        return line(start,end);
      };
      return {type:'group',children:[line(a,b),cap(a),cap(b)]};
    }});
}
if(typeof module!=='undefined')module.exports={validChartAppearance,validChartAnalytics,reportFacetKinds,reportFacetLimit};
