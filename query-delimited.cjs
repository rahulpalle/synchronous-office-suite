// Power Query uses separate options for recognizing quote characters and embedded newlines.
function splitFields(input,delimiter,{csv=true,quotedNewlines=true,quotesAnywhere=false,oneRow=false}={}){
  if(typeof input!=='string' || typeof delimiter!=='string' || !delimiter.length)throw Error('Choose a nonempty text delimiter.');
  const output=[];let row=[],value='',quoted=false,atStart=true;
  const text=oneRow?input:input.replace(/^\uFEFF/,'');
  for(let i=0;i<text.length;i++){
    const c=text[i],newline=!oneRow && (c==='\r'||c==='\n');
    if(newline && (!quoted||!quotedNewlines)){
      row.push(value);output.push(row);row=[];value='';quoted=false;atStart=true;
      if(c==='\r' && text[i+1]==='\n')i++;continue;
    }
    if(csv && c==='"' && (quoted||atStart||quotesAnywhere)){
      if(quoted && text[i+1]==='"'){value+='"';i++;}
      else quoted=!quoted;
      atStart=false;continue;
    }
    if(!quoted && text.startsWith(delimiter,i)){
      row.push(value);value='';atStart=true;i+=delimiter.length-1;continue;
    }
    value+=c;atStart=false;
  }
  if(quoted && quotedNewlines)throw Error('A quoted field is missing its closing quote.');
  if(oneRow || row.length || !atStart){row.push(value);output.push(row);}
  return output;
}

function registerDelimitedFunctions({register,builtins,fromRows,makeTable,table,requireCol,record,requiredFn,sequence,asText,isRecord,repeated,budget}){
  for(const [name,value] of Object.entries({'QuoteStyle.None':0,'QuoteStyle.Csv':1,'CsvStyle.QuoteAfterDelimiter':0,'CsvStyle.QuoteAlways':1,
    'ExtraValues.List':0,'ExtraValues.Error':1,'ExtraValues.Ignore':2,'TextEncoding.Utf8':65001}))builtins.set(name,value);
  function fit(values,width,extra,fallback){
    const result=Array.from({length:width},(_,i)=>i<values.length?values[i]:fallback);
    if(values.length>width){
      if(extra===1)throw Error('A row contains extra values.');
      if(extra===0 && width)result[width-1]=values.slice(width-1);
    }
    return result;
  }
  function extraValue(value){if(![0,1,2].includes(value))throw Error('Invalid ExtraValues option.');return value;}
  function quoteStyle(v){if(v!==0 && v!==1)throw Error('Invalid QuoteStyle option.');return v;}
  register('Csv.Document',1,5,(v,columns,delimiter,extra,encoding)=>{
    const options=isRecord(columns)?columns:{Columns:columns,Delimiter:delimiter,ExtraValues:extra,Encoding:encoding};
    if(options===columns && [delimiter,extra,encoding].some(x=>x!=null))throw Error('Specify CSV options in a record or as separate arguments.');
    if(Object.keys(options).some(k=>!['Columns','Delimiter','ExtraValues','Encoding','QuoteStyle','CsvStyle','IncludeByteOrderMark'].includes(k)))throw Error('Unknown CSV option.');
    if(options.Encoding!=null && options.Encoding!==65001)throw Error('This connector currently decodes UTF-8.');
    const text=asText(v);budget(text.length);
    const mode=quoteStyle(options.QuoteStyle ?? 1),style=options.CsvStyle ?? 0;
    if(style!==0 && style!==1)throw Error('Invalid CsvStyle option.');
    const rows=splitFields(text,options.Delimiter ?? ',',{quotedNewlines:mode===1,quotesAnywhere:style===1});
    const spec=options.Columns?.columns ?? options.Columns ?? rows.reduce((n,r)=>Math.max(n,r.length),0);
    const cols=Array.isArray(spec)?spec:repeated(spec,i=>'Column'+(i+1)),overflow=extraValue(options.ExtraValues ?? 2);
    budget(cols.length*rows.length);return fromRows(cols,rows.map(r=>fit(r,cols.length,overflow,null)));
  });
  register('Splitter.SplitTextByDelimiter',1,2,(delimiter,style=0)=>{
    quoteStyle(style);return text=>splitFields(text,delimiter,{csv:style===1,oneRow:true})[0];
  });
  register('Combiner.CombineTextByDelimiter',1,2,(delimiter,style=0)=>{
    quoteStyle(style);if(typeof delimiter!=='string')throw Error('Expected a text delimiter.');
    return values=>sequence(values).map(value=>{
      if(value===null)return '';if(typeof value!=='string')throw Error('Convert the selected columns to text before combining.');
      return style===1 && (value.includes(delimiter) || /["\r\n]/.test(value))?'"'+value.replace(/"/g,'""')+'"':value;
    }).join(delimiter);
  });
  register('Table.SplitColumn',3,6,(t,column,split,spec,fallback=null,extra=2)=>{
    requireCol(t,column);requiredFn(split);extraValue(extra);
    const rows=t.rows.map(row=>row[column]===null?[]:sequence(split(row[column])));
    const count=spec ?? rows.reduce((n,r)=>Math.max(n,r.length),1);
    const added=Array.isArray(count)?count:repeated(count,i=>column+'.'+(i+1));
    const cols=t.cols.flatMap(c=>c===column?added:[c]);budget(cols.length*rows.length);
    return makeTable(cols,t.rows.map((r,i)=>{const values=fit(rows[i],added.length,extra,fallback);
      return record([...Object.entries(r).filter(([k])=>k!==column),...added.map((key,j)=>[key,values[j]])]);}));
  });
  register('Table.CombineColumns',4,4,(t,columns,combine,target)=>{
    table(t);sequence(columns);if(!columns.length || new Set(columns).size!==columns.length)throw Error('Select each source column once.');
    columns.forEach(c=>requireCol(t,c));requiredFn(combine);
    const first=t.cols.find(c=>columns.includes(c)),cols=t.cols.flatMap(c=>c===first?[target]:columns.includes(c)?[]:[c]);
    return makeTable(cols,t.rows.map(r=>record(cols.map(c=>[c,c===target?combine(columns.map(k=>r[k])):r[c]]))));
  });
}
module.exports={registerDelimitedFunctions};
