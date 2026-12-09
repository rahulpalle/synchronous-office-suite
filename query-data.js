function queryRows(matrix,query){
  const headings=(matrix[0] || []).map(c=>String(c).trim());
  if(!headings.length || headings.includes('') || new Set(headings).size!==headings.length)throw Error('The feed needs unique, nonempty column names.');
  const columns=query.columns.length?query.columns:headings;
  const index=name=>{const i=headings.indexOf(name);if(i<0)throw Error('Missing source column: '+name);return i;};
  const indices=columns.map(index),filter=query.filter?index(query.filter):-1,sort=query.sort?index(query.sort):-1;
  let rows=matrix.slice(1);
  function type(value){
    const plain=typeof value==='string' && /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value) && value.replace(/\D/g,'').length<=15;
    return plain?Number(value):value;
  }
  function compare(a,b){
    const left=type(a),right=type(b);
    if(typeof left==='number' && typeof right==='number')return left-right;
    return String(left ?? '').localeCompare(String(right ?? ''),undefined,{sensitivity:'base'});
  }
  if(filter!==-1)rows=rows.filter(row=>{
    const val=String(row[filter] ?? ''),cmp=compare(val,query.value);
    return query.op==='Contains'?val.toLowerCase().includes(query.value.toLowerCase()):query.op==='Greater than'?cmp>0:query.op==='Less than'?cmp<0:cmp===0;});
  if(sort!==-1)rows.sort((a,b)=>compare(a[sort],b[sort])*(query.desc?-1:1));
  if(columns.length>16384 || rows.length>1048575 || (rows.length+1)*columns.length>1000000)throw Error('Query result exceeds the worksheet limit.');
  return [columns,...rows.map(row=>indices.map(i=>type(row[i]) ?? ''))];
}
function jsonRecordMatrix(records){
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
// The reader keeps at most one record between chunks, including quoted multiline fields.
function csvReader(delimiter,emit,maxChars=Infinity){
  let row=[],value='',quoted=false,closed=false,skipLF=false,first=true,chars=0;
  function end(){row.push(value);emit(row);row=[];value='';closed=false;chars=0;}
  return {
    write(chunk){
      if(!chunk)return;
      if(first){chunk=chunk.replace(/^\uFEFF/,'');first=false;}
      for(const char of chunk){
        if(skipLF){skipLF=false;if(char==='\n')continue;}
        if(++chars>maxChars)throw Error('A CSV record exceeds the import limit.');
        if(quoted){
          if(char==='"'){quoted=false;closed=true;}else value+=char;
        }else if(char==='"' && closed){value+='"';quoted=true;closed=false;}
        else if(char===delimiter){row.push(value);value='';closed=false;}
        else if(char==='\r' || char==='\n'){end();skipLF=char==='\r';}
        else if(char==='"' && !value){quoted=true;}
        else if(closed || char==='"')throw Error('Unexpected text around a quoted field.');
        else value+=char;
      }
    },
    finish(){
      if(quoted)throw Error('A quoted field is missing its closing quote.');
      if(row.length || value || closed)end();
    }
  };
}
function parseCSV(input,delimiter=','){
  const rows=[],reader=csvReader(delimiter,row=>rows.push(row));
  reader.write(input);reader.finish();
  if(!rows.some(row=>row.some(cell=>cell.trim())))throw Error('The CSV has no data.');
  return rows;
}
function validCSVGrouping(options){
  return options && typeof options.group==='string' && options.group.trim() && options.group.length<=500 &&
    ['Sum','Count','Average','Min','Max'].includes(options.operation) &&
    (options.operation==='Count' || typeof options.measure==='string' && options.measure.trim() && options.measure.length<=500);
}
async function readGroupedCSV(file,options,signal,byteLimit=Infinity){
  if(options && !validCSVGrouping(options))throw Error('Choose a category, calculation and applicable value field.');
  // The first pass reads just the header so that users can choose fields by name.
  const stream=file.stream().getReader(),decoder=new TextDecoder('utf-8',{fatal:true}),groups=new Map();
  let headings,groupIndex,measureIndex,count=0,bytes=0;
  const parse=csvReader(',',row=>{
    if(!row.some(v=>v.trim()))return;
    if(!headings){
      headings=row.map(v=>v.trim());
      if(headings.length>512 || headings.includes('') || new Set(headings).size!==headings.length)throw Error('Choose a CSV with up to 512 unique, named columns.');
      if(options){
        groupIndex=headings.indexOf(options.group);measureIndex=headings.indexOf(options.measure);
        if(groupIndex<0 || options.operation!=='Count' && measureIndex<0)throw Error('Choose a group and value field.');
      }
      return;
    }
    if(!options)return;
    if(row.length!==headings.length)throw Error('Record '+(count+2)+' has the wrong number of fields.');
    const key=row[groupIndex].trim(),operation=options.operation;
    const current=groups.get(key) || {n:0,total:0,min:Infinity,max:-Infinity};
    if(!groups.has(key) && groups.size>=10000)throw Error('Choose a field with at most 10,000 distinct groups.');
    count++;
    if(operation==='Count')current.n++;
    else if(row[measureIndex].trim()){
      const n=Number(row[measureIndex].trim());
      if(!Number.isFinite(n))throw Error('Non-numeric '+options.measure+' in record '+(count+1)+'.');
      current.n++;current.total+=n;current.min=Math.min(current.min,n);current.max=Math.max(current.max,n);
    }
    groups.set(key,current);
  },1024*1024);
  try{
    while(true){
      signal?.throwIfAborted();
      const {done,value}=await stream.read();
      if(done){parse.write(decoder.decode());parse.finish();break;}
      bytes+=value.byteLength;
      if(bytes>byteLimit)throw Error('The grouped feed exceeds 64 MiB.');
      parse.write(decoder.decode(value,{stream:true}));
      if(!options && headings)break;
    }
  }finally{await stream.cancel();stream.releaseLock();}
  if(!headings)throw Error('The CSV has no data.');
  if(!options)return headings;
  const {group,measure,operation}=options;
  const label=operation==='Count'?'Record count':operation+' of '+measure;
  return {count,matrix:[[group,label===group?label+' (value)':label],...[...groups].map(([key,v])=>[key,
    operation==='Count'?v.n:!v.n?null:operation==='Min'?v.min:operation==='Max'?v.max:operation==='Average'?v.total/v.n:v.total])]};
}

function reportFeedMatrix(source,text){
  if(source.format==='csv')return parseCSV(text);
  let records;
  try{records=JSON.parse(text);}catch{throw Error('This feed did not return valid JSON.');}
  if(Array.isArray(records) && !records.length && Array.isArray(source.feedFields) && source.feedFields.length){
    return [source.feedFields];
  }
  return jsonRecordMatrix(records);
}

// M may parse a nested document or non-standard delimiter before producing a table.
function queryFeedMatrix(source,text){
  if(source.m && /\b(?:Json|Csv)\.Document\s*\(/.test(source.m)){
    try{return reportFeedMatrix(source,text);}catch{return [[]];}
  }
  return reportFeedMatrix(source,text);
}

if(typeof module!=='undefined' && module.exports)module.exports={queryRows,jsonRecordMatrix,parseCSV,readGroupedCSV,validCSVGrouping,queryFeedMatrix};
