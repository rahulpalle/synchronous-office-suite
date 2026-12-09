const {parseQuery,compileQuery}=require('./query-language.cjs');
const {registerCalendarFunctions,formatDuration,temporalArithmetic}=require('./query-time.cjs');
const {registerDelimitedFunctions}=require('./query-delimited.cjs');
// M expressions run against a supplied table. Only explicitly registered operations are callable.
async function evaluatePowerQuery(script, matrix, feed, member, preview=false, worksheet=false) {
  const fail=message=>{throw Error(message);};
  const tableTag=Symbol('table'),typeTag=Symbol('type'),metaTag=Symbol('metadata');
  const primitiveValue=Symbol('primitive'),unwrap=v=>v!=null && Object.hasOwn(v,primitiveValue)?v[primitiveValue]:v;
  const ast=compileQuery(await parseQuery(script),member);
  let work=0;
  const budget=(n=1)=>{work+=n;if(work>10000000)fail('The query exceeds the calculation limit.');};
  const sequence=v=>Array.isArray(v)?v:fail('Expected an M list.');
  const record=pairs=>Object.assign(Object.create(null),Object.fromEntries(pairs));
  function makeTable(cols,rows){
    if(!cols.every(c=>typeof c==='string') || new Set(cols).size!==cols.length)fail('Table columns must have unique text names.');
    if(cols.length>16384 || rows.length>1048575 || (rows.length+1)*Math.max(1,cols.length)>1000000)fail('Query result exceeds the worksheet limit.');
    budget(rows.length);return {[tableTag]:true,cols,rows};
  }
  const table=v=>v?.[tableTag]?v:fail('Expected an M table.');
  function fromRows(cols,rows){
    const t=makeTable(cols,rows);
    t.rows=rows.map(r=>{if(!Array.isArray(r) || r.length>cols.length)fail('A row has more values than headings.');return record(cols.map((c,i)=>[c,r[i] ?? null]));});return t;
  }
  function requireCol(t,key){if(!table(t).cols.includes(key))fail('Missing column: '+key);return key;}
  function project(t,cols){sequence(cols).forEach(c=>requireCol(t,c));return makeTable(cols,t.rows.map(r=>record(cols.map(c=>[c,r[c]]))));}
  function selectKeys(existing,requested,missing,description){
    if(![0,1,2].includes(missing))fail('Invalid MissingField option.');
    return names(requested).filter(k=>{
      if(existing.includes(k))return true;
      if(missing===0)fail('Missing '+description+': '+k);
      return missing===2;
    });
  }
  function num(v){v=unwrap(v);return typeof v==='number'?v:fail('Expected a number. Use Number.From or change the column type.');}
  function logical(v){v=unwrap(v);return typeof v==='boolean'?v:fail('Expected a logical value.');}
  function cmp(a,b){if(a===b)return 0;if(a===null)return -1;if(b===null)return 1;if(a?.[whenTag] && a[whenTag]===b?.[whenTag])return Math.sign(a.ms-b.ms);if(typeof a!==typeof b)fail('Comparison requires matching types.');return a<b?-1:1;}
  function equalValue(a,b){
    a=unwrap(a);b=unwrap(b);budget();if(a===b)return true;
    if(a?.[whenTag])return a[whenTag]===b?.[whenTag] && a.ms===b.ms;
    if(Array.isArray(a))return Array.isArray(b) && a.length===b.length && a.every((v,i)=>equalValue(v,b[i]));
    if(isRecord(a)){const keys=Object.keys(a);return isRecord(b) && keys.length===Object.keys(b).length && keys.every(k=>Object.hasOwn(b,k)&&equalValue(a[k],b[k]));}
    if(a?.[tableTag])return b?.[tableTag]===true && equalValue([...a.cols].sort(),[...b.cols].sort()) && equalValue(a.rows,b.rows);
    return false;
  }
  const keyOf=v=>JSON.stringify(v,(_,x)=>x?.[whenTag]?[x[whenTag],x.ms]:isRecord(x)?Object.fromEntries(Object.keys(x).sort().map(k=>[k,x[k]])):x);
  const names=v=>typeof v==='string'?[v]:sequence(v);
  const requiredFn=v=>typeof v==='function'?v:fail('Expected a function.');
  const typed=new Set(['text','number','logical','any','Int64.Type','date','datetime','datetimezone','time','duration']);
  const whenTag=Symbol('temporal'),fixedNow=Date.now();
  function temporal(kind,ms,offset=0){
    if(!Number.isFinite(ms) || (kind!=='duration' && !Number.isFinite(new Date(ms).valueOf())))fail('Invalid date or time.');
    return {[whenTag]:kind,ms,offset};
  }
  function formatted(v){
    if(v[whenTag]==='duration')return formatDuration(v.ms);
    const iso=new Date(v.ms+v.offset*60000).toISOString();
    if(v[whenTag]==='datetimezone' && v.offset){
      const minutes=Math.abs(v.offset),pad=n=>String(n).padStart(2,'0');
      return iso.slice(0,-1)+(v.offset<0?'-':'+')+pad(Math.floor(minutes/60))+':'+pad(minutes%60);
    }
    return v[whenTag]==='date'?iso.slice(0,10):v[whenTag]==='time'?iso.slice(11,-1):v[whenTag]==='datetime'?iso.slice(0,-1):iso;
  }
  function isType(v,t){
    v=unwrap(v);
    if(t==='any')return true;if(v===null)return t==='null';if(t==='list')return Array.isArray(v);
    if(t==='record')return isRecord(v);if(t==='table')return Boolean(v?.[tableTag]);
    if(v?.[whenTag])return v[whenTag]===t;
    return ({text:'string',logical:'boolean',number:'number',function:'function'})[t]===typeof v;
  }
  function convert(v,t){if(!typed.has(t))fail('Unsupported column type: '+t);if(v===null || t==='any')return v;
    if(t==='text')return v?.[whenTag]?formatted(v):String(v);
    if(t==='duration')return builtins.get('Duration.From')(v);
    if(['date','datetime','datetimezone','time'].includes(t)){
      if(v?.[whenTag]===t)return v;
      const ms=v?.[whenTag] && v[whenTag]!=='duration'?v.ms+v.offset*60000:typeof v==='string'?Date.parse(t==='time'?'1970-01-01T'+v.replace(/Z$/,'')+'Z':v):NaN;
      return temporal(t,t==='date'?Math.floor(ms/86400000)*86400000:t==='time'?(ms%86400000+86400000)%86400000:ms);
    }
    if(t==='logical'){if(v===true || v===false)return v;if(/^true$/i.test(v))return true;if(/^false$/i.test(v))return false;fail('Cannot convert '+v+' to logical.');}
    const n=typeof v==='boolean'?Number(v):String(v).trim()!==''?Number(v):NaN;if(!Number.isFinite(n))fail('Cannot convert '+v+' to a number.');
    if(t==='Int64.Type' && !Number.isSafeInteger(n))fail('A whole number is required for Int64.Type.');return n;
  }
  const builtins=new Map();
  function register(name,min,max,fn){builtins.set(name,(...args)=>{
    if(args.length<min || args.length>max)fail(name+' expects '+(min===max?min:min+'–'+max)+' arguments.');return fn(...(name==='Value.Metadata'?args:args.map(unwrap)));
  });}
  register('#table',2,2,(c,r)=>fromRows(c?.columns || sequence(c),sequence(r)));
  const isRecord=v=>v && typeof v==='object' && Object.getPrototypeOf(v)===null;
  register('Table.FromRecords',1,2,(xs,keys)=>{
    sequence(xs);if(!xs.every(isRecord))fail('Expected a list of records.');
    const cols=keys===undefined?[...new Set(xs.flatMap(Object.keys))]:sequence(keys);
    makeTable(cols,xs);return makeTable(cols,xs.map(r=>record(cols.map(k=>[k,r[k] ?? null]))));
  });
  register('Table.ToRecords',1,1,t=>table(t).rows);
  register('Table.FromRows',1,2,(xs,cols)=>{sequence(xs);const width=xs.reduce((n,r)=>Math.max(n,sequence(r).length),0);return fromRows(cols ?? Array.from({length:width},(_,i)=>'Column'+(i+1)),xs);});
  register('Record.Field',2,2,(r,k)=>{if(!isRecord(r)||!Object.hasOwn(r,k))fail('Missing record field: '+k);return r[k];});
  register('Record.FieldOrDefault',2,3,(r,k,fallback=null)=>{if(!isRecord(r))fail('Expected a record.');return Object.hasOwn(r,k)?r[k]:fallback;});
  register('Table.SelectColumns',2,3,(t,c,missing=0)=>{
    const cols=selectKeys(table(t).cols,c,missing,'column');
    return makeTable(cols,t.rows.map(r=>record(cols.map(k=>[k,r[k] ?? null]))));
  });
  register('Table.RemoveColumns',2,3,(t,c,missing=0)=>{const omit=selectKeys(table(t).cols,c,missing,'column');return project(t,t.cols.filter(k=>!omit.includes(k)));});
  register('Table.ReorderColumns',2,2,(t,c)=>{
    sequence(c).forEach(k=>requireCol(t,k));let i=0;
    return project(t,table(t).cols.map(k=>c.includes(k)?c[i++]:k));
  });
  register('Table.SelectRows',2,2,(t,f)=>makeTable(table(t).cols,t.rows.filter(r=>{const keep=requiredFn(f)(r);return keep===null?false:logical(keep);})));
  register('Table.AddColumn',3,4,(t,k,f,annotation)=>{if(table(t).cols.includes(k))fail('Column already exists: '+k);
    return makeTable([...t.cols,k],t.rows.map(r=>record([...Object.entries(r),[k,requiredFn(f)(r)]])));});
  register('Table.TransformColumnTypes',2,2,(t,pairs)=>{
    const types=sequence(pairs).map(([k,v])=>[requireCol(t,k),v?.[typeTag]]);
    return makeTable(table(t).cols,t.rows.map(r=>record([...Object.entries(r),...types.map(([k,t])=>[k,convert(r[k],t)])])));
  });
  register('Table.TransformColumns',2,2,(t,ops)=>{ops=sequence(ops);if(typeof ops[0]==='string')ops=[ops];
    ops.forEach(([k,f])=>{requireCol(t,k);requiredFn(f);});
    return makeTable(table(t).cols,t.rows.map(r=>record([...Object.entries(r),...ops.map(([k,f])=>[k,f(r[k])])])));
  });
  register('Table.RenameColumns',2,2,(t,pairs)=>{
    pairs=sequence(pairs);if(typeof pairs[0]==='string')pairs=[pairs];let result=table(t);
    for(const [from,to] of pairs){requireCol(result,from);const cols=result.cols.map(k=>k===from?to:k);
      result=makeTable(cols,result.rows.map(r=>record(result.cols.map((k,i)=>[cols[i],r[k]]))));}return result;
  });
  register('Table.Sort',2,2,(t,criteria)=>{
    let rules=typeof criteria==='string'?[criteria]:sequence(criteria);
    if(rules.length===2 && typeof rules[0]==='string' && typeof rules[1]==='number')rules=[rules];
    rules=rules.map(x=>Array.isArray(x)?x:[x,0]);rules.forEach(([k,order])=>{requireCol(t,k);if(order!==0 && order!==1)fail('Invalid sort order.');});
    return makeTable(t.cols,[...t.rows].sort((a,b)=>{budget();for(const [k,order] of rules){const d=cmp(a[k],b[k]);if(d)return order===1?-d:d;}return 0;}));
  });
  register('Table.Distinct',1,2,(t,keys=table(t).cols)=>{keys=names(keys);keys.forEach(k=>requireCol(t,k));const seen=new Set();
    return makeTable(t.cols,t.rows.filter(r=>{const k=keyOf(keys.map(c=>r[c]));if(seen.has(k))return false;seen.add(k);return true;}));});
  register('Table.Group',3,3,(t,keys,aggregates)=>{
    keys=names(keys);keys.forEach(k=>requireCol(t,k));sequence(aggregates);const groups=new Map();
    for(const row of table(t).rows){const k=keyOf(keys.map(c=>row[c]));if(!groups.has(k))groups.set(k,[]);groups.get(k).push(row);}
    return makeTable([...keys,...aggregates.map(a=>a[0])],[...groups.values()].map(rows=>record([...keys.map(k=>[k,rows[0][k]]),
      ...aggregates.map(([name,fn])=>[name,requiredFn(fn)(makeTable(t.cols,rows))])])));
  });
  for(const direction of ['Down','Up'])register('Table.Fill'+direction,2,2,(t,columns)=>{
    const keys=names(columns);keys.forEach(k=>requireCol(t,k));const previous=new Map(),rows=new Array(t.rows.length);
    for(let n=0;n<rows.length;n++){const i=direction==='Down'?n:rows.length-1-n,row=record(Object.entries(t.rows[i]));
      for(const k of keys){if(row[k]!==null)previous.set(k,row[k]);else if(previous.has(k))row[k]=previous.get(k);}rows[i]=row;}
    return makeTable(t.cols,rows);
  });
  function unpivot(t,columns,attribute,value){
    const keys=names(columns);keys.forEach(k=>requireCol(t,k));const keep=t.cols.filter(k=>!keys.includes(k)),cols=[...keep,attribute,value],rows=[];
    for(const r of t.rows)for(const k of keys)if(r[k]!==null){budget(cols.length);if((1+rows.length)*cols.length>1000000)fail('Unpivoted table exceeds the worksheet limit.');
      rows.push(record([...keep.map(key=>[key,r[key]]),[attribute,k],[value,r[k]]]));}return makeTable(cols,rows);
  }
  register('Table.Unpivot',4,4,unpivot);
  register('Table.UnpivotOtherColumns',4,4,(t,keep,a,v)=>{keep=names(keep);keep.forEach(k=>requireCol(t,k));return unpivot(t,t.cols.filter(k=>!keep.includes(k)),a,v);});
  register('Table.Pivot',4,5,(t,values,attr,value,aggregate)=>{
    requireCol(t,attr);requireCol(t,value);sequence(values);if(aggregate!==undefined)requiredFn(aggregate);
    const keep=t.cols.filter(k=>k!==attr&&k!==value),cols=[...keep,...values],groups=new Map(),wanted=new Set(values);
    for(const r of t.rows){const key=keyOf(keep.map(k=>r[k]));if(!groups.has(key))groups.set(key,{row:r,cells:new Map()});
      if(wanted.has(r[attr])){const cells=groups.get(key).cells;if(!cells.has(r[attr]))cells.set(r[attr],[]);cells.get(r[attr]).push(r[value]);}}
    if((groups.size+1)*cols.length>1000000)fail('Pivoted table exceeds the worksheet limit.');
    return makeTable(cols,[...groups.values()].map(({row,cells})=>record([...keep.map(k=>[k,row[k]]),...values.map(k=>{
      const xs=cells.get(k);if(!xs)return [k,null];if(!aggregate && xs.length!==1)fail('Duplicate pivot values need an aggregation function.');return [k,aggregate?aggregate(xs):xs[0]];})])));
  });
  register('Table.Combine',1,1,ts=>{sequence(ts).forEach(table);const cols=[...new Set(ts.flatMap(t=>t.cols))];
    if((ts.reduce((n,t)=>n+t.rows.length,0)+1)*Math.max(1,cols.length)>1000000)fail('Combined table exceeds the worksheet limit.');
    return makeTable(cols,ts.flatMap(t=>t.rows.map(r=>record(cols.map(k=>[k,r[k] ?? null])))));});
  register('Table.NestedJoin',5,6,(left,lk,right,rk,name,kind=1)=>{
    lk=names(lk);rk=names(rk);lk.forEach(k=>requireCol(left,k));rk.forEach(k=>requireCol(right,k));
    if(lk.length!==rk.length || ![0,1].includes(kind))fail('Use matching keys and Inner or LeftOuter joins.');
    const index=new Map();for(const r of right.rows){const k=keyOf(rk.map(c=>r[c]));if(!index.has(k))index.set(k,[]);index.get(k).push(r);}
    const rows=[];for(const r of left.rows){const match=index.get(keyOf(lk.map(c=>r[c]))) || [];if(match.length || kind===1)rows.push(record([...Object.entries(r),[name,makeTable(right.cols,match)]]));}
    return makeTable([...left.cols,name],rows);
  });
  register('Table.ExpandTableColumn',3,4,(t,field,cols,out=cols)=>{
    requireCol(t,field);sequence(cols);sequence(out);if(cols.length!==out.length)fail('Each expanded column needs a name.');
    const keep=t.cols.filter(k=>k!==field),rows=[],headings=t.cols.flatMap(k=>k===field?out:[k]);
    for(const r of t.rows){const nested=table(r[field]);cols.forEach(c=>requireCol(nested,c));
      for(const child of nested.rows.length?nested.rows:[null]){budget(headings.length);if((rows.length+1)*headings.length>1000000)fail('Expanded result exceeds the worksheet limit.');
        rows.push(record([...keep.map(k=>[k,r[k]]),...cols.map((k,i)=>[out[i],child?.[k] ?? null])]));}}
    return makeTable(headings,rows);
  });
  for(const [key,method,def] of [['FirstN','first',1],['Skip','skip',1],['LastN','last',1]])register('Table.'+key,1,2,(t,n=def)=>{
    if(!Number.isSafeInteger(n)||n<0)fail('Use a nonnegative row count.');return makeTable(table(t).cols,method==='skip'?t.rows.slice(n):method==='last'?t.rows.slice(Math.max(0,t.rows.length-n)):t.rows.slice(0,n));});
  register('Table.RowCount',1,1,t=>table(t).rows.length);register('Table.ColumnNames',1,1,t=>table(t).cols);
  register('Table.Column',2,2,(t,c)=>{requireCol(t,c);return t.rows.map(r=>r[c]);});
  register('Table.AddIndexColumn',2,5,(t,k,start=0,inc=1)=>makeTable([...table(t).cols,k],t.rows.map((r,i)=>record([...Object.entries(r),[k,num(start)+i*num(inc)]]))));
  for(const [key,fn] of Object.entries({Upper:s=>s.toUpperCase(),Lower:s=>s.toLowerCase(),Trim:s=>s.trim(),Length:s=>s.length}))register('Text.'+key,1,1,s=>s===null?null:typeof s==='string'?fn(s):fail('Expected text.'));
  for(const [key,fn] of Object.entries({Contains:(s,x)=>s.includes(x),StartsWith:(s,x)=>s.startsWith(x),EndsWith:(s,x)=>s.endsWith(x)}))register('Text.'+key,fn.length,fn.length,(s,...args)=>s===null?null:fn(s,...args));
  register('Text.Replace',3,3,(s,x,y)=>{
    if(s===null)return null;if(![s,x,y].every(v=>typeof v==='string'))fail('Text.Replace expects text.');
    if(!x)return s;let n=0,pos=0;while((pos=s.indexOf(x,pos))!==-1){n++;pos+=x.length;}
    const length=s.length+n*(y.length-x.length);if(length>32767)fail('Text exceeds the worksheet cell limit.');
    budget(length);return s.split(x).join(y);
  });
  register('Text.From',1,1,v=>convert(v,'text'));register('Number.From',1,1,v=>convert(v,'number'));
  register('List.Count',1,1,v=>sequence(v).length);register('List.Transform',2,2,(v,f)=>sequence(v).map(x=>requiredFn(f)(x)));
  for(const k of ['Sum','Average','Min','Max'])register('List.'+k,1,1,v=>{const list=sequence(v).filter(x=>x!==null);if(!list.length)return null;
    if(k==='Min'||k==='Max')return list.reduce((a,b)=>(k==='Min'?cmp(a,b)<=0:cmp(a,b)>=0)?a:b);
    const sum=list.reduce((a,b)=>a+num(b),0);return k==='Sum'?sum:sum/list.length;});
  for(const [k,v] of Object.entries({'Order.Ascending':0,'Order.Descending':1,'JoinKind.Inner':0,'JoinKind.LeftOuter':1,'JoinKind.RightOuter':2,'JoinKind.FullOuter':3,'JoinKind.LeftAnti':4,'JoinKind.RightAnti':5,'JoinKind.LeftSemi':6,'JoinKind.RightSemi':7,'Int64.Type':{[typeTag]:'Int64.Type'}}))builtins.set(k,v);
  for(const [i,name] of ['Error','Ignore','UseNull'].entries())builtins.set('MissingField.'+name,i);
  function repeated(count,fn){
    if(!Number.isSafeInteger(count)||count<0||count>1000000)fail('The list exceeds the calculation limit.');
    budget(count);return Array.from({length:count},(_,i)=>fn(i));
  }
  register('List.Numbers',2,3,(start,n,step=1)=>repeated(n,i=>num(start)+i*num(step)));
  register('List.Repeat',2,2,(xs,n)=>{sequence(xs);return repeated(xs.length*n,i=>xs[i%xs.length]);});
  register('List.Accumulate',3,3,(xs,seed,fn)=>sequence(xs).reduce((state,x)=>requiredFn(fn)(state,x),seed));
  register('List.Generate',3,4,(start,test,next,selector=x=>x)=>{
    const values=[];for(let x=requiredFn(start)();logical(requiredFn(test)(x));x=requiredFn(next)(x)){
      budget(8);if(values.length>=1000000)fail('The list exceeds the calculation limit.');values.push(requiredFn(selector)(x));
    }return values;
  });
  register('List.Select',2,2,(xs,fn)=>sequence(xs).filter(x=>logical(requiredFn(fn)(x))));
  register('List.Combine',1,1,lists=>{let count=0;for(const xs of sequence(lists))count+=sequence(xs).length;budget(count);return lists.flat();});
  register('List.RemoveNulls',1,1,xs=>sequence(xs).filter(x=>x!==null));
  register('List.Reverse',1,1,xs=>[...sequence(xs)].reverse());
  register('List.IsEmpty',1,1,xs=>!sequence(xs).length);
  register('List.Distinct',1,1,xs=>{const seen=new Set();return sequence(xs).filter(x=>{const key=keyOf(x);if(seen.has(key))return false;seen.add(key);return true;});});
  register('List.Contains',2,2,(xs,x)=>sequence(xs).some(v=>keyOf(v)===keyOf(x)));
  register('List.Sort',1,2,(xs,order=0)=>[...sequence(xs)].sort(typeof order==='function'?order:(a,b)=>cmp(a,b)*(order===1?-1:1)));
  for(const end of ['First','Last'])register('List.'+end,1,2,(xs,fallback=null)=>sequence(xs).length?xs[end==='First'?0:xs.length-1]:fallback);
  register('List.Positions',1,1,xs=>repeated(sequence(xs).length,i=>i));
  register('List.Zip',1,1,xs=>{const lists=sequence(xs).map(sequence);const length=lists.reduce((n,x)=>Math.max(n,x.length),0);budget(length*lists.length);return repeated(length,i=>lists.map(x=>x[i] ?? null));});
  register('Text.Split',2,2,(s,d)=>String(s).split(d));
  register('Text.Combine',1,2,(xs,sep='')=>{const strings=sequence(xs).filter(x=>x!==null);if(!strings.every(x=>typeof x==='string'))fail('Expected a list of texts.');
    budget(strings.reduce((n,x)=>n+x.length,0)+Math.max(0,strings.length-1)*sep.length);return strings.join(sep);});
  register('Text.Start',2,2,(s,n)=>s===null?null:s.slice(0,n));
  register('Text.End',2,2,(s,n)=>s===null?null:s.slice(Math.max(0,s.length-n)));
  register('Text.Middle',2,3,(s,start,n)=>s===null?null:s.slice(start,n===undefined?undefined:start+n));
  register('Text.BeforeDelimiter',2,2,(s,d)=>s===null?null:s.split(d)[0]);
  register('Text.AfterDelimiter',2,2,(s,d)=>s===null?null:s.includes(d)?s.slice(s.indexOf(d)+d.length):'');
  for(const [k,fn] of Object.entries({Abs:Math.abs,Sqrt:Math.sqrt,Sign:Math.sign,Exp:Math.exp,Log10:Math.log10}))register('Number.'+k,1,1,v=>v===null?null:fn(num(v)));
  register('Number.Power',2,2,(a,b)=>a===null?null:num(a)**num(b));
  register('Number.Mod',2,2,(a,b)=>a===null?null:num(a)%num(b));
  for(const [k,fn] of [['RoundUp',Math.ceil],['RoundDown',Math.floor],['Round',x=>{const i=Math.floor(x);return x-i===0.5?(i%2===0?i:i+1):Math.round(x);}]])
    register('Number.'+k,1,2,(v,n=0)=>v===null?null:fn(num(v)*10**n)/10**n);
  register('Number.FromText',1,1,s=>convert(s,'number'));
  register('Record.FieldNames',1,1,r=>Object.keys(r));
  register('Record.FieldValues',1,1,r=>Object.values(r));
  register('Record.HasFields',2,2,(r,keys)=>names(keys).every(k=>Object.hasOwn(r,k)));
  register('Record.AddField',3,3,(r,k,v)=>{if(Object.hasOwn(r,k))fail('Field already exists.');return record([...Object.entries(r),[k,v]]);});
  register('Table.ToRows',1,1,t=>table(t).rows.map(r=>t.cols.map(c=>r[c])));
  register('Table.ToColumns',1,1,t=>table(t).cols.map(c=>t.rows.map(r=>r[c])));
  register('Table.FromColumns',1,2,(lists,cols)=>{const arrays=sequence(lists).map(sequence);const width=arrays.length,n=arrays.reduce((max,c)=>Math.max(max,c.length),0);
    budget(width*n);return fromRows(cols?.columns || cols || repeated(width,i=>'Column'+(i+1)),repeated(n,i=>arrays.map(c=>c[i] ?? null)));});
  register('Table.HasColumns',2,2,(t,cols)=>names(cols).every(k=>table(t).cols.includes(k)));
  register('Table.IsEmpty',1,1,t=>!table(t).rows.length);
  register('Table.ColumnCount',1,1,t=>table(t).cols.length);
  register('Table.Buffer',1,1,table);
  register('Table.ReverseRows',1,1,t=>makeTable(table(t).cols,[...t.rows].reverse()));
  register('Table.Range',2,3,(t,offset,count)=>makeTable(table(t).cols,t.rows.slice(offset,count===undefined?undefined:offset+count)));
  register('Table.PromoteHeaders',1,2,(t,options)=>{table(t);if(!t.rows.length)return t;const used=new Set();
    const cols=t.cols.map((k,i)=>{const v=t.rows[0][k];let base=typeof v==='string'||typeof v==='number'||(v!=null&&options?.PromoteAllScalars)?String(v):'Column'+(i+1),name=base,suffix=1;
      while(used.has(name))name=base+'_'+suffix++;used.add(name);return name;});
    return fromRows(cols,t.rows.slice(1).map(r=>t.cols.map(k=>r[k])));});
  register('Table.ExpandRecordColumn',3,4,(t,col,fields,out=fields)=>{
    requireCol(t,col);sequence(fields);if(fields.length!==sequence(out).length)fail('Each field needs an output name.');
    const cols=t.cols.flatMap(c=>c===col?out:[c]);return makeTable(cols,t.rows.map(r=>record([...Object.entries(r).filter(([k])=>k!==col),...fields.map((k,i)=>[out[i],r[col]?.[k] ?? null])])));});
  register('Table.ExpandListColumn',2,2,(t,col)=>{requireCol(t,col);const rows=[];for(const r of t.rows)for(const v of sequence(r[col] ?? [null])){budget(t.cols.length);rows.push(record([...Object.entries(r),[col,v]]));}return makeTable(t.cols,rows);});
  function calendarValue(kind,y,m,d,h=0,min=0,sec=0){
    if(![y,m,d,h,min].every(Number.isInteger) || y<1 || y>9999 || m<1 || m>12 || d<1 || h<0 || h>=24 || min<0 || min>=60 || !(sec>=0 && sec<60))fail('Invalid date or time.');
    const value=new Date(0);value.setUTCFullYear(y,m-1,d);value.setUTCHours(h,min,Math.floor(sec),Math.round(sec%1*1000));
    if(value.getUTCMonth()!==m-1)fail('Invalid day of month.');return temporal(kind,+value);
  }
  register('#date',3,3,(y,m,d)=>calendarValue('date',y,m,d));
  register('#datetime',6,6,(...args)=>calendarValue('datetime',...args));
  register('#time',3,3,(h,m,s)=>calendarValue('time',1970,1,1,h,m,s));
  register('DateTimeZone.UtcNow',0,0,()=>temporal('datetimezone',Date.now()));
  register('DateTimeZone.FixedUtcNow',0,0,()=>temporal('datetimezone',fixedNow));
  register('Date.From',1,1,v=>convert(v,'date'));register('Date.FromText',1,1,v=>convert(v,'date'));
  register('DateTime.From',1,1,v=>convert(v,'datetime'));register('Time.From',1,1,v=>convert(v,'time'));
  register('Date.ToText',1,1,v=>convert(v,'text'));
  for(const [name,fn] of [['Year',d=>d.getUTCFullYear()],['Month',d=>d.getUTCMonth()+1],['Day',d=>d.getUTCDate()],['QuarterOfYear',d=>1+Math.floor(d.getUTCMonth()/3)]])
    register('Date.'+name,1,1,v=>v===null?null:fn(new Date(convert(v,'date').ms)));
  registerCalendarFunctions({register,temporal,kindOf:v=>v?.[whenTag],num,calendarValue,repeated,fail,builtins});
  register('Value.Metadata',1,1,v=>v?.[metaTag] || record([]));
  register('Value.Is',2,2,(v,t)=>isType(v,t?.[typeTag]));
  register('Table.Join',4,5,(left,lk,right,rk,kind=0)=>{
    lk=names(lk);rk=names(rk);lk.forEach(k=>requireCol(left,k));rk.forEach(k=>requireCol(right,k));
    if(lk.length!==rk.length || ![0,1,2,3,4,5,6,7].includes(kind))fail('Choose matching join keys and a valid join kind.');
    const leftIndex=new Set(left.rows.map(r=>keyOf(lk.map(k=>r[k]))));
    const rightIndex=new Map();for(const row of right.rows){const key=keyOf(rk.map(k=>row[k]));if(!rightIndex.has(key))rightIndex.set(key,[]);rightIndex.get(key).push(row);}
    if(kind>=4){
      const leftSide=kind===4||kind===6,tab=leftSide?left:right,keys=leftSide?lk:rk,index=leftSide?rightIndex:leftIndex;
      return makeTable(tab.cols,tab.rows.filter(r=>index.has(keyOf(keys.map(k=>r[k])))===(kind>=6)));
    }
    const extra=right.cols.filter(c=>!left.cols.includes(c));
    if(right.cols.some(c=>left.cols.includes(c) && !(lk.includes(c) && rk[lk.indexOf(c)]===c)))fail('Rename overlapping non-key columns before joining.');
    const cols=[...left.cols,...extra],rows=[];
    function emit(l,r){budget(cols.length);rows.push(record(cols.map(k=>[k,l && Object.hasOwn(l,k)?l[k]:r?.[k] ?? null])));}
    for(const row of left.rows){
      const hits=rightIndex.get(keyOf(lk.map(k=>row[k])));
      if(hits)for(const hit of hits)emit(row,hit);else if(kind===1||kind===3)emit(row,null);
    }
    if(kind===2||kind===3)for(const row of right.rows)if(!leftIndex.has(keyOf(rk.map(k=>row[k]))))emit(null,row);
    return makeTable(cols,rows);
  });
  register('Table.ReplaceValue',5,5,(t,oldValue,newValue,replacer,cols)=>{
    names(cols).forEach(c=>requireCol(t,c));requiredFn(replacer);
    return makeTable(t.cols,t.rows.map(r=>{
      const old=typeof oldValue==='function'?oldValue(r):oldValue,fresh=typeof newValue==='function'?newValue(r):newValue;
      return record(t.cols.map(k=>[k,cols.includes(k)?replacer(r[k],old,fresh):r[k]]));
    }));
  });
  register('Replacer.ReplaceValue',3,3,(v,old,fresh)=>equalValue(v,old)?fresh:v);
  register('Replacer.ReplaceText',3,3,(v,old,fresh)=>builtins.get('Text.Replace')(v,old,fresh));
  register('Table.Transpose',1,2,(t,cols)=>{
    const records=builtins.get('Table.ToRows')(t);return builtins.get('Table.FromColumns')(records,cols);
  });
  register('Table.DemoteHeaders',1,1,t=>fromRows(table(t).cols.map((_,i)=>'Column'+(i+1)),[t.cols,...t.rows.map(r=>t.cols.map(k=>r[k]))]));
  register('Table.InsertRows',3,3,(t,offset,values)=>{
    if(!Number.isInteger(offset)||offset<0||offset>table(t).rows.length)fail('Invalid row offset.');
    const rows=sequence(values);if(!rows.every(r=>isRecord(r) && t.cols.every(c=>Object.hasOwn(r,c)) && Object.keys(r).length===t.cols.length))fail('Inserted rows must match the table columns.');
    return makeTable(t.cols,[...t.rows.slice(0,offset),...rows,...t.rows.slice(offset)]);
  });
  register('Table.RemoveRows',2,3,(t,offset,count=1)=>makeTable(table(t).cols,[...t.rows.slice(0,offset),...t.rows.slice(offset+count)]));
  register('Table.ToList',1,2,(t,combine)=>builtins.get('Table.ToRows')(t).map(combine===undefined?xs=>xs.join(','):requiredFn(combine)));
  register('Record.ToTable',1,1,r=>fromRows(['Name','Value'],Object.entries(r)));
  register('Record.FromTable',1,1,t=>{requireCol(t,'Name');requireCol(t,'Value');return record(t.rows.map(r=>[r.Name,r.Value]));});
  register('Record.FromList',2,2,(v,k)=>{if(sequence(v).length!==sequence(k).length)fail('Each field needs a value.');return record(k.map((name,i)=>[name,v[i]]));});
  register('Record.Combine',1,1,xs=>record(sequence(xs).flatMap(r=>Object.entries(r))));
  register('Record.SelectFields',2,3,(r,keys,missing=0)=>record(selectKeys(Object.keys(r),keys,missing,'field').map(k=>[k,r[k] ?? null])));
  register('Record.RemoveFields',2,3,(r,keys,missing=0)=>{const omit=selectKeys(Object.keys(r),keys,missing,'field');return record(Object.entries(r).filter(([k])=>!omit.includes(k)));});
  function toM(value){
    budget();
    if(Array.isArray(value))return value.map(toM);
    if(value && typeof value==='object')return record(Object.entries(value).map(([k,v])=>[k,toM(v)]));
    return value;
  }
  const binaryTag=Symbol('binary');
  const asText=v=>typeof v==='string'?v:typeof v?.[binaryTag]==='string'?v[binaryTag]:fail('Expected text or binary.');
  register('Web.Contents',1,1,url=>{
    if(!feed || url!==feed.url)fail('Select the matching Web feed URL to read it with Web.Contents.');
    return {[binaryTag]:feed.text};
  });
  register('Json.Document',1,1,v=>toM(JSON.parse(asText(v))));
  register('Text.ToBinary',1,1,v=>({[binaryTag]:asText(v)}));
  register('Text.FromBinary',1,1,v=>asText(v));
  registerDelimitedFunctions({register,builtins,fromRows,makeTable,table,requireCol,record,requiredFn,sequence,asText,isRecord,repeated,budget});
  const workbookFile=Symbol('selected Excel workbook');
  const cellValue=v=>v instanceof Date?temporal('datetime',+v):v;
  function inputTable(columns,rows){return fromRows(columns,rows.map(row=>row.map(cellValue)));}
  register('File.Contents',1,1,path=>{
    if(typeof path!=='string' || !Array.isArray(feed?.workbookSheets))fail('Select the source workbook in the workspace to use File.Contents.');
    const basename=s=>s.replace(/\\/g,'/').split('/').pop().toLowerCase();
    if(basename(path)!==basename(feed.sourceName))fail('Choose the referenced workbook or set its source filename in M.');
    return {[workbookFile]:true};
  });
  register('Excel.Workbook',1,3,(file,headers=false,delayTypes=false)=>{
    if(!file?.[workbookFile])fail('Use File.Contents with the selected source workbook.');
    if(isRecord(headers)){
      if(Object.keys(headers).some(k=>!['UseHeaders','DelayTypes','InferSheetDimensions'].includes(k)))fail('Unknown Excel.Workbook option.');
      delayTypes=headers.DelayTypes ?? delayTypes;headers=headers.UseHeaders ?? false;
    }
    if(headers!=null && typeof headers!=='boolean' || delayTypes!=null && typeof delayTypes!=='boolean')fail('Choose logical options for Excel.Workbook.');
    function entry(name,kind,hidden,get){
      const row=record([['Name',name],['Item',name],['Kind',kind],['Hidden',hidden]]);
      Object.defineProperty(row,'Data',{enumerable:true,configurable:true,get(){
        const data=get();Object.defineProperty(row,'Data',{value:data,enumerable:true});return data;
      }});return row;
    }
    const items=feed.workbookSheets.map(s=>entry(s.name,'Sheet',s.hidden,()=>{
      const width=s.rows.reduce((n,r)=>Math.max(n,r.length),0);
      const data=inputTable(repeated(width,i=>'Column'+(i+1)),s.rows);
      return headers?builtins.get('Table.PromoteHeaders')(data):data;
    }));
    for(const t of feed.workbookTables || [])items.push(entry(t.name,t.kind || 'Table',false,()=>inputTable(t.columns,t.rows)));
    return makeTable(['Name','Data','Item','Kind','Hidden'],items);
  });
  register('Excel.CurrentWorkbook',0,0,()=>{
    if(!Array.isArray(feed?.workbookTables))fail('Choose a workspace workbook to read its tables and named ranges.');
    return fromRows(['Content','Name'],feed.workbookTables.map(({name,columns,rows})=>[inputTable(columns,rows),name]));
  });
  builtins.set('#sections',record([]));
  builtins.set('#shared',record([...builtins]));
  let sourceTable;
  function resolveName(key){
    if(key==='Source')return sourceTable ??= fromRows(matrix[0] || [],matrix.slice(1));
    if(builtins.has(key))return builtins.get(key);
    return fail('Unknown M name: '+key);
  }
  function lazyBindings(entries,parent){
    const fields=record([]),evaluating=new Set();
    for(const [key,expression] of entries){
      if(Object.hasOwn(fields,key))fail('Duplicate field: '+key);
      Object.defineProperty(fields,key,{enumerable:true,configurable:true,get(){
        if(evaluating.has(key))fail('Circular reference: '+key);
        evaluating.add(key);
        try{
          const value=run(expression,(k,inclusive)=>Object.hasOwn(fields,k) && (k!==key || inclusive)?fields[k]:parent(k,inclusive));
          Object.defineProperty(fields,key,{value,enumerable:true});
          return value;
        }finally{evaluating.delete(key);}
      }});
    }
    return fields;
  }
  function run(node,lookup){
    budget();const [kind,a,b,c,d]=node,ev=n=>run(n,lookup);
    switch(kind){
      case 'type':return {[typeTag]:a.t,descriptor:a,columns:a.fields?.map(f=>f.key)};
      case 'metadata':{const value=ev(a),meta=ev(b);if(!isRecord(meta))fail('Metadata must be a record.');
        if(value && typeof value==='object'){const copy=Array.isArray(value)?value.slice():Object.assign(Object.create(Object.getPrototypeOf(value)),value);Object.defineProperty(copy,metaTag,{value:meta});return copy;}return {[primitiveValue]:value,[metaTag]:meta};}
      case 'const':return a;
      case 'var':return lookup(a,b);
      case 'fn':return (...args)=>{if(args.length>a.length || a.slice(args.length).some(p=>!p.optional))fail('Incorrect number of arguments.');
        function checked(v,type){if(type && !(type.nullable && v===null) && !isType(v,type.t))fail('Function requires '+type.t+'.');return v;}
        const scope=new Map(a.map((p,i)=>[p.key,i<args.length?checked(args[i],p.type):null]));return checked(run(b,(k,inc)=>scope.has(k)?scope.get(k):lookup(k,inc)),c);};
      case 'let':{const fields=lazyBindings(a,lookup);return run(b,(k,inc)=>Object.hasOwn(fields,k)?fields[k]:lookup(k,inc));}
      case 'section':{
        const fields=lazyBindings(a,lookup),shared=record([...builtins].filter(([k])=>!k.startsWith('#shared')));
        for(const key of b)Object.defineProperty(shared,key,{enumerable:true,get:()=>fields[key]});
        builtins.set('#shared',shared);builtins.set('#sections',record([[c,fields]]));
        return fields[d];
      }
      case 'if':return logical(ev(a))?ev(b):ev(c);
      case 'error':{const v=ev(a);throw Object.assign(Error(isRecord(v)?String(v.Message):String(v)),{details:v});}
      case 'try':try{const v=ev(a);return b?v:record([['HasError',false],['Value',v]]);}
        catch(error){if(work>10000000)throw error;const detail=isRecord(error.details)?error.details:record([['Reason','Expression.Error'],['Message',error.message],['Detail',null]]);
          if(!b)return record([['HasError',true],['Error',detail]]);if(c){const handler=ev(b);return b[0]==='fn' && !b[1].length?handler():handler(detail);}return ev(b);}
      case 'range':{const low=num(ev(a)),high=num(ev(b));if(!Number.isSafeInteger(low) || !Number.isSafeInteger(high))fail('Use whole numbers for a range.');
        return repeated(Math.max(0,high-low+1),i=>low+i);}
      case 'list':{
        const result=[];
        for(const item of a){
          if(item[0]==='range'){for(const value of ev(item))result.push(value);continue;}
          const i=result.length;
          Object.defineProperty(result,i,{enumerable:true,configurable:true,get(){
            const value=ev(item);Object.defineProperty(result,i,{value,enumerable:true});return value;
          }});
        }return result;
      }
      case 'record':return lazyBindings(a,lookup);
      case 'call':return requiredFn(ev(a))(...b.map(ev));
      case 'project':{const obj=ev(a);if(obj?.[tableTag])return project(obj,b);
        if(!isRecord(obj))fail('Expected a record.');return record(b.map(k=>{if(!c && !Object.hasOwn(obj,k))fail('Missing field: '+k);return [k,obj[k] ?? null];}));}
      case 'field':{const obj=ev(a);if(obj?.[tableTag]){requireCol(obj,b);return obj.rows.map(r=>r[b]);}
        if(obj && typeof obj==='object' && Object.getPrototypeOf(obj)===null && Object.hasOwn(obj,b))return obj[b];if(c)return null;fail('Missing field: '+b);break;}
      case 'item':{const obj=ev(a),xs=obj?.[tableTag]?obj.rows:sequence(obj),ix=ev(b);if(obj?.[tableTag] && isRecord(ix)){
          const fields=Object.keys(ix);fields.forEach(k=>requireCol(obj,k));let match;
          for(const row of xs){budget(fields.length+1);if(fields.every(k=>equalValue(row[k],ix[k]))){if(match)fail('Row selector matched more than one row.');match=row;}}
          if(match)return match;if(c)return null;fail('No row matches the selector.');}
        if(Number.isSafeInteger(ix) && ix>=0 && ix<xs.length)return xs[ix];if(c)return null;fail('Item index is outside the collection.');break;}
      case 'not':{const v=ev(a);return v===null?null:!logical(v);}
      case 'positive':return num(ev(a));
      case 'neg':{const v=unwrap(ev(a));return v?.[whenTag]==='duration'?temporal('duration',-v.ms):v===null?null:-num(v);}
      case 'typecheck':{const v=ev(b),matches=(d && v===null)||isType(v,c);return a==='is'?matches:matches?v:fail('Value does not match '+c+'.');}
      case 'op':{const x=unwrap(ev(b));if(a==='??')return x ?? ev(c);if(a==='and'||a==='or'){
          if(x!==null)logical(x);if(a==='and' && x===false || a==='or' && x===true)return x;
          const y=unwrap(ev(c));if(y!==null)logical(y);if(x===null)return a==='and'&&y===false?false:a==='or'&&y===true?true:null;return y;
        }const y=unwrap(ev(c));
        if(a==='=' || a==='<>'){const equal=equalValue(x,y);return a==='='?equal:!equal;}
        if(['<','<=','>','>='].includes(a)){if(x===null || y===null)return null;const n=cmp(x,y);return {'<':n<0,'<=':n<=0,'>':n>0,'>=':n>=0}[a];}
        if(a==='&'){if(typeof x==='string' && typeof y==='string'){budget(x.length+y.length);if(x.length+y.length>32767)fail('Text exceeds the worksheet cell limit.');return x+y;}if(Array.isArray(x)&&Array.isArray(y)){budget(x.length+y.length);return x.concat(y);}if(isRecord(x)&&isRecord(y))return record([...Object.entries(x),...Object.entries(y)]);if(x?.[tableTag] && y?.[tableTag])return builtins.get('Table.Combine')([x,y]);if(x===null||y===null)return null;fail('Use & with compatible values.');}
        if(x===null||y===null)return null;
        if(x?.[whenTag] || y?.[whenTag])return temporalArithmetic(a,x,y,v=>v?.[whenTag],temporal);
        num(x);num(y);return a==='+'?x+y:a==='-'?x-y:a==='*'?x*y:x/y;}
    }
  }
  const result=unwrap(run(ast,resolveName));
  let output;
  if(result?.[tableTag])output=result;
  else if(isRecord(result))output=makeTable(Object.keys(result),[result]);
  else if(Array.isArray(result)){
    output=result.length && result.every(isRecord)?builtins.get('Table.FromRecords')(result):fromRows(['Value'],result.map(value=>[value]));
  }else{
    if(typeof result==='function')fail('This query returns a function. Invoke it with its arguments to load a worksheet.');
    output=fromRows(['Value'],[[result]]);
  }
  const nested=new Map();
  function cell(value,k){
    const v=unwrap(value);
    if(v?.[whenTag]){
      if(worksheet && !preview && v[whenTag]!=='datetimezone')return {temporal:v[whenTag],ms:v.ms};
      return formatted(v);
    }
    if(typeof v==='string'){if(v.length>32767)fail('Text exceeds the worksheet cell limit.');budget(v.length);}
    if(v===null || typeof v==='string' || typeof v==='boolean' || Number.isFinite(v))return v;
    if(preview){
      const kind=v?.[tableTag]?'Table':isRecord(v)?'Record':Array.isArray(v)?'List':null;
      if(kind){
        const fields=kind==='Table'?v.cols:kind==='Record'?Object.keys(v):[];
        const column=nested.get(k) || {name:k,kind,fields:new Set()};
        if(column.kind!==kind)column.kind='Mixed';
        for(const field of fields)column.fields.add(field);
        nested.set(k,column);
        return kind+' ('+(kind==='Table'?v.rows.length:kind==='List'?v.length:fields.length)+')';
      }
    }
    fail('Column '+k+' must contain worksheet values. Expand nested columns before loading.');
  }
  const rows=[output.cols,...(preview?output.rows.slice(0,10):output.rows).map(r=>output.cols.map(k=>cell(r[k],k)))];
  if(!preview)return rows;
  return {rows,count:output.rows.length,nested:result?.[tableTag]?[...nested.values()].filter(c=>c.kind!=='Mixed').map(c=>({...c,fields:[...c.fields]})):[]};
}

module.exports={evaluatePowerQuery};
