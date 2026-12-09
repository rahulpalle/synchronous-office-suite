// Change specific OOXML parts without reserializing unrelated workbook or presentation data.
async function editableOfficePackage(blob){
  const archive=await readOfficeArchive(blob),parts=Object.create(null);
  for(const name of archive.names){
    const data=await archive.read(name,12*1024*1024);
    if(!data)throw Error('This package exceeds the 12 MB editing limit.');
    parts[name]=new Uint8Array(await data.arrayBuffer());
  }
  const decoder=new TextDecoder(),encoder=new TextEncoder(),serializer=new XMLSerializer();
  const nodes=(doc,name)=>Array.from(doc.getElementsByTagNameNS('*',name));
  function doc(path){
    if(!parts[path])throw Error('A required Office part is missing.');
    const parsed=new DOMParser().parseFromString(decoder.decode(parts[path]),'application/xml');
    if(parsed.querySelector('parsererror'))throw Error('The Office package contains unreadable XML.');
    return parsed;
  }
  function saveXml(path,value){parts[path]=encoder.encode(serializer.serializeToString(value));}
  function relPath(path){const i=path.lastIndexOf('/')+1;return path.slice(0,i)+'_rels/'+path.slice(i)+'.rels';}
  function target(path,rel){
    if(!rel || rel.getAttribute('TargetMode')==='External')throw Error('The linked Office part is unavailable.');
    const url=new URL(rel.getAttribute('Target'),'https://package.invalid/'+path);
    if(url.origin!=='https://package.invalid')throw Error('Invalid internal Office relationship.');
    return url.pathname.slice(1);
  }
  function linked(path,node){
    const id=node.getAttributeNS(officeRelationships,'id');
    const rel=nodes(doc(relPath(path)),'Relationship').find(r=>r.getAttribute('Id')===id);
    return target(path,rel);
  }
  return {parts,doc,nodes,saveXml,relPath,target,linked,blob:()=>writeStoredZip(parts)};
}
async function saveSheetQuery(file,query,matrix,prepared,options){
  const rows=prepared || queryRows(matrix,query),lib=await chartLibrary('workbook'),book=lib.utils.book_new();
  options={...options,queryResult:true};
  const main='xl/workbook.xml',pkg=file && await editableOfficePackage(await savedOfficeBlob(file)),workbook=pkg?.doc(main);
  const use1904=workbook && ['true','1'].includes(pkg.nodes(workbook,'workbookPr')[0]?.getAttribute('date1904'));
  const formats={date:14,datetime:22,time:21,duration:46};
  const sheetRows=rows.map(row=>row.map(value=>{
    if(!value || !Object.hasOwn(formats,value.temporal) || !Number.isFinite(value.ms))return value;
    let serial=value.ms/86400000;
    if(value.temporal==='date' || value.temporal==='datetime'){
      serial+=use1904?24107:25569;
      if(!use1904 && serial<61)serial--;
    }
    return {t:'n',v:serial,z:lib.SSF.get_table()[formats[value.temporal]]};
  }));
  lib.utils.book_append_sheet(book,lib.utils.aoa_to_sheet(sheetRows),'Data');
  const output=new Blob([lib.write(book,{type:'array',bookType:'xlsx'})]);
  const next={...(file || create('Sheet',query.title)),sheetQuery:query,officeExtension:'xlsx'};
  if(!file)return commitOfficeBlob(next,undefined,output,options);
  const tab=pkg.nodes(workbook,'sheet').find(s=>s.getAttribute('name')==='Data');
  if(!tab)throw Error('The Data worksheet was renamed or deleted. Restore its name to refresh.');
  const path=pkg.linked(main,tab),sheet=pkg.doc(path);
  if(pkg.nodes(sheet,'sheetProtection').length)throw Error('Unprotect the Data worksheet before refreshing.');
  const fresh=await editableOfficePackage(output),data=fresh.doc('xl/worksheets/sheet1.xml');
  // Style indices belong to each workbook. Map generated cell formats into the existing style table.
  const styled=fresh.nodes(data,'c').filter(c=>c.hasAttribute('s'));
  if(styled.length){
    const stylesPath='xl/styles.xml',existing=pkg.parts[stylesPath] && pkg.doc(stylesPath);
    const xfs=existing && pkg.nodes(existing,'cellXfs')[0],source=fresh.nodes(fresh.doc(stylesPath),'cellXfs')[0];
    for(const cell of styled){
      const format=source.children[Number(cell.getAttribute('s'))]?.getAttribute('numFmtId');
      if(!xfs || !format){cell.removeAttribute('s');continue;}
      let index=Array.from(xfs.children).findIndex(xf=>xf.getAttribute('numFmtId')===format && xf.getAttribute('fontId')==='0' && xf.getAttribute('fillId')==='0' && xf.getAttribute('borderId')==='0' && !xf.children.length);
      if(index<0){
        const xf=xfs.children[0].cloneNode(false);xf.setAttribute('numFmtId',format);xf.setAttribute('applyNumberFormat','1');
        index=xfs.children.length;xfs.append(xf);xfs.setAttribute('count',String(xfs.children.length));
      }
      cell.setAttribute('s',String(index));
    }
    if(xfs)pkg.saveXml(stylesPath,existing);
  }
  for(const name of ['sheetData','dimension']){
    const old=pkg.nodes(sheet,name)[0],replacement=fresh.nodes(data,name)[0];
    if(old && replacement)old.replaceWith(sheet.importNode(replacement,true));
  }
  const calc=pkg.nodes(workbook,'calcPr')[0] || workbook.documentElement.appendChild(workbook.createElementNS(workbook.documentElement.namespaceURI,'calcPr'));
  calc.setAttribute('fullCalcOnLoad','1');pkg.saveXml(main,workbook);pkg.saveXml(path,sheet);
  return commitOfficeBlob(next,file,pkg.blob(),options);
}
function runQueryWorker(script,matrix,signal,feed,member,validate=false,preview=false){
  return new Promise((resolve,reject)=>{
    if(signal.aborted)return reject(signal.reason);
    const worker=new Worker('vendor/query/worker.js');
    function stop(){worker.terminate();clearTimeout(timer);signal.removeEventListener('abort',abort);}
    function abort(){stop();reject(signal.reason);}
    const timer=setTimeout(()=>{stop();reject(Error('The query took too long. Reduce the source rows or transformation steps.'));},12000);
    signal.addEventListener('abort',abort,{once:true});worker.onerror=()=>{stop();reject(Error('The M query engine could not run.'));};
    worker.onmessage=({data})=>{stop();if(data.error)reject(Error(data.error));else resolve(validate?data.members:data.rows);};
    worker.postMessage({script,matrix,feed,member,validate,preview});
  });
}
// Office Data Connection stores ordinary M formulas in a second, escaped XML document.
function excelQueryConnection(script){
  const xml=v=>String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  const mashup='<Mashup xmlns="http://schemas.microsoft.com/DataMashup"><Client>excel</Client><Version>2.42.4611.241</Version><MinVersion>2.21.0.0</MinVersion><Culture>en-US</Culture><SafeCombine>true</SafeCombine><Items><Query Name="WorkspaceQuery"><Formula>'+xml(script)+'</Formula></Query></Items></Mashup>';
  return '<html xmlns="http://www.w3.org/TR/REC-html40" xmlns:odc="urn:schemas-microsoft-com:office:odc"><head><meta http-equiv="Content-Type" content="text/x-ms-odc; charset=utf-8"/><meta name="ProgId" content="ODC.Table"/><meta name="SourceType" content="OLEDB"/><title>WorkspaceQuery</title><xml id="msodc"><odc:OfficeDataConnection><odc:PowerQueryConnection odc:Type="OLEDB"><odc:ConnectionString>Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=WorkspaceQuery</odc:ConnectionString><odc:CommandType>SQL</odc:CommandType><odc:CommandText>SELECT * FROM [WorkspaceQuery]</odc:CommandText></odc:PowerQueryConnection><odc:PowerQueryMashupData>'+xml(mashup)+'</odc:PowerQueryMashupData></odc:OfficeDataConnection></xml></head></html>';
}
function importExcelQueryConnection(text){
  const parsed=new DOMParser().parseFromString(text,'text/html');
  const encoded=[...parsed.getElementsByTagName('*')].find(n=>['odc:powerquery','odc:powerquerymashupdata'].includes(n.localName));
  if(!encoded)throw Error('The connection contains no Power Query formula.');
  const doc=new DOMParser().parseFromString(encoded.textContent.trim(),'application/xml');
  const queries=[...doc.getElementsByTagNameNS('*','Query')];
  if(!queries.length || doc.querySelector('parsererror'))throw Error('The connection contains no readable query.');
  const quote=s=>'#"'+s.replace(/"/g,'""')+'"';
  const formulas=queries.map(q=>[q.getAttribute('Name'),q.getElementsByTagNameNS('*','Formula')[0]?.textContent]);
  if(formulas.some(([name,code])=>!name || !code))throw Error('A query definition is incomplete.');
  if(formulas.length===1)return formulas[0][1];
  const connection=[...parsed.getElementsByTagName('*')].find(n=>n.localName==='odc:connectionstring')?.textContent;
  const target=/\bLocation=([^;]+)/i.exec(connection || '')?.[1]?.trim();
  if(!formulas.some(([key])=>key===target))throw Error('The connection does not identify its output query.');
  return 'let\n'+formulas.map(([name,code])=>'  '+quote(name)+' = ('+code+')').join(',\n')+'\nin '+quote(target);
}
async function importWorkbookQuery(file){
  if(file.size>64*1024*1024)throw Error('Choose a workbook under 64 MB.');
  const archive=await readOfficeArchive(file);
  for(const name of archive.names.filter(n=>/^customXml\/item\d+\.xml$/i.test(n))){
    const xml=await archive.read(name,8*1024*1024);
    if(!xml)continue;
    const bytes=new Uint8Array(await xml.arrayBuffer());
    const encoding=bytes[0]===255 || bytes[1]===0?'utf-16le':bytes[0]===254 || bytes[0]===0?'utf-16be':'utf-8';
    const text=new TextDecoder(encoding).decode(bytes);
    if(!text.includes('http://schemas.microsoft.com/DataMashup') || /<!DOCTYPE/i.test(text))continue;
    const root=new DOMParser().parseFromString(text,'application/xml').documentElement;
    if(root.localName!=='DataMashup' || root.namespaceURI!=='http://schemas.microsoft.com/DataMashup')continue;
    // MS-QDEFF stores an OPC package after two little-endian uint32 fields.
    const blob=Uint8Array.from(atob(root.textContent.trim()),c=>c.charCodeAt(0));
    const header=new DataView(blob.buffer);
    if(blob.length<8 || header.getUint32(0,true)!==0)throw Error('Unsupported workbook query format.');
    const length=header.getUint32(4,true);
    if(!length || length>blob.length-8)throw Error('The embedded query package is incomplete.');
    const inner=await readOfficeArchive(new Blob([blob.subarray(8,8+length)]));
    const section=inner.names.find(n=>/^\/?Formulas\/Section1\.m$/i.test(n));
    const script=await inner.read(section,128000);
    if(!script)throw Error('The embedded M section is missing or too large.');
    return script.text();
  }
  throw Error('This workbook has no readable embedded Power Query section.');
}
function sheetQueryDialog(file,advanced=false,inputBook){
  const q=file?.sheetQuery || {},dialog=$('file-action-dialog'),form=element('form'),fields=element('fieldset');
  $('file-action-title').textContent=file?'Refresh data query':advanced?'Power Query M editor':'Connect a data feed';
  const title=field('Workbook name','input',file?.name || 'Connected data',fields);title.required=true;if(file)title.readOnly=true;
  function select(label,choices,current,area=fields){const s=field(label,'select','',area);for(const [key,text] of choices)s.add(new Option(text,key));s.value=current;return s;}
  const connector=select('Source',[['web','Web feed'],['workbook','Workspace worksheet'],['inline','Inline M table']],q.connector || (inputBook?'workbook':advanced?'inline':'web'));
  const web=element('div'),local=element('div');fields.append(web,local);
  const url=field('Feed URL','input',q.url || '',web);url.type='url';
  const format=select('Format',[['csv','CSV'],['json','JSON']],q.format || 'csv',web);
  const token=field('Bearer token (optional, used once)','input','',web);token.type='password';token.autocomplete='off';
  const available=files.filter(f=>f.type==='Sheet' && f.id!==file?.id && !f.trash && !f.sharedDocument);
  const book=select('Source workbook',available.map(f=>[f.id,f.name]),q.bookId || inputBook?.id || available[0]?.id || '',local);
  const tab=field('Source worksheet','select','',local);
  const mappedName=field('Source filename in M (optional)','input',q.sourceName || '',local);
  mappedName.placeholder='Use the workbook’s current name';
  const mode=select('Transformations',[['visual','Column controls'],['m','M script']],advanced || q.m?'m':'visual');
  const visual=element('div'),editor=element('div');fields.append(visual,editor);
  const columns=field('Columns in output order (one per line)','textarea',(q.columns || []).join('\n'),visual);
  const filter=field('Filter column','input',q.filter || '',visual),op=select('Comparison',['Equals','Contains','Greater than','Less than'].map(x=>[x,x]),q.op || 'Equals',visual);
  const value=field('Filter value','input',q.value || '',visual),sort=field('Sort column','input',q.sort || '',visual);
  const order=select('Order',[['asc','Ascending'],['desc','Descending']],q.desc?'desc':'asc',visual);
  const inlineExample='let\n    Data = #table({"Item", "Quantity"}, {{"A", 2}, {"B", 3}}),\n    Result = Table.AddColumn(Data, "Double", each [Quantity] * 2)\nin\n    Result';
  const sourceExample='let\n    Result = Source\nin\n    Result';
  const code=field('M script','textarea',q.m || (connector.value==='inline'?inlineExample:sourceExample),editor);
  const member=field('Section member','input',q.member || '',editor);
  const choices=element('datalist');choices.id='query-section-members';member.setAttribute('list',choices.id);editor.append(choices);
  async function updateMembers(){
    const script=code.value,shared=await runQueryWorker(script,[[]],life.signal,null,null,true);
    if(life.signal.aborted || code.value!==script)return;
    choices.replaceChildren(...shared.map(name=>new Option(name,name)));
    member.closest('label').hidden=!shared.length;
    if(shared.length===1)member.value=shared[0];
  }
  member.closest('label').hidden=!/\bsection\s/.test(code.value);
  code.addEventListener('input',()=>{member.closest('label').hidden=!/\bsection\s/.test(code.value);});
  code.rows=9;code.spellcheck=false;code.className='query-code';
  const scriptFile=element('input');scriptFile.type='file';scriptFile.accept='.pq,.m,.txt,.odc,.xlsx,.xlsm,text/plain';scriptFile.hidden=true;scriptFile.setAttribute('aria-label','M script file');
  scriptFile.onchange=async()=>{const picked=scriptFile.files[0];if(!picked)return;
    try{
      let source;
      if(/\.xls[xm]$/i.test(picked.name))source=await importWorkbookQuery(picked);
      else{
        if(picked.size>256000)throw Error('Choose a script under 32,000 characters.');
        const text=await picked.text();
        source=/\.odc$/i.test(picked.name)?importExcelQueryConnection(text):text;
      }
      if(!source.trim() || source.length>32000)throw Error('Choose a nonempty script under 32,000 characters.');
      code.value=source;member.value='';status.textContent='';code.dispatchEvent(new Event('input',{bubbles:true}));code.focus();
      await updateMembers();}
    catch(e){status.textContent=e.message;}finally{scriptFile.value='';}};
  editor.append(scriptFile,button('Import M script',()=>scriptFile.click()),button('Export M script',()=>downloadFile((title.value.trim() || 'Query')+'.pq','text/plain',code.value)));
  editor.append(button('Export Excel connection',async()=>{
    try{
      const literal=v=>v===null || v===undefined?'null':typeof v==='string'?'"'+v.replace(/#\(/g,'#(#)(').replace(/"/g,'""')+'"':String(v);
      let expression=code.value;
      if(/^\s*section\b/.test(expression))throw Error('Export a section as an M script, or select one query expression for an Excel connection.');
      if(connector.value==='web'){
        const get='Web.Contents('+literal(reportFeedURL(url.value).href)+')';
        const input=format.value==='csv'?'Table.PromoteHeaders(Csv.Document('+get+', [Encoding=65001]))':'Table.FromRecords(Json.Document('+get+'))';
        expression='let Source = '+input+' in ('+expression+')';
      }else if(connector.value==='workbook'){
        const f=available.find(f=>f.id===book.value);if(!f)throw Error('Choose a source workbook.');
        const [columns,...values]=(await chartWorkbook(f)).read(tab.value),row=r=>'{'+r.map(literal).join(', ')+'}';
        expression='let Source = #table('+row(columns)+', {'+values.map(row).join(', ')+'}) in ('+expression+')';
      }
      downloadFile((title.value.trim() || 'Query')+'.odc','text/x-ms-odc',excelQueryConnection(expression));
    }catch(e){status.textContent=e.message;}
  }));
  editor.append(button('Check syntax',async()=>{
    try{await updateMembers();status.textContent='M syntax is valid.';}
    catch(e){if(!life.signal.aborted)status.textContent=e.message;}
  }));
  const reference=element('details'),referenceBody=element('div');
  reference.append(element('summary','Available M functions'),referenceBody);editor.append(reference);
  reference.ontoggle=async()=>{
    if(!reference.open || referenceBody.childElementCount)return;
    try{
      const data=await runQueryWorker('let names=List.Select(Record.FieldNames(#shared),each Value.Is(Record.Field(#shared,_),type function)) in Table.Sort(Table.FromColumns({names},{"Name"}),"Name")',[[]],life.signal);
      const search=field('Find a function','input','',referenceBody);search.type='search';
      const list=element('p');referenceBody.append(list);
      function filter(){list.textContent=data.slice(1).map(row=>row[0]).filter(n=>n.toLowerCase().includes(search.value.toLowerCase())).join(' · ');}
      search.oninput=filter;filter();
    }catch(e){if(!life.signal.aborted)referenceBody.textContent=e.message;}
  };
  const schedules=[['manual','Manual'],['open','When workspace opens'],['1','Every minute while open'],['5','Every 5 minutes while open'],['15','Every 15 minutes while open'],['60','Every hour while open']];
  if(window.synchronousStaticPreview || q.schedule==='daily')schedules.push(['daily','Daily in cloud']);
  const schedule=select('Automatic refresh',schedules,q.schedule || 'manual');
  const scheduleInfo=element('p');fields.append(scheduleInfo);
  function scheduleDescription(){
    const state=queryRefreshState.get(file?.id);
    scheduleInfo.textContent=[schedule.value==='daily'?'Runs daily on Vercel, including while this browser is closed. Sign in to Messages to save a cloud schedule.':'',
      q.refreshedAt?'Last refreshed '+new Date(q.refreshedAt).toLocaleString()+'.':'',state?.error || ''].filter(Boolean).join(' ');
  }
  schedule.onchange=scheduleDescription;scheduleDescription();
  const help=element('p','Use Source for the connected table. Use Web.Contents with the selected feed URL for CSV or JSON queries.');editor.append(help);
  const status=element('p',file?'Refresh replaces the cells on the Data worksheet.':'');status.setAttribute('role','status');
  const result=element('div','','query-preview');const preview=button('Preview rows',()=>run(true));
  const submit=element('button',file?'Refresh workbook':'Create connected workbook','primary');
  form.append(fields,preview,status,result,submit);$('file-action-body').replaceChildren(form);dialog.showModal();
  const life=new AbortController();afterWorkspaceDialogClose(dialog,()=>life.abort());
  if(!member.closest('label').hidden)updateMembers().catch(e=>{if(!life.signal.aborted)status.textContent=e.message;});
  let tabRequest=0;
  async function reloadTabs(){
    const id=++tabRequest;tab.replaceChildren();
    const source=available.find(f=>f.id===book.value);if(!source)return;
    try{const wb=await chartWorkbook(source);if(id!==tabRequest || life.signal.aborted)return;
      for(const name of wb.names)tab.add(new Option(name,name));if(book.value===q.bookId && wb.names.includes(q.tab))tab.value=q.tab;}
    catch(e){status.textContent=e.message;}
  }
  function show(){
    web.hidden=connector.value!=='web';local.hidden=connector.value!=='workbook';url.required=!web.hidden;
    if(connector.value==='inline')mode.value='m';mode.disabled=connector.value==='inline';
    visual.hidden=mode.value==='m';editor.hidden=!visual.hidden;code.required=!editor.hidden;
    if(connector.value==='inline' && code.value===sourceExample)code.value=inlineExample;
    if(connector.value!=='inline' && code.value===inlineExample)code.value=sourceExample;
  }
  connector.onchange=()=>{show();if(!local.hidden)reloadTabs();};book.onchange=reloadTabs;mode.onchange=show;
  show();if(!local.hidden)reloadTabs();
  form.addEventListener('input',()=>result.replaceChildren());
  async function run(previewOnly){
    if(fields.disabled || !form.reportValidity())return;
    submit.disabled=preview.disabled=fields.disabled=true;result.replaceChildren();status.textContent='Running query…';
    try{
      const source={title:title.value.trim(),connector:connector.value,format:format.value,columns:columns.value.split(/\n/).map(s=>s.trim()).filter(Boolean),
        filter:filter.value.trim(),op:op.value,value:value.value,sort:sort.value.trim(),desc:order.value==='desc',feedFields:q.feedFields};
      source.schedule=schedule.value;
      if(source.schedule!=='manual' && source.connector==='web' && token.value.trim())throw Error('Use manual refresh for a feed with a one-time bearer token.');
      if(source.schedule==='daily' && source.connector==='workbook')throw Error('Choose an open-workspace schedule for a worksheet stored in this browser.');
      if(mode.value==='m'){source.m=code.value;if(!member.closest('label').hidden)source.member=member.value.trim();}
      let matrix=[[]],feed;
      if(connector.value==='web'){
        source.url=reportFeedURL(url.value).href;feed={url:source.url,text:await readReportFeedText(source,life.signal,token.value.trim())};
        matrix=queryFeedMatrix(source,feed.text);
      }
      if(connector.value==='workbook'){
        source.bookId=book.value;source.tab=tab.value;source.sourceName=mappedName.value.trim();
        ({matrix,feed}=await worksheetQuerySource(source));
      }
      source.feedFields=matrix[0];if(life.signal.aborted)return;
      if(mode.value!=='m' && new Set(source.columns).size!==source.columns.length)throw Error('Choose each output column once.');
      const evaluated=mode.value==='m'?await runQueryWorker(code.value,matrix,life.signal,feed,source.member,false,previewOnly):queryRows(matrix,source);
      const rows=evaluated.rows || evaluated;
      if(!rows[0]?.length)throw Error('Return a table with at least one column.');
      if(previewOnly){const table=element('table');for(const [i,row] of rows.slice(0,11).entries()){
        const tr=element('tr');for(const v of row.slice(0,20))tr.append(element(i?'td':'th',String(v ?? '')));table.append(tr);}
        result.append(table);status.textContent=(evaluated.count ?? rows.length-1)+' result rows · '+rows[0].length+' columns';
        if(member.closest('label').hidden)for(const column of evaluated.nested || []){
          const expand=button('Expand '+column.name,()=>{
            const literal=s=>'"'+s.replace(/#\(/g,'#(#)(').replace(/"/g,'""')+'"';
            const used=new Set(rows[0]),output=column.fields.map(f=>{
              const base=column.name+'.'+f;let name=base,i=1;while(used.has(name))name=base+'.'+i++;used.add(name);return name;
            });
            const list=a=>'{'+a.map(literal).join(', ')+'}';
            const args=column.kind==='List'?'':', '+list(column.fields)+', '+list(output);
            code.value='Table.Expand'+column.kind+'Column((\n'+code.value+'\n), '+literal(column.name)+args+')';
            code.dispatchEvent(new Event('input',{bubbles:true}));run(true);
          });result.append(expand);
        }}
      else{await persistQuerySchedule(file,source,matrix,rows);if(dialog.open && form.isConnected){dialog.close();render();}}
    }catch(e){status.textContent=e.message;}finally{submit.disabled=preview.disabled=fields.disabled=false;}
  }
  form.onsubmit=e=>{e.preventDefault();run(false);};
}

const queryRefreshState=new Map();
async function cloudQuery(action,id='',query,since=0){
  const readOnly=['result','list','workbook'].includes(action);
  const response=await fetch('/api/sheet-refresh?'+new URLSearchParams({action,id,since}),{
    method:readOnly?'GET':'POST',credentials:'same-origin',cache:'no-store',signal:AbortSignal.timeout(35000),
    ...(readOnly?{}:{headers:{'Content-Type':'application/json'},body:JSON.stringify({query})})
  });
  const result=await response.json();
  if(!response.ok)throw Error(result.error || 'Cloud refresh is unavailable.');
  return result;
}
function deferredScheduleStops(id,done=false){
  const key='synchronous.sheetScheduleStops',ids=new Set(JSON.parse(workspaceStorage.getItem(key) || '[]'));
  if(id){if(done)ids.delete(id);else ids.add(id);workspaceStorage.setItem(key,JSON.stringify([...ids]));}
  return ids;
}
async function stopSheetSchedule(id){
  deferredScheduleStops(id);
  await cloudQuery('stop',id);
  deferredScheduleStops(id,true);
}
async function persistQuerySchedule(file,query,matrix,rows){
  let cloud;
  if(query.schedule==='daily'){
    cloud=crypto.randomUUID();
    const result=await cloudQuery('schedule',cloud,query);
    query.cloudId=cloud;query.cloudAt=result.completedAt;rows=result.rows;
  }
  query.refreshedAt=query.cloudAt || Date.now();query.resultHash=await queryRowsHash(rows);
  try{await saveSheetQuery(file,query,matrix,rows);}
  catch(error){if(cloud)await stopSheetSchedule(cloud).catch(()=>{});throw error;}
  // The workbook is already committed. Failed cancellation stays queued for the next check.
  if(file?.sheetQuery?.cloudId)await stopSheetSchedule(file.sheetQuery.cloudId).catch(()=>{});
  queryRefreshState.delete(file?.id);
}
async function queryRowsHash(rows){
  const bytes=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(JSON.stringify(rows)));
  return Array.from(new Uint8Array(bytes),b=>b.toString(16).padStart(2,'0')).join('');
}
async function worksheetQuerySource(query){
  const source=files.find(f=>f.id===query.bookId && !f.trash);
  if(!source || !query.tab)throw Error('Choose an available source workbook and worksheet.');
  const book=await chartWorkbook(source);
  // Only parse additional workbook parts for scripts that can access them.
  const usesBook=query.m && /Excel\.Workbook|File\.Contents|#shared/.test(query.m);
  const usesTables=usesBook || query.m && /Excel\.CurrentWorkbook/.test(query.m);
  const feed={workbookTables:usesTables?await book.queryTables?.() || []:[]};
  if(usesBook){
    feed.sourceName=query.sourceName || source.name+(/\.(xlsx|xlsm|xlsb|xls)$/i.test(source.name)?'':'.'+(source.officeExtension || 'xlsx'));
    feed.workbookSheets=book.querySheets?.() || book.names.map(name=>({name,hidden:false,rows:book.read(name)}));
  }
  return {matrix:book.read(query.tab),feed};
}
async function automaticSheetRefresh(file){
  const q=file.sheetQuery,signal=AbortSignal.timeout(30000);
  let matrix=[[]],rows,cloudAt=q.cloudAt;
  if(q.schedule==='daily'){
    const result=await cloudQuery('result',q.cloudId,undefined,cloudAt);
    if(!result.rows){if(result.error)throw Error(result.error);return;}
    rows=result.rows;cloudAt=result.completedAt;
  }else{
    let feed;
    if(q.connector==='web'){feed={url:q.url,text:await readReportFeedText(q,signal)};matrix=queryFeedMatrix(q,feed.text);}
    if(q.connector==='workbook')({matrix,feed}=await worksheetQuerySource(q));
    rows=q.m?await runQueryWorker(q.m,matrix,signal,feed,q.member):queryRows(matrix,q);
  }
  const resultHash=await queryRowsHash(rows);
  if(files.find(f=>f.id===file.id)!==file)return false;
  const updated={...q,cloudAt,resultHash,refreshedAt:q.schedule==='daily'?cloudAt:Date.now()};
  if(q.dataRevision===file.officeBlob && q.resultHash===resultHash){
    const open=activeEditor?.readFile?.()?.id===file.id?activeEditor:null;
    if(open && (open.dirty?.() || !open.acceptAssistantFile))return false;
    const next={...file,sheetQuery:updated};
    if(!save(files.map(f=>f===file?next:f),{background:true}))throw Error('Could not save the refresh time.');
    open?.acceptAssistantFile(next);
  }else await saveSheetQuery(file,updated,matrix,rows,{background:true});
}
let sheetRefreshBusy=false;
async function checkSheetSchedules(){
  if(document.hidden || sheetRefreshBusy || !navigator.onLine)return;
  sheetRefreshBusy=true;
  try{
    for(const id of deferredScheduleStops())await stopSheetSchedule(id).catch(()=>{});
    for(const file of files){
      const q=file.sheetQuery;
      if(!q?.schedule || q.schedule==='manual' || file.trash)continue;
      if(activeEditor?.readFile?.()?.id===file.id && (activeEditor.dirty?.() || !activeEditor.prepareQueryRefresh))continue;
      const state=queryRefreshState.get(file.id),now=Date.now();
      if(q.schedule==='open' && state?.success)continue;
      const interval=q.schedule==='daily'?15*60000:Number(q.schedule)*60000 || 0;
      if(now-(state?.attempt || 0)<30000 || (q.schedule!=='open' && now-Math.max(q.schedule==='daily'?0:q.refreshedAt || 0,state?.attempt || 0)<interval))continue;
      const refresh=async lock=>{
        if(!lock)return;
        try{
          if(await automaticSheetRefresh(file)===false)return;
          queryRefreshState.set(file.id,{success:true,attempt:now});
        }catch(error){queryRefreshState.set(file.id,{attempt:now,error:error.message});}
      };
      if(navigator.locks)await navigator.locks.request('sheet-refresh-'+file.id,{ifAvailable:true},refresh);
      else await refresh(true);
    }
  }finally{sheetRefreshBusy=false;}
}
window.addEventListener('load',()=>{void checkSheetSchedules();setInterval(checkSheetSchedules,15000);});
window.addEventListener('online',checkSheetSchedules);
document.addEventListener('visibilitychange',checkSheetSchedules);
async function cloudScheduleDialog(){
  const dialog=$('file-action-dialog'),body=$('file-action-body'),list=element('ul'),status=element('p','Loading schedules…');
  status.setAttribute('role','status');
  $('file-action-title').textContent='Cloud refresh schedules';body.replaceChildren(status,list);dialog.showModal();
  async function reload(){
    try{
      const {jobs}=await cloudQuery('list');
      if(!list.isConnected)return;
      list.replaceChildren();status.textContent=jobs.length?'Daily refresh runs while your workspace is closed.':'No cloud refresh schedules.';
      for(const job of jobs){
        const item=element('li'),name=element('strong',job.name),time=element('p',job.error || 'Last refreshed '+new Date(job.completedAt).toLocaleString());
        item.append(name,time);
        if(!files.some(f=>f.sheetQuery?.cloudId===job.id && !f.trash)){
          const restore=button('Restore query workbook',async()=>{
            restore.disabled=true;
            try{
              const result=await cloudQuery('workbook',job.id);
              if(!files.some(f=>f.sheetQuery?.cloudId===job.id && !f.trash)){
                const query={...result.query,schedule:'daily',cloudId:job.id,cloudAt:result.completedAt,refreshedAt:result.completedAt};
                await saveSheetQuery(null,query,[[]],result.rows,{background:true});
              }
              if(dialog.open){dialog.close();render();}
            }catch(e){status.textContent=e.message;restore.disabled=false;}
          });item.append(restore);
        }
        const stop=button('Stop refresh',async()=>{
          stop.disabled=true;
          try{
            await stopSheetSchedule(job.id);
            save(files.map(f=>f.sheetQuery?.cloudId===job.id?{...f,sheetQuery:{...f.sheetQuery,schedule:'manual',cloudId:undefined,cloudAt:undefined}}:f),{background:true});
            await reload();
          }catch(e){status.textContent=e.message;stop.disabled=false;}
        });item.append(stop);list.append(item);
      }
    }catch(e){status.textContent=e.message;}
  }
  await reload();
}
