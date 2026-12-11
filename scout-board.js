function boardPackIntent(prompt){
  return /\b(board[ -](pack|deck|presentation|review)|monthly operating review)\b/i.test(prompt) &&
    /\b(update|refresh|prepare|build|rebuild|generate|create|run)\b/i.test(prompt);
}
function boardActualUpdates(matrix,actual){
  if(!matrix)return [];
  if(matrix.length<2 || matrix.length>13)throw Error('Attach a table with a header and 1–12 monthly actuals rows.');
  const tidy=s=>String(s??'').trim().toLowerCase();
  const headers=matrix[0].map(tidy),schema=actual[0].slice(0,11).map(tidy);
  if(headers[0]!=='month' || headers.length<2 || new Set(headers).size!==headers.length || headers.some(h=>!schema.includes(h)))
    throw Error('Start the table with Month and use input column names from Actuals, such as Subscriptions, Services or Payroll.');
  const fullMonths=['january','february','march','april','may','june','july','august','september','october','november','december'];
  const seen=new Set(),updates=[];
  for(const [month,...values] of matrix.slice(1)){
    const name=tidy(month),m=fullMonths.findIndex(s=>s===name || s.slice(0,3)===name);
    const r=actual.findIndex(row=>m!==-1 && tidy(row[0])===fullMonths[m].slice(0,3));
    if(r<1 || seen.has(r))throw Error('Each actuals row needs a different month from the model.');
    seen.add(r);
    if(values.length!==headers.length-1)throw Error('Every actuals row must match the header width.');
    for(const [index,raw] of values.entries()){
      const c=schema.indexOf(headers[index+1]),value=String(raw??'').trim();
      if(!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)$/.test(value) || !Number.isFinite(Number(value.replaceAll(',',''))))
        throw Error('Enter a numeric amount for '+month+' '+actual[0][c]+'.');
      const after=Number(value.replaceAll(',','')),before=actual[r][c];
      if(before==null || before==='' || !Number.isFinite(Number(before)))throw Error('The original actuals input is missing or invalid.');
      if(after!==Number(before))updates.push({r,c,before:Number(before),after,label:actual[r][0]+' · '+actual[0][c]});
    }
  }
  return updates;
}
function boardReconciliations(read){
  const checks=read('Checks');
  const labels=['Revenue less streams','Profit bridge residual','Closing cash less cash roll-forward','Annual less quarterly base sales'];
  let count=0;
  for(const [i,label] of labels.entries()){
    const row=checks.find(r=>r[0]===label);
    for(const column of i===3?[3]:[1,2,3,4,5]){
      const raw=row?.[column];
      if(raw==null || String(raw).trim()==='' || !Number.isFinite(Number(raw)) || Math.abs(Number(raw))>0.00001)
        throw Error('Reconciliation failed: '+label+' · '+(checks[0]?.[column] || 'missing case')+'. No board pack was saved.');
      count++;
    }
  }
  return count;
}
async function boardSourceAfter(model,updates,before,signal){
  if(!updates.length)return {model,book:before};
  const next={...model,updated:Date.now()};
  if(!model.officeBlob){
    next.content=structuredClone(model.content);
    const actual=workbookSheets(next.content).find(s=>s.name==='Actuals');
    if(actual.protected)throw Error('The Actuals sheet is protected.');
    for(const {r,c,after} of updates){
      if(String(actual.rows[r][c]).startsWith('='))throw Error('Actuals includes a formula in an input cell.');
      actual.rows[r][c]=after;
    }
    return {model:next,book:await chartWorkbook(next)};
  }
  if(model.officeExtension!=='xlsx')throw Error('Use the operating model in XLSX format to import actuals.');
  const pkg=await editableOfficePackage(await savedOfficeBlob(model)),main='xl/workbook.xml';
  const bookXml=pkg.doc(main),tab=pkg.nodes(bookXml,'sheet').find(s=>s.getAttribute('name')==='Actuals');
  if(!tab)throw Error('The Actuals sheet is missing.');
  const path=pkg.linked(main,tab),sheet=pkg.doc(path);
  if(pkg.nodes(sheet,'sheetProtection').length)throw Error('The Actuals sheet is protected.');
  const cells=new Map(pkg.nodes(sheet,'c').map(cell=>[cell.getAttribute('r'),cell]));
  for(const {r,c,after} of updates){
    const cell=cells.get(String.fromCharCode(65+c)+(r+1)),v=cell && pkg.nodes(cell,'v')[0];
    if(!v || pkg.nodes(cell,'f').length || ![null,'n'].includes(cell.getAttribute('t')))throw Error('The Actuals input must be a numeric cell.');
    v.textContent=String(after);
  }
  pkg.saveXml(path,sheet);
  const blob=await convertWorkspaceOffice(pkg.blob(),'xlsx','xlsx',signal);
  return {model:next,blob,book:await chartWorkbook(next,blob)};
}
function boardPreview(project,model,dashboard,changes,checks,slides,source,metrics,grant,signal){
  signal.throwIfAborted();
  const box=element('dialog','','office-file-dialog access-dialog');
  box.setAttribute('aria-label','Review board pack');
  box.append(element('h2','Review board pack'),element('p',project.name),element('p','Source: '+source+' → '+model.name),
    element('p',checks+' reconciliation checks passed. Refresh '+dashboard.name+' and save a '+slides+'-slide board snapshot.'));
  if(grant)box.append(element('p','After saving, grant '+grant.member+' '+grant.role+' access to the new presentation.'));
  for(const metric of metrics)box.append(element('p',metric));
  if(changes.length){
    const list=element('ul');
    for(const step of changes)list.append(element('li',step.label+': '+step.before+' → '+step.after));
    box.append(list);
  }else box.append(element('p','The workbook inputs are current.'));
  box.append(button('Cancel',()=>box.close()),button('Apply board pack',()=>box.close('apply'),'primary'));
  document.body.append(box);box.showModal();
  return new Promise(resolve=>{
    const stop=()=>box.close();
    signal.addEventListener('abort',stop,{once:true});
    box.onclose=()=>{signal.removeEventListener('abort',stop);box.remove();resolve(box.returnValue==='apply');};
  });
}
async function runScoutBoard({scope,attached,prompt,request,id,grant}){
  if(!assistantActionsEnabled())throw Error('Enable workspace actions in Scout settings.');
  if(/\bshare\b/i.test(prompt) && (!grant || !/^(?:the |new |latest )*(?:board )?(deck|presentation|snapshot)$/i.test(grant.target)))
    throw Error('To share the result, say “and share the deck with @username as viewer” or choose editor.');
  const visible=scope?.items || [],models=visible.filter(f=>f.planningRole==='workbook' && !f.trash);
  const project=files.find(f=>f.type==='Project' && f.planningPack===1 && !f.trash &&
    (f.id===scope?.parent || scope?.mode==='workspace' && models.length===1 && models[0].parent===f.id));
  if(!project)throw Error('Open the operating plan project and choose Update with Scout.');
  const child=role=>files.find(f=>f.parent===project.id && f.planningRole===role && !f.trash);
  const model=child('workbook'),dashboard=child('dashboard');
  if(![model,dashboard].every(f=>f && visible.some(v=>v.id===f.id)))throw Error('Choose Read entire folder for the operating plan so Scout can read its workbook and dashboard.');
  if(dashboard.content.source.sheetId!==model.id || dashboard.content.source.joins?.length)throw Error('This dashboard needs its original ReportData source to run the board update.');
  const tables=attached.filter(s=>s.matrix || s.file?.type==='Sheet' && s.file.id!==model.id);
  if(tables.length>1 || attached.some(s=>!tables.includes(s) && s.file?.id!==model.id))throw Error('Attach one actuals table for this update.');
  const monthsNamed=planningMonths.filter((m,i)=>new RegExp('\\b(?:'+m+'|'+new Date(2000,i,1).toLocaleString('en-US',{month:'long'})+')\\b','i').test(prompt));
  if(!tables.length && /actuals/i.test(prompt)){
    const wanted=visible.filter(f=>f.type==='Sheet' && f.id!==model.id && /actuals/i.test(f.name) &&
      (!monthsNamed.length || monthsNamed.some(m=>f.name.toLowerCase().includes(m.toLowerCase()))));
    if(wanted.length===1)tables.push({name:wanted[0].name,file:wanted[0]});
    else if(wanted.length>1 || monthsNamed.length)throw Error('Attach the actuals table for the requested period.');
  }
  if(!tables.length && /\b(import|apply|load|post|replace)\b.*\bactuals\b|\b(new|latest|monthly|attached) actuals\b/i.test(prompt))throw Error('Attach the monthly actuals table before running the update.');
  const table=tables[0];let matrix=table?.matrix;
  if(table?.file){
    setAssistantProgress(request,'Reading '+table.file.name);
    const book=await chartWorkbook(table.file);
    matrix=book.read(book.names.includes('Actuals')?'Actuals':book.names[0]);
  }
  if(matrix && monthsNamed.length){
    const included=new Set(matrix.slice(1).map(row=>String(row[0]).trim().slice(0,3).toLowerCase()));
    if(included.size!==monthsNamed.length || monthsNamed.some(m=>!included.has(m.toLowerCase())))throw Error('The months in the attachment differ from the requested period.');
  }
  setAssistantProgress(request,'Reading '+model.name);
  const before=await chartWorkbook(model),changes=boardActualUpdates(matrix,before.read('Actuals'));
  setAssistantProgress(request,'Preparing the board update');
  const staged=await boardSourceAfter(model,changes,before,request.signal);
  const read=staged.book.read,checks=boardReconciliations(read);
  const deck=planningDeck(read),base=chartDataset(read('ReportData')),report=dashboard.content;
  const data=prepareReportData(base,report.preparation || []);
  for(const calc of report.calculations || [])addReportCalculation(data,calc);
  if(report.columns.some(c=>!data.columns.includes(c)))throw Error('The dashboard source fields changed. Review its data preparation before updating.');
  const stamp=staged.blob?crypto.randomUUID():staged.model.officeBlob || String(staged.model.updated);
  const refreshed={...report,...data,source:{...report.source,stamp},...(report.preparation?.length?{prepBase:base}:{})};
  if(!validChartReport(refreshed))throw Error('The refreshed dashboard is invalid.');
  const source=table?.name || model.name;
  const baseCase=book=>book.read('Cases').find(row=>row[0]==='Base');
  const original=baseCase(before),predicted=baseCase(staged.book),fmt=n=>Number(n).toLocaleString('en-US',{maximumFractionDigits:1});
  const metrics=[[1,'Base revenue'],[3,'Base EBITDA']].map(([col,label])=>label+' ($000): '+fmt(original[col])+' → '+fmt(predicted[col]));
  setAssistantProgress(request,'');
  const approved=await boardPreview(project,model,dashboard,changes,checks,deck.length,source,metrics,grant,request.signal);
  request.signal.throwIfAborted();
  if(!approved){writeAssistantMessage(assistantConversation(id),'assistant','Board-pack update canceled.');return;}
  setAssistantProgress(request,'Saving the board update');
  const snapshot={...create('Slide','Board snapshot · '+new Date().toLocaleString(),deck),parent:project.id,planningSnapshotOf:model.id};
  let wroteBlob=false,committed=false;
  try{
    if(staged.blob){
      await writeOfficeRevision(stamp,staged.blob);wroteBlob=true;
      Object.assign(staged.model,{officeBlob:stamp,officeOriginal:firstOfficeVersion(model),officeVersions:previousOfficeVersions(model,stamp),
        officeSavedAt:staged.model.updated,officeSheetPreview:undefined,officeExcerpt:''});
    }
    request.signal.throwIfAborted();
    const thread=assistantConversation(id);
    const stored=JSON.parse(workspaceStorage.getItem('synchronous.files') || 'null') || files;
    const outdated=[project,model,dashboard,table?.file].filter(Boolean).some(file=>
      JSON.stringify(stored.find(current=>current.id===file.id))!==JSON.stringify(file));
    if(!thread || !assistantActionsEnabled() || outdated)
      throw Error('The source or project changed during review. Run the update again.');
    const edited=activeEditor?.readFile?.();
    if([model.id,dashboard.id].includes(edited?.id))throw Error('Close the workbook or dashboard editor before applying the board pack.');
    const links=[model,dashboard,snapshot].map(({id,name})=>({id,name}));
    const receipt={id:crypto.randomUUID(),role:'assistant',text:'Updated the board pack from '+source+'. '+changes.length+' actuals cells changed. '+checks+' reconciliation checks passed.',at:Date.now(),links};
    const next=new Map([[model.id,staged.model],[dashboard.id,{...dashboard,content:refreshed,updated:Date.now()}],[thread.id,{...thread,updated:Date.now(),content:[...thread.content,receipt]}]]);
    request.committing=true;
    committed=save([...files.map(f=>next.get(f.id) || f),snapshot]);
    if(!committed)throw Error('The board-pack update could not be saved.');
    if(window.betaAccount)await betaFlush();
    if(grant){
      let text,shared;
      try{
        shared=await scoutGrantFile(snapshot,grant,request.signal);
        text='Granted '+grant.member+' '+grant.role+' access to the new board presentation.';
      }catch(error){text='The board pack was saved. Sharing the presentation failed. '+error.message;}
      const latest=assistantConversation(id);
      if(latest)writeAssistantMessage(latest,'assistant',text,{links:[{id:snapshot.id,name:snapshot.name}],...(shared?{sharedFileId:shared.id}:{})});
    }
  }finally{
    if(wroteBlob && !committed)await removeUnusedOfficeBlob(stamp);
  }
}
