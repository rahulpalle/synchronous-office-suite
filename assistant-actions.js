// The same allowlist describes model tools and validates their output before any workspace write.
const assistantActionFields = {
  create_project:['name','destination'], create_folder:['name','destination'],
  create_note:['name','text','destination'], create_file:['fileType','name','destination'], append_note:['file','text'],
  write_file:['fileType','name','destination','text'], open_file:['file'],
  rename:['file','name'], move:['file','destination'], star:['file'], unstar:['file'],
  add_task:['project','title','assignee','due'], update_task:['project','title','assignee','due'], set_task_status:['project','title','status'],
  schedule_event:['title','start','end'], schedule_meeting:['title','start','end'], draft_email:['to','subject','body']
};
const optionalActionFields = new Set(['assignee','due','destination','end','to','body','text']);

function validateAssistantActions(actions) {
  if (!Array.isArray(actions) || !actions.length || actions.length>12) throw Error('Use between one and twelve actions in a request.');
  for (const action of actions) {
    const fields=action && Object.hasOwn(assistantActionFields,action.action) && assistantActionFields[action.action];
    if (!fields || Object.keys(action).some(key=>key!=='action' && !fields.includes(key))) throw Error('Unsupported workspace action.');
    for (const field of fields) {
      const value=action[field];
      if (value===undefined && optionalActionFields.has(field)) continue;
      if (typeof value!=='string' || value.length>(['text','body'].includes(field)?12000:300) ||
          (!value.trim() && !optionalActionFields.has(field))) throw Error('Check the '+field+' for '+action.action.replaceAll('_',' ')+'.');
    }
  }
  return actions;
}

function assistantActionTool() {
  const choices=Object.entries(assistantActionFields).map(([action,fields])=>({
    type:'object',additionalProperties:false,required:['action',...fields],
    properties:{action:{type:'string',enum:[action]},...Object.fromEntries(fields.map(field=>[field,field==='fileType'?{type:'string',enum:['Doc','Slide','Sheet','Chart','Form','Drawing']}:{type:'string'}]))}
  }));
  return {type:'function',name:'run_workspace_actions',strict:true,
    description:'Execute requested workspace work in order, including mixed deliverables. Use write_file to create populated files. Its text field is JSON: a string for Doc, an array of [title, body] pairs for Slide, an array of rows of strings or numbers for Sheet and Chart (include headers for Chart), or an array of question strings for Form. Use create_file for blank files. Use open_file to open a file or folder, including one created earlier in the plan, or use workspace root to open Workspace Home. Refer to exact visible file names or IDs, or names created by earlier actions. Empty destination uses the selected workspace location. Use local ISO dates, To do, In progress or Done for task status, and empty strings for optional fields. Email is saved as a draft.',
    parameters:{type:'object',additionalProperties:false,required:['actions'],properties:{actions:{type:'array',items:{anyOf:choices}}}}};
}

function assistantLocalActions(prompt) {
  // Protect quoted names and content while separating independent commands.
  const strings=[];
  const encoded=prompt.trim().replace(/"([^"\n]*)"|“([^”\n]*)”/g,(_,a,b)=>'\uE000'+(strings.push(a??b)-1)+'\uE001');
  const read=value=>(value || '').trim().replace(/\uE000(\d+)\uE001/g,(token,n)=>strings[n]??token);
  const verb='(?:create|make|add|append|rename|move|open|enter|star|unstar|mark|assign|set|complete|schedule|draft)';
  const parts=encoded.split(new RegExp('(?:[;\\n]+\\s*(?:then\\s+)?|,?\\s+(?:and\\s+then|then|and)\\s+)(?='+verb+'\\b)','i'));
  const actions=[];
  for (const raw of parts) {
    const line=raw.trim().replace(/^(?:(?:please|can you|could you|would you)\s+)+/i,'').replace(/[.!?]$/,'');
    let m,action;
    if ((m=/^(?:create|make) (?:a |new )*project\s+(?:(?:called|named)\s+)?(.+?)\s+with (?:these |the )?tasks\s*:?\s+(.+)$/i.exec(line))) {
      const project=read(m[1]);
      const titles=m[2].split(/\s*,\s*(?:and\s+)?|\s+and\s+/i).map(read);
      actions.push({action:'create_project',name:project},...titles.map(title=>({action:'add_task',title,project})));
      continue;
    }
    if (/^(?:create|make|add)\s+.*?\b(?:called|named|titled)\s+.+?\s+(?:from|with|based on|using|about|containing)\s/i.test(line))return null;
    if (/^(?:create|make|add) (?:a |new )*(?:task|project|folder)\s+(?:list\s+)?(?:from|based on|using)\b/i.test(line))return null;
    if (/\b(?:and|then)\s+(?:extract|organize|list|send|delete|share|summarize|generate|convert|build)\b/i.test(line)) return null;
    if ((m=/^(?:create|make|add) (?:an? |new )*(project|folder)\s+(?:(?:called|named)\s+)?(.+?)(?:\s+(?:in|under)\s+(.+))?$/i.exec(line)))
      action={action:'create_'+m[1].toLowerCase(),name:read(m[2]),destination:read(m[3])};
    else if ((m=/^(?:create|make|add) (?:a |new )*note\s+(?:(?:called|named)\s+)?(.+?)\s*:\s*(.+)$/is.exec(line)))
      action={action:'create_note',name:read(m[1]),text:read(m[2])};
    else if ((m=/^(?:create|make|add) (?:a |new )*note\s+(?:(?:called|named)\s+(.+)|([\uE000]\d+[\uE001]))$/i.exec(line)))
      action={action:'create_note',name:read(m[1] || m[2]),text:''};
    else if ((m=/^(?:create|make|add) (?:a |an |new |blank |empty )*(doc(?:ument)?|sheet|spreadsheet|workbook|presentation|slide deck|drawing|chart|dashboard|form|survey)\s+(?:(?:called|named|titled)\s+(.+)|([\uE000]\d+[\uE001]))$/i.exec(line))){
      const fileType={doc:'Doc',document:'Doc',sheet:'Sheet',spreadsheet:'Sheet',workbook:'Sheet',presentation:'Slide','slide deck':'Slide',drawing:'Drawing',chart:'Chart',dashboard:'Chart',form:'Form',survey:'Form'}[m[1].toLowerCase()];
      action={action:'create_file',fileType,name:read(m[2] || m[3])};
    }
    else if ((m=/^append (.+?) to (?:the note |note )?(.+)$/is.exec(line)))
      action={action:'append_note',text:read(m[1]),file:read(m[2])};
    else if ((m=/^(?:add|create) (?:a |new )*task\s+(?:(?:called|named)\s+)?(.+?)(?:\s+(?:to|in)\s+(?:the project |project )?(.+?))?(?:\s+assigned to\s+(.+?))?(?:\s+due\s+(.+))?$/i.exec(line)))
      action={action:'add_task',title:read(m[1]),project:read(m[2]) || 'this project',assignee:read(m[3]),due:read(m[4])};
    else if ((m=/^mark (?:the task |task )?(.+?) (?:as )?(to do|in progress|done|complete|completed)(?: in (?:project )?(.+))?$/i.exec(line)))
      action={action:'set_task_status',title:read(m[1]),status:/^complet/i.test(m[2])?'Done':m[2],project:read(m[3]) || 'this project'};
    else if ((m=/^complete (?:the task |task )?(.+?)(?: in (?:project )?(.+))?$/i.exec(line)))
      action={action:'set_task_status',title:read(m[1]),status:'Done',project:read(m[2]) || 'this project'};
    else if ((m=/^assign (?:the task |task )?(.+?) to (.+?)(?: in (?:project )?(.+))?$/i.exec(line)))
      action={action:'update_task',title:read(m[1]),assignee:read(m[2]),project:read(m[3]) || 'this project'};
    else if ((m=/^set (?:the )?(?:deadline|due date) for (.+?) to (\S+)(?: in (?:project )?(.+))?$/i.exec(line)))
      action={action:'update_task',title:read(m[1]),due:read(m[2]),project:read(m[3]) || 'this project'};
    else if ((m=/^(rename|move) (?:the file )?(.+?) (?:to|into) (?:the folder |the project )?(.+)$/i.exec(line)))
      action={action:m[1].toLowerCase(),file:read(m[2]),[m[1].toLowerCase()==='rename'?'name':'destination']:read(m[3])};
    else if ((m=/^(?:open|enter) (?:the )?(?:(?:file|folder|project|document) )?(.+)$/i.exec(line)))
      action={action:'open_file',file:read(m[1])};
    else if ((m=/^(star|unstar) (.+)$/i.exec(line))) action={action:m[1].toLowerCase(),file:read(m[2])};
    else if ((m=/^(?:schedule|create)\s+(?:(?:an? )?(event|meeting)\s+)?(.+?) (?:on |for |at )?(today|tomorrow|\d{4}-\d\d-\d\d)(?:[T ](?:at )?(\d{1,2}(?::\d{2})?\s*(?:am|pm)?))?(?:\s*(?:to|until)\s*(\d{1,2}(?::\d{2})?\s*(?:am|pm)?))?$/i.exec(line))) {
      const day=read(m[3]);
      action={action:m[1]?.toLowerCase()==='meeting'?'schedule_meeting':'schedule_event',title:read(m[2]),start:day+(m[4]?'T'+assistantClockTime(m[4]):''),end:m[5]?day+'T'+assistantClockTime(m[5]):''};
    } else if ((m=/^draft (?:an? )?email(?: to (\S+?))? (?:about|with subject|titled) (.+?)(?:\s*:\s*(.+))?$/is.exec(line)))
      action={action:'draft_email',to:read(m[1]),subject:read(m[2]),body:read(m[3])};
    if (!action) {
      if (parts.length>1 && actions.length) throw Error('I could not interpret “'+read(raw)+'”. No steps were applied.');
      return null;
    }
    actions.push(action);
  }
  return validateAssistantActions(actions);
}

function assistantClockTime(text) {
  const [,hours,minutes,period]=/^(\d{1,2})(?::(\d{2}))?\s*(am|pm)?$/i.exec(text.trim());
  if(period && (+hours<1 || +hours>12))throw Error('Use a time between 1 and 12 with AM or PM.');
  const hour=period ? +hours%12+(period.toLowerCase()==='pm'?12:0) : +hours;
  return String(hour).padStart(2,'0')+':'+(minutes || '00');
}

function assistantCalendarValue(input) {
  let value=input.trim().replace(/^(today|tomorrow)(?=T|$)/i,day=>{
    const d=new Date();if(day.toLowerCase()==='tomorrow')d.setDate(d.getDate()+1);
    return calendarTime(d,true);
  });
  const match=/^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d))?$/.exec(value);
  if(!match)throw Error('Use a date like 2026-12-15 or a local time like 2026-12-15T09:30.');
  const date=calendarDate(value);
  if(Number.isNaN(+date) || calendarTime(date,!match[4])!==value)throw Error('That date or time does not exist.');
  return value;
}

function assistantWrittenContent(type,text) {
  let content;
  try { content=JSON.parse(text); } catch { throw Error('Scout returned invalid file content.'); }
  if(type==='Doc' && typeof content==='string' && content.trim())return content;
  if(type==='Form' && Array.isArray(content) && content.length && content.length<=80 &&
      content.every(question=>typeof question==='string' && question.trim())){
    return {description:'',questions:content,fields:content.map(label=>({id:crypto.randomUUID(),label,type:'text',required:false,options:[]})),responses:[]};
  }
  if(Array.isArray(content) && content.length && content.length<=500 && content.every(row=>Array.isArray(row) && row.length &&
      row.length<=64 && row.every(cell=>typeof cell==='string' || (type!=='Slide' && Number.isFinite(cell))))){
    if(type==='Slide' && content.every(row=>row.length===2))return content;
    if(type==='Sheet')return content.map(row=>row.map(String));
    if(type==='Chart'){
      const report=Object.assign(newChartReport(),chartDataset(content));
      report.source.name='Data supplied or generated for this request';
      const metrics=chartMeasures(report).slice(0,6);
      report.pages[0].visuals.push(...(metrics.length ? metrics.map(y=>({...newReportVisual(report),y})) : [newReportVisual(report)]));
      return report;
    }
  }
  throw Error('Scout returned content that does not fit the requested file type.');
}

function prepareAssistantActions(actions,scope,attached,priorId) {
  validateAssistantActions(actions);
  let next=[...files],openEdit,openFile;
  const records=[],links=new Map(),lines=[];
  const permitted=new Set([scope?.item?.id,scope?.parent,...(scope?.items || []).map(f=>f.id),...attached.map(s=>s.file?.id)].filter(Boolean));
  const parent=scope?.parent ?? scope?.item?.parent;
  if(parent && !files.some(f=>f.id===parent && isContainer(f) && !f.trash))throw Error('The selected folder is no longer available.');
  if(scope?.readRoot){
    const selected=files.find(f=>f.id===scope.readRoot && !f.trash);
    if(!selected)throw Error('The selected reading folder is no longer available.');
    const allowed=new Set([...fileTree(selected).filter(f=>!f.trash).map(f=>f.id),...attached.map(s=>s.file?.id)]);
    for(const id of permitted)if(!allowed.has(id))permitted.delete(id);
  }
  let lastStep;
  let last=priorId && permitted.has(priorId)?priorId:scope?.item?.id || scope?.parent;
  const matches=(a,b)=>a.trim().toLowerCase()===b.trim().toLowerCase();
  function resolve(name,filter=()=>true) {
    let candidates=next.filter(f=>permitted.has(f.id) && !f.trash && !f.assistantChat && filter(f));
    if (/^(it|this|this file|this project|that project|this folder|that folder|this note)$/i.test(name)){
      const focused=/^this\b/i.test(name) && (scope?.item?.id || activeEditor?.readFile()?.id || scope?.parent);
      const id=lastStep && candidates.some(f=>f.id===lastStep)?lastStep:focused && candidates.some(f=>f.id===focused)?focused:last;
      candidates=candidates.filter(f=>f.id===id);
    }
    else candidates=candidates.filter(f=>f.id===name || matches(f.name,name));
    if(candidates.length!==1)throw Error(candidates.length?'More than one item is named “'+name+'”. Choose a project or attach the exact item.':'Could not find “'+name+'” in the selected context. Choose its project, open its page, or attach it.');
    return candidates[0];
  }
  function destination(name) {
    if(!name)return scope?.parent ?? scope?.item?.parent ?? null;
    if(/^(home|workspace root)$/i.test(name))return null;
    return resolve(name,isContainer).id;
  }
  function checkName(name,parent,type,id) {
    if(next.some(f=>!f.trash && f.id!==id && f.type===type && f.parent===parent && matches(f.name,name)))
      throw Error('“'+name+'” already exists in that location.');
  }
  function keep(file,label) {
    next=next.some(f=>f.id===file.id)?next.map(f=>f.id===file.id?file:f):[...next,file];
    permitted.add(file.id);last=lastStep=file.id;links.set(file.id,{id:file.id,name:file.name});lines.push(label);
  }
  for(const a of actions){
    if(['create_project','create_folder','create_note','create_file','write_file'].includes(a.action)){
      if(['create_file','write_file'].includes(a.action) && !['Doc','Slide','Sheet','Chart','Form','Drawing'].includes(a.fileType))throw Error('Choose a supported workspace file type.');
      const type=a.fileType || {create_project:'Project',create_folder:'Folder',create_note:'Note'}[a.action];
      const parent=destination(a.destination),name=a.name.trim();
      checkName(name,parent,type);
      const content=a.action==='write_file' ? assistantWrittenContent(type,a.text) : a.text;
      keep({...create(type,name,content),parent},'Created '+type.toLowerCase()+' “'+name+'”.');
    } else if(a.action==='open_file'){
      if(/^(?:workspace|workspace root|workspace home)$/i.test(a.file.trim())){
        openFile=null;
        lines.push('Opening Workspace Home.');
        continue;
      }
      const file=resolve(a.file);
      openFile=last=lastStep=file.id;
      links.set(file.id,{id:file.id,name:file.name});
    } else if(['schedule_event','schedule_meeting','draft_email'].includes(a.action)){
      let record;
      if(a.action!=='draft_email'){
        const when=assistantCalendarValue(a.start),allDay=when.length===10;
        const until=calendarDate(when);
        if(allDay)until.setDate(until.getDate()+1);else until.setTime(+until+3600000);
        const end=a.end?assistantCalendarValue(a.end):calendarTime(until,allDay);
        if(end.length!==when.length || end<=when)throw Error('Choose an end after the start using the same date format.');
        record={id:crypto.randomUUID(),type:a.action==='schedule_meeting'?'meeting':'event',title:a.title.trim(),when,end,allDay,body:'',guests:[],availability:'busy'};
        lines.push('Scheduled “'+record.title+'” on the workspace calendar for '+when.replace('T',' ')+'.');
      }else{
        const to=(a.to || '').trim();
        if(to && to.split(',').some(email=>!/^\s*[^\s@,]+@[^\s@,]+\.[^\s@,]+\s*$/.test(email)))throw Error('Check the recipient email address.');
        record={id:crypto.randomUUID(),type:'draft',title:a.subject.trim(),recipient:to,body:a.body || '',updated:Date.now()};
        lines.push('Saved email draft “'+record.title+'”.');
      }
      records.push(record);links.set(record.id,{id:record.id,record:true,name:record.title});
    } else if(['add_task','update_task','set_task_status'].includes(a.action)){
      const project=resolve(a.project,f=>f.type==='Project'),tasks=[...(project.tasks || [])];
      const existing=tasks.filter(t=>matches(t.title,a.title));
      const due=a.due?assistantCalendarValue(a.due):'';
      if(due.length>10)throw Error('Use a date for the task deadline.');
      if(a.action==='add_task'){
        if(existing.length)throw Error('“'+a.title+'” is already on this board.');
        tasks.push({id:crypto.randomUUID(),title:a.title.trim(),status:'To do',due,assignee:(a.assignee || '').trim(),description:'',fileId:null});
        keep({...project,tasks,updated:Date.now()},'Added “'+a.title+'” to '+project.name+'.');
      }else{
        if(existing.length!==1)throw Error('Choose a single existing task named “'+a.title+'” in '+project.name+'.');
        const index=tasks.indexOf(existing[0]);
        if(a.action==='update_task'){
          const assignee=a.assignee?.trim();
          if(!assignee && !due)throw Error('Supply an assignee or a due date.');
          tasks[index]={...tasks[index],...(assignee?{assignee}:{}),...(due?{due}:{})};
          keep({...project,tasks,updated:Date.now()},'Updated “'+a.title+'” in '+project.name+'.');
          continue;
        }
        const stage=projectStages.find(s=>matches(s,a.status));
        if(!stage)throw Error('Choose To do, In progress, or Done.');
        tasks[index]={...tasks[index],status:stage};
        keep({...project,tasks,updated:Date.now()},'Marked “'+a.title+'” '+stage+' in '+project.name+'.');
      }
    }else{
      const file=resolve(a.file);
      let base=file;
      if(activeEditor?.readFile()?.id===file.id) {
        if(!openEdit){
          base=activeEditor.assistantBase(file);
          openEdit=file.id;
        }
      }
      const updated={...base,updated:Date.now()};
      let label;
      if(a.action==='rename'){
        updated.name=a.name.trim();checkName(updated.name,file.parent,file.type,file.id);
        label='Renamed “'+file.name+'” to “'+updated.name+'”.';
      }else if(a.action==='move'){
        if(!a.destination?.trim())throw Error('Choose a destination folder or project.');
        const parent=destination(a.destination);
        const seen=new Set([file.id]);let ancestor=parent;
        while(ancestor){if(seen.has(ancestor))throw Error('A folder cannot move inside itself.');seen.add(ancestor);ancestor=next.find(f=>f.id===ancestor)?.parent;}
        checkName(file.name,parent,file.type,file.id);updated.parent=parent;label='Moved “'+file.name+'” to '+(next.find(f=>f.id===parent)?.name || 'Home')+'.';
      }else if(a.action==='append_note'){
        if(file.type!=='Note' || !a.text?.trim())throw Error('Choose a note and supply the text to append.');
        updated.content=[base.content,a.text.trim()].filter(Boolean).join('\n');label='Updated note “'+file.name+'”.';
      }else{
        updated.starred=a.action==='star';label=(updated.starred?'Starred':'Unstarred')+' “'+file.name+'”.';
      }
      keep(updated,label);
    }
  }
  return {files:next,records,openEdit,openFile,links:[...links.values()],text:lines.join('\n') || 'Here’s the workspace item you asked for.'};
}

if(typeof module!=='undefined' && module.exports) module.exports={assistantActionTool,validateAssistantActions};

function commitAssistantActions(plan, thread, webCitations) {
  const message={id:crypto.randomUUID(),role:'assistant',at:Date.now(),text:plan.text,links:plan.links,...(webCitations?{webCitations}:{})};
  const updated={...thread,updated:Date.now(),content:[...thread.content,message]};
  const withReply=plan.files.map(f=>f.id===thread.id?updated:f);
  const fileKey='synchronous.files';
  const currentFiles=JSON.parse(workspaceStorage.getItem(fileKey) || 'null') || files;
  const mergedFiles=mergeChangedRecords(files,withReply,currentFiles);
  const previousRecords=workspaceStorage.getItem(recordsKey);
  const mergedRecords=mergeChangedRecords(workspaceRecords,[...workspaceRecords,...plan.records],JSON.parse(previousRecords || '[]'));
  const fileData=JSON.stringify(mergedFiles);
  if(plan.records.length)workspaceStorage.setItem(recordsKey,JSON.stringify(mergedRecords));
  try { workspaceStorage.setItem(fileKey,fileData); }
  catch(error){
    if(plan.records.length){
      if(previousRecords===null)workspaceStorage.removeItem(recordsKey);
      else workspaceStorage.setItem(recordsKey,previousRecords);
    }
    throw error;
  }
  files=mergedFiles;workspaceRecords=mergedRecords;
  if(plan.openEdit)activeEditor?.acceptAssistantFile?.(files.find(f=>f.id===plan.openEdit));
  render();
}
