const projectStages=['To do','In progress','Done'];

function projectWorkflowDialog() {
  if (!closeEditor(projectWorkflowDialog)) return;
  const parent = folder && files.find(item => item.id === folder && !item.trash);
  const inProject = parent?.type === 'Project';
  const dialog = $('file-action-dialog'), form = element('form', '', 'workflow-builder');
  $('file-action-title').textContent = 'Build workflow';
  const name = field(inProject ? 'Workflow name' : 'Project name', 'input', '', form);
  name.required = true;
  name.maxLength = 120;
  const purpose = field('Objective (optional)', 'textarea', '', form);
  purpose.rows = 2;
  purpose.maxLength = 1500;
  const source = field('Collect data in', 'select', '', form);
  source.add(new Option('Form linked to Sheets', 'form'));
  source.add(new Option('Editable worksheet', 'sheet'));
  const autoTaskLabel = element('label'), autoTask = element('input');
  autoTask.type = 'checkbox';
  autoTaskLabel.append(autoTask, 'Create a task for each saved response');
  form.append(autoTaskLabel);
  source.onchange = () => { autoTaskLabel.hidden = source.value !== 'form'; };
  const schema = element('fieldset'), rows = element('div');
  schema.append(element('legend', 'Fields'), rows);
  const group = element('select'), total = element('select');
  const fields = [];
  function updateChoices() {
    const previousGroup = group.value, previousTotal = total.value;
    group.replaceChildren();
    total.replaceChildren(new Option('Count records', ''));
    for (const item of fields) {
      const label = item.name.value.trim() || 'Unnamed field';
      group.add(new Option(label, item.id));
      if (item.type.value === 'number') total.add(new Option('Sum of ' + label, item.id));
    }
    if (fields.some(f => f.id === previousGroup)) group.value = previousGroup;
    if (fields.some(f => f.id === previousTotal && f.type.value === 'number')) total.value = previousTotal;
    add.disabled = fields.length >= 32;
    fields.forEach(item => { item.remove.disabled = fields.length === 1; });
  }
  function addField(label = '', kind = 'text') {
    const id = crypto.randomUUID(), row = element('div', '', 'workflow-field');
    const input = field('Field name', 'input', label, row);
    input.required = true;
    input.maxLength = 80;
    const type = field('Field type', 'select', '', row);
    for (const [key, text] of [['text','Text'], ['number','Number'], ['date','Date']]) type.add(new Option(text, key));
    type.value = kind;
    const remove = ribbonTool('Remove field', 'close', () => {
      fields.splice(fields.findIndex(item => item.id === id), 1);
      row.remove();
      updateChoices();
    });
    row.append(remove);
    rows.append(row);
    fields.push({id, name:input, type, remove});
    input.oninput = type.onchange = updateChoices;
    updateChoices();
    return input;
  }
  const add = button('Add field', () => addField().focus());
  schema.append(add);
  form.append(schema);
  addField('Category');
  addField('Amount', 'number');
  total.value = fields[1].id;
  const options = element('div', '', 'template-filters');
  for (const [label, select] of [['Group report by', group], ['Report measure', total]]) {
    const wrapper = element('label', label);
    select.setAttribute('aria-label', label);
    wrapper.append(select);
    options.append(wrapper);
  }
  form.append(options);
  const companions = element('fieldset');
  companions.append(element('legend', 'Include in project'));
  const extras = new Map();
  for (const [type, label] of [['Doc','Project brief'], ['Slide','Review slides'], ['Note','Decision log']]) {
    const wrapper = element('label'), check = element('input');
    check.type = 'checkbox';
    check.checked = true;
    wrapper.append(check, label);
    companions.append(wrapper);
    extras.set(type, check);
  }
  const status = element('p');
  status.setAttribute('role', 'status');
  form.addEventListener('input', () => { status.textContent = ''; });
  const actions = element('div', '', 'actions');
  actions.append(element('button', 'Build workflow', 'primary'), button('Cancel', () => dialog.close()));
  form.append(companions, status, actions);
  form.onsubmit = event => {
    event.preventDefault();
    const title = name.value.trim();
    if (!title) { name.focus(); return; }
    if (parent && !files.some(f => f.id === parent.id && !f.trash)) {
      status.textContent = 'This project or folder is no longer available.';
      return;
    }
    const labels = new Set(source.value === 'form' ? ['submitted', 'score', 'possible points'] : []);
    const definitions = [];
    for (const item of fields) {
      const label = item.name.value.trim(), key = label.toLowerCase();
      if (!label || labels.has(key) || /^[=+@-]/.test(label)) {
        status.textContent = !label ? 'Enter a name for each field.' : labels.has(key)
          ? '“' + label + '” is already used as a heading. Choose another field name.'
          : 'Field names cannot start with a formula operator.';
        item.name.focus();
        return;
      }
      labels.add(key);
      definitions.push({id:item.id, label, type:item.type.value, required:false, options:[]});
    }
    const project = inProject ? files.find(f => f.id === parent.id) : create('Project', title);
    const input = definitions.find(f => f.id === group.value);
    const metric = definitions.find(f => f.id === total.value);
    const spec = {title, purpose:purpose.value.trim(), definitions, group:input.label, metric:metric?.label,
      collectForm:source.value === 'form', responseTasks:autoTask.checked, extras:new Set([...extras].filter(([,check]) => check.checked).map(([type]) => type))};
    const {children, tasks} = buildProjectWorkflow(project, spec);
    const siblings = files.filter(f => !f.trash && f.parent === (inProject ? project.id : project.parent));
    const names = new Set((inProject ? children : [project]).map(f => f.name.toLowerCase()));
    if (siblings.some(f => names.has(f.name.toLowerCase()))) {
      status.textContent = 'That name is already in use here. Choose another name.';
      name.focus();
      return;
    }
    const updated = {...project, tasks:[...(project.tasks || []), ...tasks], updated:Date.now()};
    const next = inProject ? files.map(f => f.id === project.id ? updated : f) : [...files, updated];
    if (!save([...next, ...children])) return;
    dialog.close();
    navigate('Home', project.id);
  };
  $('file-action-body').replaceChildren(form);
  dialog.showModal();
  name.focus();
}

function buildProjectWorkflow(project, {title, purpose, definitions, group, metric, collectForm, responseTasks, extras}) {
  const children = [], tasks = [];
  function add(type, label, content) {
    const file = {...create(type, title + ' · ' + label, content), parent:project.id};
    children.push(file);
    return file;
  }
  function task(title, file) {
    tasks.push({id:crypto.randomUUID(), title, status:projectStages[0], assignee:'', due:'', description:'', fileId:file.id});
  }
  const labels = definitions.map(f => f.label);
  const input = collectForm && add('Form', 'Intake', {description:purpose, questions:labels, fields:definitions, responses:[]});
  if (input && responseTasks) input.content.createResponseTasks = true;
  const tab = input ? 'Responses' : 'Data';
  const headers = input ? formResponseRows([], definitions)[0] : labels;
  const worksheet = {name:tab, rows:[headers]};
  if (!input) {
    worksheet.widths = headers.map(label => Math.max(18, label.length + 4));
    worksheet.columnFormats = definitions.map(f => ({text:'Text', number:'General', date:'Date'})[f.type]);
    worksheet.styles = Object.fromEntries(headers.map((_,i) => [columnName(i)+'1',
      {bold:true, font:'Arial', size:11, fill:'#202020', color:'#F5F5F5'}]));
  }
  const sheet = add('Sheet', tab, {worksheets:[worksheet]});
  if (input) sheet.responseSourceForm = input.id;
  const report = newChartReport();
  Object.assign(report, chartDataset([headers], {allowEmpty:true}), {
    source:{name:sheet.name, sheetId:sheet.id, tab, stamp:String(sheet.updated)}, refreshSeconds:30
  });
  const page = report.pages[0];
  page.name = 'Overview';
  page.visuals.push({...newReportVisual(report, 'column'), x:group, y:metric || '', aggregate:metric ? 'Sum' : 'Count'});
  const chart = add('Chart', 'Report', report);
  task(input ? 'Collect responses' : 'Enter data', input || sheet);
  task('Review the report', chart);
  if (extras.has('Doc')) {
    const brief = add('Doc', 'Brief', {html:'<h1>' + xml(title) + '</h1>' +
      (purpose ? '<h2>Objective</h2><p>' + xml(purpose).replaceAll('\n','<br>') + '</p>' : '') +
      '<h2>Data collection</h2><p>' + xml(sheet.name) + '</p><ul>' +
      definitions.map(f => '<li>' + xml(f.label) + ' (' + f.type + ')</li>').join('') + '</ul>'});
    brief.documentPageColor = '000000';
    task('Review the brief', brief);
  }
  if (extras.has('Slide')) {
    const style = {background:'000000', color:'F5F5F5', accent:'BDBDBD', font:'Arial'};
    const slides = add('Slide', 'Review', [[title, purpose, 'cover', '', style],
      ['Measurement plan', (metric ? 'Sum of ' + metric : 'Record count') + ' by ' + group, 'standard', '', style]]);
    task('Prepare the review', slides);
  }
  if (extras.has('Note')) {
    const note = add('Note', 'Decisions', '');
    note.note = {fileIds:[sheet.id, chart.id], items:[], labels:[]};
    task('Record decisions', note);
  }
  return {children, tasks};
}

function renderProjectBoard(project) {
  const board=element('section','','project-board');
  if(project.planningPack===1)board.append(planningProjectHome(project));
  board.setAttribute('aria-label','Project task board');
  const bar=element('header');bar.append(element('h2','Tasks'),pageCreate('Add task','form',()=>projectTaskDialog(project)),ribbonTool('Export project tasks','export',()=>chartExportCsv(project.name+' tasks',[['Project','Task','Status','Assignee','Due date','Description'],...(project.tasks || []).map(t=>[project.name,t.title,t.status,t.assignee || '',t.due || '',t.description || ''])])));
  bar.append(ribbonTool('Import project tasks','import',()=>importProjectsCsv(project)));
  const lanes=element('div','','project-lanes');
  let dragging=null;
  for(const stage of projectStages) {
    const lane=element('section','','project-lane');lane.setAttribute('aria-label',stage);
    lane.ondragover=event=>{
      if(dragging && dragging.status!==stage){event.preventDefault();event.dataTransfer.dropEffect='move';}
    };
    lane.ondrop=event=>{
      if(!dragging || dragging.status===stage)return;
      event.preventDefault();
      const source=dragging;
      dragging=null;
      const current=files.find(file=>file.id===project.id && !file.trash);
      const latest=current?.tasks?.find(task=>task.id===source.id);
      if(!latest || latest.status!==source.status){workspaceAlert('This task changed. Reopen the board to see its current status.');return;}
      save(files.map(file=>file.id===project.id?{...file,updated:Date.now(),tasks:file.tasks.map(task=>
        task.id===source.id?{...task,status:stage}:task)}:file));
    };
    const tasks=(project.tasks || []).filter(task=>task.status===stage);
    lane.append(element('h3',stage+' · '+tasks.length));
    for(const task of tasks) {
      const row=element('article');
      row.draggable=true;
      row.ondragstart=event=>{
        if(event.target!==row)return;
        dragging=task;
        event.dataTransfer.effectAllowed='move';
        event.dataTransfer.setData('text/plain',task.title);
      };
      row.ondragend=()=>{dragging=null;};
      row.append(button(task.title,()=>projectTaskDialog(project,task),'task-title'));
      if(task.assignee || task.due) row.append(element('small',[task.assignee,task.due].filter(Boolean).join(' · ')));
      const file=files.find(item=>item.id===task.fileId && !item.trash);
      if(file) row.append(ribbonTool('Open '+file.name,'link',()=>openWorkspaceFile(file),true));
      lane.append(row);
    }
    lanes.append(lane);
  }
  board.append(bar,lanes);return board;
}
function projectTaskDialog(project,task) {
  const dialog=$('file-action-dialog');
  $('file-action-title').textContent=task?'Edit task':'New task';
  const form=element('form'),title=field('Task name','input',task?.title || '',form);
  title.required=true;title.maxLength=300;
  const desc=field('Description','textarea',task?.description || '',form);
  const assignee=field('Assignee','input',task?.assignee || '',form);
  const due=field('Due date','input','',form);due.type='date';due.value=task?.due || '';
  const stage=field('Status','select','',form);
  for(const name of projectStages) stage.add(new Option(name,name));stage.value=task?.status || projectStages[0];
  const linked=field('Linked file','select','',form);linked.add(new Option('Choose a file',''));
  for(const file of files.filter(f=>!f.trash && !isContainer(f)).sort((a,b)=>a.name.localeCompare(b.name)))
    linked.add(new Option(file.name+' · '+file.type,file.id));
  linked.value=task?.fileId || '';
  const status=element('p');status.setAttribute('role','status');
  function commit(change) {
    const current=files.find(f=>f.id===project.id && !f.trash);
    if(!current || task && JSON.stringify(current.tasks?.find(t=>t.id===task.id))!==JSON.stringify(task)) {
      status.textContent='This task changed. Reopen the board to edit its latest version.';return;
    }
    const list=current.tasks || [];
    const tasks=task ? list.flatMap(t=>t.id===task.id?(change?[change]:[]):[t]) : [...list,change];
    if(save(files.map(f=>f.id===current.id?{...f,tasks,updated:Date.now()}:f))) dialog.close();
  }
  const actions=element('div','','actions');
  actions.append(element('button','Save task','primary'),button('Cancel',()=>dialog.close()));
  if(task) actions.append(button('Delete task',async()=>{if(await workspaceConfirm('Delete this task?', 'Delete task'))commit(null);}));
  form.append(status,actions);form.onsubmit=e=>{
    e.preventDefault();if(!title.value.trim())return title.focus();
    commit({id:task?.id || crypto.randomUUID(),title:title.value.trim(),description:desc.value.trim(),assignee:assignee.value.trim(),due:due.value,status:stage.value,fileId:linked.value || null});
  };
  $('file-action-body').replaceChildren(form);dialog.showModal();title.focus();
}

function importProjectsCsv(target) {
  const headers = ['Project','Task','Status','Assignee','Due date','Description'];
  importCsvDialog(target?'Import project tasks':'Import projects',target
    ? 'Tasks are added to '+target.name+'. Use the Task column for task names.'
    : 'Use one row per task. Matching project names receive new tasks. Leave Task empty to create an empty project.',
    [headers,[target?.name || 'Launch plan','Review design','In progress','','','']],rows=>{
      const batch=rows.map((row,i)=>{
        const name=target?.name || row.project, title=row.task || '';
        if (!name || (target && !title)) throw Error('Row '+(i+2)+' needs a '+(target?'Task':'Project')+' value.');
        const stage=projectStages.find(s=>s.toLowerCase()===(row.status || 'To do').toLowerCase());
        if (!stage) throw Error('Row '+(i+2)+' has an unknown status. Use To do, In progress or Done.');
        const due=row['due date'] || '';
        if (due && (!/^\d{4}-\d{2}-\d{2}$/.test(due) || !Number.isFinite(Date.parse(due)) || new Date(due).toISOString().slice(0,10)!==due)) throw Error('Row '+(i+2)+' needs a valid YYYY-MM-DD date.');
        if(title.length>300) throw Error('Row '+(i+2)+' exceeds the 300-character task title limit.');
        return {name,task:title?{title,status:stage,due,assignee:row.assignee || '',description:row.description || '',fileId:null}:null};
      });
      return ()=>{
        const next=[...files];
        for(const {name,task} of batch){
          const matches=next.filter(f=>f.type==='Project' && !f.trash && (target?f.id===target.id:f.name.toLowerCase()===name.toLowerCase()));
          if(matches.length>1)throw Error('Several projects are named '+name+'. Open the intended project and import its tasks there.');
          if(target && !matches.length)throw Error('This project is no longer available.');
          let project=matches[0];
          if(!project){project=create('Project',name);next.push(project);}
          if(task && !(project.tasks || []).some(t=>['title','status','due','assignee','description'].every(key=>(t[key] || '')===task[key]))){
            next[next.indexOf(project)]={...project,updated:Date.now(),tasks:[...(project.tasks || []),{...task,id:crypto.randomUUID()}]};
          }
        }
        if(!save(next))throw Error('Could not save the imported projects.');
      };
    });
}
