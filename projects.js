const projectStages=['To do','In progress','Done'];
function renderProjectBoard(project) {
  const board=element('section','','project-board');
  board.setAttribute('aria-label','Project task board');
  const bar=element('header');bar.append(element('h2','Tasks'),ribbonTool('Add task','plus',()=>projectTaskDialog(project),true));
  const lanes=element('div','','project-lanes');
  for(const stage of projectStages) {
    const lane=element('section','','project-lane');lane.setAttribute('aria-label',stage);
    const tasks=(project.tasks || []).filter(task=>task.status===stage);
    lane.append(element('h3',stage+' · '+tasks.length));
    for(const task of tasks) {
      const row=element('article');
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
