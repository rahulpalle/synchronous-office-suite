// Stable question IDs keep exported response columns aligned when the form changes.
function formResponseRows(entries,fields=[]) {
  const columns=new Map(fields.map(field=>[field.id,field.label]));
  const keyFor=answer=>answer.id || 'legacy:'+answer.question;
  for(const response of entries)for(const answer of response.answers){
    const key=keyFor(answer);
    if(!columns.has(key))columns.set(key,answer.question);
  }
  const grade=entries.some(entry=>entry.score);
  return [['Submitted',...(grade?['Score','Possible points']:[]),...columns.values()],...entries.map(response=>{
    const answers=new Map(response.answers.map(answer=>[keyFor(answer),Array.isArray(answer.answer)?answer.answer.join('\n'):answer.answer]));
    return [new Date(response.at).toISOString(),...(grade?[response.score?.earned,response.score?.total]:[]),
      ...Array.from(columns.keys(),key=>answers.get(key) ?? '')];
  })];
}

function formShareKeys(id) {
  try{return JSON.parse(workspaceStorage.getItem(shareKey({id})) || 'null');}catch{return null;}
}

async function linkedFormRows(sheet) {
  const form=files.find(file=>file.id===sheet.responseSourceForm && file.type==='Form' && !file.trash);
  if(!form)throw Error('The linked form is unavailable.');
  const responses=form.content.responses || [];
  const keys=formShareKeys(sheet.responseSourceForm);
  if(!keys)return formResponseRows(responses,form.content.fields);
  const remote=await shareRequest(keys,'GET',undefined,{signal:AbortSignal.timeout(12000)});
  return formResponseRows(mergeFormResponses(responses,remote.responses),remote.item.fields);
}

function mergeFormResponses(local,remote) {
  const merged=new Map(local.map(response=>[response.id || response,response]));
  for(const response of remote)if(!merged.has(response.id))merged.set(response.id,response);
  return [...merged.values()].sort((a,b)=>a.at-b.at);
}

// Commit new tasks in the same workspace write as their responses. Editing fields,
// reopening the form or importing the same responses again must not recreate tasks.
function withResponseTasks(before, after, records) {
  if (after.type !== 'Form' || !after.content.createResponseTasks) return records;
  const project = records.find(f => f.id === after.parent && f.type === 'Project' && !f.trash);
  if (!project) return records;
  const seen = new Set((before?.content.responses || []).map(r => r.id));
  const fresh = (after.content.responses || []).filter(r => r.id && !seen.has(r.id));
  if (!fresh.length) return records;
  const tasks = fresh.map(response => {
    const answers = response.answers.map(a => Array.isArray(a.answer) ? a.answer.join(', ') : String(a.answer ?? ''));
    return {id:crypto.randomUUID(), title:(answers.find(a => a.trim()) || after.name + ' response').slice(0,300),
      status:projectStages[0], assignee:'', due:'', description:response.answers.map((a,i) => a.question + ': ' + answers[i]).join('\n'),
      fileId:after.id};
  });
  return records.map(f => f.id === project.id ? {...project, updated:Date.now(), tasks:[...(project.tasks || []), ...tasks]} : f);
}

async function buildResponseWorkbook(rows) {
  const library=await chartLibrary('workbook'),book=library.utils.book_new();
  library.utils.book_append_sheet(book,library.utils.aoa_to_sheet(rows),'Responses');
  return new Blob([library.write(book,{type:'array',bookType:'xlsx'})],{
    type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
}

async function createResponseSnapshot(file,rows,name) {
  const sheet={...create('Sheet',name),parent:file.parent,officeExtension:'xlsx'};
  const saved=await commitOfficeBlob(sheet,undefined,await buildResponseWorkbook(rows));
  if(window.betaAccount)await betaFlush();
  return saved;
}

function linkedResponseSheet(file,surface,actions) {
  const toolbar=element('div','','app-ribbon'), area=element('section','','report-data');
  const status=element('p','','report-muted'), body=element('div');
  status.setAttribute('role','status');
  let rows=[], loading=false, copying=false, disposed=false, signature='';
  async function refresh(){
    if(loading || disposed)return;
    loading=true;
    refreshButton.disabled=true;
    try{
      const next=await linkedFormRows(file);
      if(disposed)return;
      const key=JSON.stringify(next);
      if(key!==signature){
        rows=next;signature=key;
        body.replaceChildren(reportTable(rows[0],rows.slice(1)));
      }
      const source=formShareKeys(file.responseSourceForm)?'the published form':'the form';
      const count=rows.length-1;
      status.textContent=count+(count===1?' response':' responses')+' · Linked to '+source;
      copy.disabled=copying;
    }catch(error){if(!disposed)status.textContent=error.message;}
    finally{loading=false;refreshButton.disabled=false;}
  }
  const refreshButton=ribbonTool('Refresh responses','refresh',refresh,true);
  const copy=ribbonTool('Create editable copy','copy',async()=>{
    copying=copy.disabled=true;
    try{
      const fresh=await linkedFormRows(file);
      const saved=await createResponseSnapshot(file,fresh,file.name+' · Editable copy');
      if(!disposed)openWorkspaceFile(saved);
    }catch(error){workspaceAlert(error.message);}
    finally{copying=copy.disabled=false;}
  },true);
  copy.disabled=true;
  toolbar.append(actions,refreshButton);
  toolbar.append(ribbonTool('Build report','chart',()=>reportFromWorksheet(file),true));
  const sourceForm=files.find(f=>f.id===file.responseSourceForm && !f.trash);
  if(sourceForm)toolbar.append(ribbonTool('Open source form','form',()=>{
    const current=files.find(f=>f.id===sourceForm.id && !f.trash);
    if(current)openWorkspaceFile(current);
    else status.textContent='The linked form is unavailable.';
  },true));
  if(canRunOffice)toolbar.append(copy);
  area.append(status,body);
  surface.append(toolbar,area);
  refresh();
  const poll=setInterval(()=>{if(!document.hidden)refresh();},4000);
  return ()=>{disposed=true;clearInterval(poll);};
}

function formEditor(file, surface, editorForm, fileName) {
  const types = { text:'Short answer', paragraph:'Paragraph', radio:'Multiple choice',
    checkbox:'Checkboxes', select:'Dropdown', number:'Number', date:'Date', time:'Time', email:'Email',
    scale:'Linear scale', 'radio-grid':'Multiple-choice grid', 'checkbox-grid':'Checkbox grid' };
  const choiceType = type => ['radio','checkbox','select'].includes(type);
  const makeQuestion = (label = '') => ({ id:crypto.randomUUID(), label, type:'text', required:false, options:[] });
  const fields = file.content.fields ? structuredClone(file.content.fields) : (file.content.questions || []).map(makeQuestion);
  if (!fields.length) fields.push(makeQuestion());
  const responses = [...(file.content.responses || [])];
  const toolbar = element('div','','app-ribbon');
  const builder = element('section','','form-builder');
  let brand=validFormBrand(file.content.brand)?file.content.brand:null;
  const kit=field('Brand kit','select','',builder);
  fillBrandPicker(kit,'Workspace styling');
  if(brand){kit.add(new Option(brand.name+' (applied)','applied'));kit.value='applied';}
  const previousBrand=brand;
  kit.onchange=()=>{
    const chosen=availableBrands().find(option=>option.id===kit.value);
    brand=kit.value==='applied'?previousBrand:chosen?{name:chosen.name,headingFont:chosen.headingFont,logo:chosen.logo,
      background:'#'+chosen.colors[0],text:'#'+chosen.colors[1],accent:'#'+chosen.colors[2]}:null;
    changed();
  };
  const description = field('Description','textarea',file.content.description || '',builder);
  const responseTasks = element('input');
  responseTasks.type = 'checkbox';
  responseTasks.checked = Boolean(file.content.createResponseTasks);
  if (files.some(item => item.id === file.parent && item.type === 'Project' && !item.trash)) {
    const rule = element('label', '', 'form-task-rule');
    rule.append(responseTasks, 'Create a project task for each saved or imported response');
    builder.append(rule);
  }
  const cards = element('div','','form-questions');
  builder.append(cards);
  const detail = element('section','','form-detail');
  surface.append(toolbar,builder,detail);
  function changed() { editorForm.dispatchEvent(new Event('input',{bubbles:true})); }
  function markEdited() { builder.hidden = false; detail.replaceChildren(); }
  let moveChecks=[];
  function refreshMoves(){for(const check of moveChecks)check();}
  function renderFields() {
    moveChecks=[];
    cards.replaceChildren();
    for (const [index, question] of fields.entries()) {
      const card = element('fieldset','','form-question');
      card.append(element('legend','Question ' + (index + 1)));
      const title = field('Question','input',question.label,card);
      title.placeholder = 'Enter a question';
      title.oninput = () => { question.label = title.value; };
      const typeLabel = element('label','Answer type');
      const select = element('select');
      select.setAttribute('aria-label','Answer type');
      for (const [value,label] of Object.entries(types)) select.add(new Option(label,value));
      select.value = question.type;
      typeLabel.append(select); card.append(typeLabel);
      select.onchange = () => {
        question.type = select.value;
        if ((choiceType(question.type) || isFormGrid(question.type)) && !question.options.length) question.options = ['Option 1','Option 2'];
        if(question.type==='scale')question.options=['1','2','3','4','5'];
        if(isFormGrid(question.type) && !question.rows?.length)question.rows=[{id:crypto.randomUUID(),label:'Row 1'}];
        renderFields(); changed();
      };
      if (choiceType(question.type) || isFormGrid(question.type)) {
        const options = field(isFormGrid(question.type)?'Columns (one per line)':'Choices (one per line)','textarea',question.options.join('\n'),card);
        options.oninput = () => { question.options = options.value.split('\n'); };
      }
      if(isFormGrid(question.type)){
        for(const [i,row] of question.rows.entries()){
          const line=element('div','','form-grid-row'),text=field('Row '+(i+1),'input',row.label,line);
          text.maxLength=500;text.oninput=()=>{row.label=text.value;};
          const remove=ribbonTool('Remove row '+(i+1),'trash',()=>{question.rows.splice(i,1);renderFields();changed();});
          remove.disabled=question.rows.length===1;line.append(remove);card.append(line);
        }
        const add=button('Add grid row',()=>{question.rows.push({id:crypto.randomUUID(),label:'Row '+(question.rows.length+1)});renderFields();changed();});
        add.disabled=question.rows.length>=50;card.append(add);
      }
      if(question.type==='scale'){
        const min=field('Scale starts at','select','',card),max=field('Scale ends at','select','',card);
        for(const n of [0,1])min.add(new Option(n,n));
        for(let n=2;n<=10;n++)max.add(new Option(n,n));
        min.value=question.options[0];max.value=question.options.at(-1);
        min.onchange=max.onchange=()=>{question.options=Array.from({length:Number(max.value)-Number(min.value)+1},(_,i)=>String(Number(min.value)+i));changed();};
      }
      const settings=element('details');
      settings.append(element('summary','Section and branching'));
      const section=field('Section name','input',question.section || '',settings);
      section.oninput=()=>{question.section=section.value.trim();};
      const candidates=fields.slice(0,index).filter(q=>['radio','select'].includes(q.type) && q.options.some(v=>v.trim()));
      if(candidates.length) {
        const condition=element('select');condition.setAttribute('aria-label','Show question when');
        condition.add(new Option('Always show',''));
        for(const q of candidates) condition.add(new Option(q.label || 'Question '+(fields.indexOf(q)+1),q.id));
        condition.value=question.showIf?.id || '';settings.append(condition);
        const match=element('select');match.setAttribute('aria-label','Matching answer');settings.append(match);
        function choices() {
          const source=candidates.find(q=>q.id===condition.value);
          match.hidden=!source;match.replaceChildren();
          if(source)for(const value of source.options.map(v=>v.trim()).filter(Boolean))match.add(new Option(value,value));
          if(source?.options.includes(question.showIf?.value))match.value=question.showIf.value;
        }
        const update=()=>{question.showIf=condition.value?{id:condition.value,value:match.value}:undefined;refreshMoves();changed();};
        condition.onchange=()=>{choices();update();}; match.onchange=update;choices();
      }
      if(choiceType(question.type)) {
        const grading=element('details');grading.append(element('summary','Answer key'));
        const points=field('Points','input',question.grade?.points || 0,grading);points.type='number';points.min=0;points.max=1000;
        const choices=element('select');choices.multiple=question.type==='checkbox';choices.setAttribute('aria-label','Correct answer');
        function refreshChoices() {
          choices.replaceChildren();
          if(!choices.multiple)choices.add(new Option('Choose an answer',''));
          for(const option of question.options.map(v=>v.trim()).filter(Boolean)){
            const item=new Option(option,option);item.selected=question.grade?.correct?.includes(option) || false;choices.add(item);
          }
        }
        function updateGrade() {
          const correct=[...choices.selectedOptions].map(option=>option.value).filter(Boolean);
          question.grade={points:Number(points.value),correct};changed();
        }
        grading.ontoggle=()=>{if(grading.open)refreshChoices();};
        points.oninput=choices.onchange=updateGrade;grading.append(choices);settings.append(grading);
      }
      card.append(settings);
      const actions = element('div','','question-actions');
      const label = element('label');
      const required = element('input');
      required.type = 'checkbox'; required.checked = question.required;
      required.onchange = () => { question.required = required.checked; };
      label.append(required,document.createTextNode('Required'));
      const action = (name,icon,fn,disabled=false) => {
        const control = ribbonTool(name,icon,() => { fn(); renderFields(); changed(); });
        control.disabled = disabled;
        return control;
      };
      const moveQuestion=(offset,name,icon)=>{
        const neighbor=fields[index+offset];
        const control=action(name,icon,()=>fields.splice(index+offset,0,fields.splice(index,1)[0]));
        const check=()=>{
          const crossesBranch=neighbor && (offset<0 ? question.showIf?.id===neighbor.id : neighbor.showIf?.id===question.id);
          control.disabled=!neighbor || Boolean(crossesBranch);
          control.title=crossesBranch?'The question that controls this branch must come first.':name;
        };
        moveChecks.push(check);check();
        return control;
      };
      actions.append(label,
        moveQuestion(-1,'Move question up','up'),
        moveQuestion(1,'Move question down','down'),
        action('Duplicate question','copy',() => fields.splice(index+1,0,{...structuredClone(question),id:crypto.randomUUID()})),
        action('Remove question','trash',() => fields.splice(index,1)));
      card.append(actions); cards.append(card);
    }
  }
  function schema() {
    const definitions=fields.filter(q=>q.label.trim()).map(q=>({...q,label:q.label.trim(),options:[...new Set(q.options.map(o=>o.trim()).filter(Boolean))]}));
    for(const [i,q] of definitions.entries()) {
      if(isFormGrid(q.type))q.rows=q.rows.map((r,j)=>({id:r.id,label:r.label.trim() || 'Row '+(j+1)}));
      else delete q.rows;
      if(q.grade && (!choiceType(q.type) || !Number.isInteger(q.grade.points) || q.grade.points<=0 || q.grade.points>1000 || !q.grade.correct.length ||
        !q.grade.correct.every(answer=>q.options.includes(answer))))delete q.grade;
      if(q.showIf && !definitions.slice(0,i).some(previous=>previous.id===q.showIf.id && ['radio','select'].includes(previous.type) && previous.options.includes(q.showIf.value)))delete q.showIf;
    }
    return definitions;
  }
  function addQuestion() {
    markEdited(); fields.push(makeQuestion()); renderFields(); changed();
    cards.lastElementChild.querySelector('input').focus();
  }
  function responseRows(entries) {
    return formResponseRows(entries);
  }
  function responseCSV(entries) {
    const quote = value => {
      let text = String(value ?? '');
      if (/^[\s]*[=+@-]/.test(text)) text = "'" + text;
      return '"' + text.replaceAll('"','""') + '"';
    };
    downloadFile(file.name + ' responses.csv','text/csv;charset=utf-8','\uFEFF' + responseRows(entries).map(r => r.map(quote).join(',')).join('\r\n'));
  }
  async function openResponseSheet(control,entries) {
    control.disabled=true;
    try {
      const saved=await createResponseSnapshot(file,responseRows(entries),file.name+' responses');
      if(control.isConnected)openWorkspaceFile(saved);
    }catch(error){await workspaceAlert(error.message);}
    finally{control.disabled=false;}
  }
  function responseSummary(entries) {
    const groups=new Map();
    for(const response of entries)for(const answer of response.answers){
      const key=answer.id || 'legacy:'+answer.question;
      if(!groups.has(key))groups.set(key,{name:answer.question,answered:new Set(),choices:new Map()});
      const group=groups.get(key);
      group.name=answer.question;
      const values=Array.isArray(answer.answer)?answer.answer:[answer.answer];
      const valid=[...new Set(values.map(String).filter(value=>value.trim()))];
      if(!valid.length)continue;
      group.answered.add(response);
      for(const value of valid)group.choices.set(value,(group.choices.get(value) || 0)+1);
    }
    const summary=element('section','','response-summary');
    summary.id='response-summary';
    summary.hidden=true;
    summary.setAttribute('aria-label','Response summary');
    const percentage=new Intl.NumberFormat(undefined,{style:'percent',maximumFractionDigits:0});
    for(const group of groups.values()){
      const item=element('section');
      item.append(element('h3',group.name),element('p',group.answered.size+' of '+entries.length+' answered'));
      const list=element('ul');
      const counts=[...group.choices].sort((a,b)=>b[1]-a[1] || a[0].localeCompare(b[0]));
      for(const [value,count] of counts.slice(0,10)){
        const bar=element('meter');
        bar.max=group.answered.size;
        bar.value=count;
        bar.setAttribute('aria-label',count+' selected '+value);
        const line=element('li');
        line.append(element('span',value),bar,element('span',count+' · '+percentage.format(count/group.answered.size)));
        list.append(line);
      }
      if(counts.length>10)item.append(element('p','Showing the 10 most common answers.'));
      item.append(list);summary.append(item);
    }
    return summary;
  }
  function showResponses() {
    builder.hidden = true;
    const heading=element('h2'), status=element('p'), listing=element('div');
    status.setAttribute('role','status');
    detail.replaceChildren(heading,status,listing);
    const keys=formShareKeys(file.id);
    let lastEntries;
    function render(remote) {
      const entries=mergeFormResponses(responses,remote);
      if(lastEntries && lastEntries.length===entries.length && entries.every((entry,index)=>entry===lastEntries[index]))return;
      lastEntries=entries;
      heading.textContent='Responses ('+entries.length+')';
      listing.replaceChildren();
      if(!entries.length){listing.append(element('p','No responses yet.'));return;}
      listing.append(button('Download responses as CSV',()=>responseCSV(entries)));
      if(canRunOffice){
        const open=button('Open responses in Sheets',()=>openResponseSheet(open,entries));
        listing.append(open);
      }
      const summary=responseSummary(entries);
      const summaryToggle=button('Response summary',()=>{
        summary.hidden=!summary.hidden;
        summaryToggle.setAttribute('aria-expanded',String(!summary.hidden));
      });
      summaryToggle.setAttribute('aria-controls',summary.id);
      summaryToggle.setAttribute('aria-expanded','false');
      listing.append(summaryToggle,summary);
      for (const response of [...entries].reverse()) {
        const record = element('details');
        record.append(element('summary',new Date(response.at).toLocaleString()));
        if(response.score)record.append(element('p','Score '+response.score.earned+' / '+response.score.total));
        const answers = element('dl');
        for (const {question,answer} of response.answers) answers.append(element('dt',question),element('dd',Array.isArray(answer) ? answer.join(', ') : answer));
        record.append(answers);listing.append(record);
      }
    }
    render([]);
    const linked=()=>files.find(item=>item.responseSourceForm===file.id && !item.trash);
    const live=button(linked()?'Open linked Sheet':'Link responses to Sheets',async()=>{
      live.disabled=true;
      try {
        const editor=activeEditor;
        const source=editor.isNew() || editor.dirty() ? await editor.saveForInsertion() : editor.readFile();
        if(activeEditor!==editor || !live.isConnected)return;
        let sheet=linked();
        if(!sheet){
          sheet={...create('Sheet',source.name+' · Linked responses'),parent:source.parent,responseSourceForm:source.id};
          if(!save([...files,sheet]))return;
          live.textContent='Open linked Sheet';
        }
        openWorkspaceFile(sheet);
      }catch(error){status.textContent=error.message;}
      finally{live.disabled=false;}
    });
    detail.insertBefore(live,listing);
    if(!keys || !workspaceHasServer)return;
    const refresh=button('Refresh published responses',readPublished);
    detail.insertBefore(refresh,live);
    async function readPublished(){
      if(refresh.disabled)return;
      refresh.disabled=true;
      status.textContent='Checking published responses…';
      try{
        const result=await shareRequest(keys);
        if(!status.isConnected)return;
        render(result.responses);
        status.textContent=result.accepting?'Published form is accepting responses.':'Published form is closed to responses.';
      }catch(error){
        if(status.isConnected)status.textContent=error.status===404?'The published link is unavailable. Saved responses are still here.':error.message;
      }finally{refresh.disabled=false;}
    }
    readPublished();
  }
  function showPreview() {
    const questions = schema();
    if (questions.some(q => (choiceType(q.type) || isFormGrid(q.type)) && !q.options.length)) {
      markEdited();
      const index = fields.findIndex(q => q.label.trim() && (choiceType(q.type) || isFormGrid(q.type)) && !q.options.some(v => v.trim()));
      const input = cards.children[index].querySelector('textarea');
      input.setCustomValidity('Enter at least one choice.'); input.reportValidity();
      input.addEventListener('input',() => input.setCustomValidity(''),{once:true});
      return;
    }
    builder.hidden = true;
    const heading=element('h2',brand?(fileName.value.trim() || file.name):'Preview');
    styleFormHeading(heading,brand);detail.replaceChildren(heading);
    if (!questions.length) { detail.append(element('p','Add a question to preview this form.')); return; }
    if (description.value.trim()) detail.append(element('p',description.value.trim()));
    const readers = formAnswerControls(questions,detail);
    const submit=button(window.betaAccount?'Save response':'Save local response',() => {
      const answers = [];
      for (const {question,read,valid} of readers.filter(r=>r.visible)) {
        const answer = read();
        if (!valid(answer)) return;
        answers.push(...formAnswerEntries(question,answer));
      }
      const response = {id:crypto.randomUUID(),at:Date.now(),answers,score:formScore(questions,answers)};
      responses.push(response); editorForm.requestSubmit();
      if (!files.find(item => item.id === file.id)?.content.responses?.some(r => r.id === response.id)) { responses.pop(); return; }
      showResponses();
    });detail.append(submit);readers.setSubmit(submit);
  }
  toolbar.append(ribbonGroup('Build',ribbonTool('Edit questions','form',markEdited,true),ribbonTool('Add question','plus',addQuestion,true)),
    ribbonGroup('View',ribbonTool('Preview questions','form',showPreview,true),ribbonTool('Responses','bullets',showResponses,true)));
  renderFields();
  return () => { const definitions = schema(); return {description:description.value.trim(),fields:definitions,questions:definitions.map(q => q.label),responses:[...responses],...(responseTasks.checked?{createResponseTasks:true}:{}),...(brand?{brand}:{})}; };
}
