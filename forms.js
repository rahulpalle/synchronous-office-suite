// Stable question IDs keep exported response columns aligned when the form changes.
function formEditor(file, surface, editorForm) {
  const types = { text:'Short answer', paragraph:'Paragraph', radio:'Multiple choice',
    checkbox:'Checkboxes', select:'Dropdown', number:'Number', date:'Date', email:'Email' };
  const choiceType = type => ['radio','checkbox','select'].includes(type);
  const makeQuestion = (label = '') => ({ id:crypto.randomUUID(), label, type:'text', required:false, options:[] });
  const fields = file.content.fields ? structuredClone(file.content.fields) : (file.content.questions || []).map(makeQuestion);
  if (!fields.length) fields.push(makeQuestion());
  const responses = [...(file.content.responses || [])];
  const toolbar = element('div','','app-ribbon');
  const builder = element('section','','form-builder');
  const description = field('Description','textarea',file.content.description || '',builder);
  const cards = element('div','','form-questions');
  builder.append(cards);
  const detail = element('section','','form-detail');
  surface.append(toolbar,builder,detail);
  function changed() { editorForm.dispatchEvent(new Event('input',{bubbles:true})); }
  function markEdited() { builder.hidden = false; detail.replaceChildren(); }
  function renderFields() {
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
        if (choiceType(question.type) && !question.options.length) question.options = ['Option 1','Option 2'];
        renderFields(); changed();
      };
      if (choiceType(question.type)) {
        const options = field('Choices (one per line)','textarea',question.options.join('\n'),card);
        options.oninput = () => { question.options = options.value.split('\n'); };
      }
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
      actions.append(label,
        action('Move question up','up',() => { fields.splice(index - 1,0,fields.splice(index,1)[0]); },index === 0),
        action('Move question down','down',() => { fields.splice(index + 1,0,fields.splice(index,1)[0]); },index === fields.length-1),
        action('Duplicate question','copy',() => fields.splice(index+1,0,{...structuredClone(question),id:crypto.randomUUID()})),
        action('Remove question','trash',() => fields.splice(index,1)));
      card.append(actions); cards.append(card);
    }
  }
  function schema() {
    return fields.filter(q => q.label.trim()).map(q => ({...q,label:q.label.trim(),options:[...new Set(q.options.map(o => o.trim()).filter(Boolean))]}));
  }
  function addQuestion() {
    markEdited(); fields.push(makeQuestion()); renderFields(); changed();
    cards.lastElementChild.querySelector('input').focus();
  }
  function responseCSV() {
    const columns = new Map();
    const keyFor = answer => answer.id || 'legacy:' + answer.question;
    for (const response of responses) for (const answer of response.answers) columns.set(keyFor(answer),answer.question);
    const quote = value => {
      let text = String(value ?? '');
      if (/^[\s]*[=+@-]/.test(text)) text = "'" + text;
      return '"' + text.replaceAll('"','""') + '"';
    };
    const rows = [['Submitted',...columns.values()],...responses.map(response => {
      const answers = new Map(response.answers.map(a => [keyFor(a),Array.isArray(a.answer) ? a.answer.join('\n') : a.answer]));
      return [new Date(response.at).toISOString(),...Array.from(columns.keys(),id => answers.get(id))];
    })];
    downloadFile(file.name + ' responses.csv','text/csv;charset=utf-8','\uFEFF' + rows.map(r => r.map(quote).join(',')).join('\r\n'));
  }
  function showResponses() {
    builder.hidden = true;
    detail.replaceChildren(element('h2','Responses (' + responses.length + ')'));
    if (!responses.length) detail.append(element('p',window.betaAccount?'No responses yet.':'No responses saved on this browser.'));
    else detail.append(button('Download responses as CSV',responseCSV));
    for (const response of [...responses].reverse()) {
      const record = element('details');
      record.append(element('summary',new Date(response.at).toLocaleString()));
      const answers = element('dl');
      for (const {question,answer} of response.answers) answers.append(element('dt',question),element('dd',Array.isArray(answer) ? answer.join(', ') : answer));
      record.append(answers); detail.append(record);
    }
  }
  function showPreview() {
    const questions = schema();
    if (questions.some(q => choiceType(q.type) && !q.options.length)) {
      markEdited();
      const index = fields.findIndex(q => q.label.trim() && choiceType(q.type) && !q.options.some(v => v.trim()));
      const input = cards.children[index].querySelector('textarea');
      input.setCustomValidity('Enter at least one choice.'); input.reportValidity();
      input.addEventListener('input',() => input.setCustomValidity(''),{once:true});
      return;
    }
    builder.hidden = true;
    detail.replaceChildren(element('h2','Preview'));
    if (!questions.length) { detail.append(element('p','Add a question to preview this form.')); return; }
    if (description.value.trim()) detail.append(element('p',description.value.trim()));
    const readers = formAnswerControls(questions,detail);
    detail.append(button(window.betaAccount?'Save response':'Save local response',() => {
      const answers = [];
      for (const {question,read,valid} of readers) {
        const answer = read();
        if (!valid(answer)) return;
        answers.push({id:question.id,question:question.label,answer});
      }
      if (!answers.some(a => a.answer.length)) { readers[0].control.focus(); return; }
      const response = {id:crypto.randomUUID(),at:Date.now(),answers};
      responses.push(response); editorForm.requestSubmit();
      if (!files.find(item => item.id === file.id)?.content.responses?.some(r => r.id === response.id)) { responses.pop(); return; }
      showResponses();
    }));
  }
  toolbar.append(ribbonGroup('Build',ribbonTool('Edit questions','form',markEdited,true),ribbonTool('Add question','plus',addQuestion,true)),
    ribbonGroup('View',ribbonTool('Preview questions','form',showPreview,true),ribbonTool('Responses','bullets',showResponses,true)));
  renderFields();
  return () => { const definitions = schema(); return {description:description.value.trim(),fields:definitions,questions:definitions.map(q => q.label),responses:[...responses]}; };
}
