// Visibility is evaluated in question order. Hidden answers never activate a later branch.
function formVisibility(fields,values) {
  const answers=new Map();
  return fields.map((field,index)=>{
    const visible=!field.showIf || (answers.has(field.showIf.id) && answers.get(field.showIf.id)===field.showIf.value);
    if(visible) answers.set(field.id,values[index]);
    return visible;
  });
}
function formScore(fields,answers) {
  const byId=new Map(answers.map(answer=>[answer.id,answer.answer]));
  const graded=fields.filter(f=>f.grade && byId.has(f.id));
  if(!graded.length)return null;
  let earned=0,total=0;
  for(const field of graded) {
    const actual=byId.get(field.id), marked=Array.isArray(actual)?actual:[actual];
    total+=field.grade.points;
    if(marked.length===field.grade.correct.length && field.grade.correct.every(choice=>marked.includes(choice)))earned+=field.grade.points;
  }
  return {earned,total};
}
function isFormGrid(type){return type==='radio-grid' || type==='checkbox-grid';}
function validGridAnswer(q,values) {
  if(!Array.isArray(values) || values.length!==q.rows.length)return false;
  return values.every(value=>{
    if(q.type==='radio-grid')return (!q.required && value==='') || q.options.includes(value);
    return Array.isArray(value) && (!q.required || value.length>0) && new Set(value).size===value.length && value.every(v=>q.options.includes(v));
  });
}
function formAnswerEntries(q,value){
  if(isFormGrid(q.type))return q.rows.map((row,i)=>({id:q.id+'/'+row.id,question:q.label+' · '+row.label,answer:value[i]}));
  return [{id:q.id,question:q.label,answer:value}];
}
function validFormBrand(brand){
  return brand && typeof brand==='object' && Object.keys(brand).every(key=>['name','background','text','accent','headingFont','logo'].includes(key)) &&
    typeof brand.name==='string' && brand.name.trim().length>0 && brand.name.length<=70 &&
    [brand.background,brand.text,brand.accent].every(value=>typeof value==='string' && /^#[a-f0-9]{6}$/i.test(value)) &&
    typeof brand.headingFont==='string' && /^[a-z0-9 -]{1,60}$/i.test(brand.headingFont) &&
    typeof brand.logo==='string' && (brand.logo==='' || brand.logo.length<=132000 && /^data:image\/png;base64,iVBORw0KGgo[A-Za-z0-9+/]*={0,2}$/.test(brand.logo));
}
function styleFormHeading(heading,brand){
  if(!validFormBrand(brand))return;
  heading.classList.add('form-brand-heading');
  heading.style.backgroundColor=brand.background;heading.style.color=brand.text;
  heading.style.borderColor=brand.accent;heading.style.fontFamily=brand.headingFont+', sans-serif';
  if(brand.logo){
    const logo=document.createElement('img');logo.src=brand.logo;logo.alt='';heading.prepend(logo);
  }
}
if(typeof module!=='undefined' && module.exports) module.exports={formVisibility,formScore,isFormGrid,validGridAnswer,formAnswerEntries,validFormBrand};

function formAnswerControls(questions, host) {
  function node(tag, text, className) {
    const el = document.createElement(tag);
    if (text) el.textContent = text;
    if (className) el.className = className;
    return el;
  }
  const readers = questions.map(question => {
      const group = node('fieldset','','response-question');
      group.append(node('legend',question.label + (question.required ? ' *' : '')));
      host.append(group);
      let control, read;
      if(isFormGrid(question.type)) {
        const wrapper=node('div','','form-grid-scroll'),table=node('table');
        const header=table.createTHead().insertRow();header.append(node('th',''));
        for(const option of question.options)header.append(node('th',option));
        const body=table.createTBody(),multiple=question.type==='checkbox-grid';
        const inputs=question.rows.map(row=>{
          const tr=body.insertRow(),heading=node('th',row.label);heading.scope='row';tr.append(heading);
          return question.options.map(option=>{
            const input=node('input');input.type=multiple?'checkbox':'radio';input.name=question.id+'/'+row.id;input.value=option;
            input.setAttribute('aria-label',row.label+' · '+option);tr.insertCell().append(input);return input;
          });
        });
        wrapper.append(table);group.append(wrapper);control=inputs[0][0];
        read=()=>inputs.map(row=>{const values=row.filter(input=>input.checked).map(input=>input.value);return multiple?values:values[0] || '';});
      } else if (question.type === 'checkbox' || question.type === 'radio' || question.type==='scale') {
        const choices=node('div', '',question.type==='scale'?'form-scale':'');
        group.append(choices);
        for (const option of question.options) {
          const label = node('label');
          const input = node('input');
          input.type = question.type==='scale'?'radio':question.type; input.name = question.id; input.value = option;
          label.append(input,document.createTextNode(option)); choices.append(label);
        }
        control = group.querySelector('input');
        read = () => {
          const selected = Array.from(group.querySelectorAll(':checked'),input => input.value);
          return question.type === 'checkbox' ? selected : selected[0] || '';
        };
      } else {
        control = node(question.type === 'select' ? 'select' : question.type === 'paragraph' ? 'textarea' : 'input');
        if (question.type === 'select') {
          control.add(new Option('Choose an option',''));
          for (const option of question.options) control.add(new Option(option,option));
        } else {
          if (control.tagName === 'INPUT') control.type = question.type;
          if (question.type === 'number') control.step = 'any';
          control.placeholder = 'Your answer';
        }
        control.setAttribute('aria-label',question.label); group.append(control);
        read = () => control.value.trim();
      }
      const error=node('p','','response-error');
      error.id='answer-error-'+crypto.randomUUID();
      error.setAttribute('role','alert');
      error.hidden=true;
      group.append(error);
      group.oninput=()=>{
        error.hidden=true;
        error.textContent='';
        control.removeAttribute('aria-invalid');
        control.removeAttribute('aria-describedby');
      };
      function valid(answer) {
        const missing=isFormGrid(question.type)?!validGridAnswer(question,answer):question.required && !answer.length;
        if (!missing && control.validity.valid) return true;
        error.textContent=missing ? (isFormGrid(question.type)?'Select an answer in every required row.':'Answer this required question.') : control.validationMessage;
        error.hidden=false;
        control.setAttribute('aria-invalid','true');
        control.setAttribute('aria-describedby',error.id);
        control.focus();
        return false;
      }
      return { question, read, control, group, valid };
    });
  let current=0, submit;
  const pages=[];
  for (const [index,question] of questions.entries()) {
    const name=question.section || '';
    if(!pages.length || pages.at(-1).name!==name) pages.push({name,indices:[]});
    pages.at(-1).indices.push(index);
  }
  const navigation=node('div','','form-navigation');
  const caption=node('strong'),back=node('button','Back'),next=node('button','Next');
  back.type=next.type='button'; navigation.append(caption,back,next);host.append(navigation);
  function refresh() {
    const visible=formVisibility(questions,readers.map(r=>r.read()));
    const available=pages.map((page,index)=>page.indices.some(i=>visible[i])?index:-1).filter(i=>i>=0);
    if(!available.includes(current))current=available.find(i=>i>=current) ?? available.at(-1) ?? 0;
    const position=available.indexOf(current);
    readers.forEach((r,i)=>{r.visible=visible[i];r.group.hidden=!r.visible || !pages[current]?.indices.includes(i);});
    navigation.hidden=pages.length<2 && !pages[0]?.name;
    caption.textContent=pages[current] ? [pages[current].name,(position+1)+' / '+available.length].filter(Boolean).join(' · ') : '';
    back.hidden=position<=0;next.hidden=position>=available.length-1;
    if(submit) submit.hidden=!next.hidden;
    back.onclick=()=>{current=available[position-1];refresh();readers.find(r=>!r.group.hidden)?.control.focus();};
    next.onclick=()=>{
      if(!readers.filter(r=>!r.group.hidden).every(r=>r.valid(r.read())))return;
      current=available[position+1];refresh();readers.find(r=>!r.group.hidden)?.control.focus();
    };
  }
  for(const reader of readers)reader.group.addEventListener('input',refresh);
  readers.setSubmit=button=>{submit=button;refresh();};
  refresh();return readers;
}
