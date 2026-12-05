function formAnswerControls(questions, host) {
  function node(tag, text, className) {
    const el = document.createElement(tag);
    if (text) el.textContent = text;
    if (className) el.className = className;
    return el;
  }
  return questions.map(question => {
      const group = node('fieldset','','response-question');
      group.append(node('legend',question.label + (question.required ? ' *' : '')));
      host.append(group);
      let control, read;
      if (question.type === 'checkbox' || question.type === 'radio') {
        for (const option of question.options) {
          const label = node('label');
          const input = node('input');
          input.type = question.type; input.name = question.id; input.value = option;
          label.append(input,document.createTextNode(option)); group.append(label);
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
        const missing=question.required && !answer.length;
        if (!missing && control.validity.valid) return true;
        error.textContent=missing ? 'Answer this required question.' : control.validationMessage;
        error.hidden=false;
        control.setAttribute('aria-invalid','true');
        control.setAttribute('aria-describedby',error.id);
        control.focus();
        return false;
      }
      return { question, read, control, valid };
    });
}
