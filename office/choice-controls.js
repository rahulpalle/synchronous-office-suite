function mountChoiceDialog(thread) {
  const dialog = document.getElementById('office-choice');
  const title = dialog.querySelector('h2'),
    body = dialog.querySelector('.choice-fields'),
    footer = dialog.querySelector('footer');
  let token,
    commands = new Map(),
    pending = false,
    queue = [];
  const act = (id, value) => {
    if (token === undefined) return;
    if (pending) {
      queue.push({id, value});
      return;
    }
    pending = true;
    dialog.setAttribute('aria-busy', 'true');
    thread.postMessage({kind: 'choice-action', token, id, value});
  };
  dialog.addEventListener('cancel', (event) => {
    event.preventDefault();
    act('cancel');
  });
  dialog.addEventListener('keydown', (event) => {
    if (event.altKey && commands.has(event.key.toLowerCase())) {
      event.preventDefault();
      commands.get(event.key.toLowerCase()).click();
    } else if (
      event.key === 'Enter' &&
      event.target.tagName !== 'BUTTON' &&
      event.target.tagName !== 'SELECT'
    ) {
      event.preventDefault();
      act('ok');
    }
  });
  return (data) => {
    if (data.closed) {
      if (token === data.token) {
        token = undefined;
        queue = [];
        dialog.close();
        document.getElementById('qtcanvas').focus();
      }
      return;
    }
    const fresh = token !== data.token;
    const focus = dialog.contains(document.activeElement)
      ? document.activeElement.dataset.control
      : undefined;
    pending = false;
    dialog.setAttribute('aria-busy', 'false');
    token = data.token;
    commands = new Map();
    const {spec} = data;
    title.textContent = spec.title;
    body.replaceChildren();
    footer.replaceChildren();
    const groups = new Map(),
      elements = new Map();
    function target(name) {
      if (!name) return body;
      if (!groups.has(name)) {
        const fieldset = document.createElement('fieldset'),
          legend = document.createElement('legend');
        legend.textContent = name;
        fieldset.append(legend);
        body.append(fieldset);
        groups.set(name, fieldset);
      }
      return groups.get(name);
    }
    function bind(el, item) {
      el.disabled = item.disabled;
      el.dataset.control = item.id;
      elements.set(item.id, el);
      if (item.mnemonic && !item.disabled && !commands.has(item.mnemonic))
        commands.set(item.mnemonic, el);
    }
    for (const item of spec.fields) {
      const box = target(item.group);
      if (item.kind === 'label') {
        const text = document.createElement('p');
        text.textContent = item.text;
        box.append(text);
        continue;
      }
      if (item.kind === 'select') {
        const select = document.createElement('select');
        select.setAttribute('aria-label', item.text);
        bind(select, item);
        for (const value of item.values) select.add(new Option(value, value));
        if (item.value) select.value = item.value;
        select.onchange = () => act(item.id, select.value);
        box.append(select);
        continue;
      }
      const row = document.createElement('label'),
        input = document.createElement('input');
      input.type = item.kind;
      input.name = item.group || spec.id;
      input.checked = item.checked;
      bind(input, item);
      input.onchange = () => act(item.id);
      row.append(input, document.createTextNode(item.text));
      box.append(row);
    }
    for (const item of spec.buttons) {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = item.text;
      bind(button, item);
      button.onclick = () => act(item.id);
      footer.append(button);
    }
    if (!dialog.open) dialog.showModal();
    const next =
      elements.get(focus) ||
      (fresh && body.querySelector('input:checked:enabled')) ||
      elements.get('ok');
    next?.focus();
    for (let command; !pending && (command = queue.shift()); ) {
      const control = elements.get(command.id);
      if (control && !control.disabled) act(command.id, command.value);
    }
  };
}
