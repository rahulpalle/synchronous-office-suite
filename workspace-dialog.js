// Use the browser's modal focus handling with the workspace's own colors.
function workspaceDialog(message, {action = 'OK', cancel = false, value} = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog';
  dialog.setAttribute('aria-label', message);
  const form = document.createElement('form');
  form.method = 'dialog';
  const text = document.createElement('p');
  text.textContent = message;
  form.append(text);
  let input;
  if (value !== undefined) {
    input = document.createElement('input');
    input.type = 'text';
    input.setAttribute('aria-label', message);
    input.value = value;
    form.append(input);
  }
  const buttons = document.createElement('div');
  if (cancel) {
    const dismiss = document.createElement('button');
    dismiss.type = 'button';
    dismiss.textContent = 'Cancel';
    dismiss.onclick = () => dialog.close();
    buttons.append(dismiss);
  }
  const accept = document.createElement('button');
  accept.type = 'submit';
  accept.textContent = action;
  accept.value = 'accept';
  buttons.append(accept);
  form.append(buttons);
  dialog.append(form);
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.addEventListener('close', () => {
      const accepted = dialog.returnValue === 'accept';
      dialog.remove();
      resolve(input ? (accepted ? input.value : null) : accepted);
    }, {once:true});
    dialog.showModal();
    if (input) { input.focus(); input.select(); }
  });
}

function workspaceAlert(message) { return workspaceDialog(message); }
function workspaceConfirm(message, action) { return workspaceDialog(message, {action, cancel:true}); }
function workspacePrompt(message, value = '') { return workspaceDialog(message, {value, cancel:true}); }

const lookupFunctionDescription = 'Find a value in a row or column and return the corresponding value from another range.';

async function chooseSheetFunction(names, describe, unavailable = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog function-library';
  dialog.setAttribute('aria-label', 'Function library');
  dialog.innerHTML = `<form method="dialog"><h2>Function library</h2>
    <input type="search" aria-label="Search functions" placeholder="Search functions" autocomplete="off" spellcheck="false">
    <p class="function-count" role="status"></p>
    <select aria-label="Functions" size="8"></select>
    <p class="function-description" aria-live="polite"></p>
    <div><button type="button">Cancel</button><button type="submit" value="insert">Insert function</button></div></form>`;
  const search = dialog.querySelector('input'), list = dialog.querySelector('select');
  const count = dialog.querySelector('.function-count'), detail = dialog.querySelector('.function-description');
  const insert = dialog.querySelector('[type=submit]');
  const catalog = [...new Set([...names, 'XLOOKUP'])].filter(Boolean).sort();
  async function showDescription() {
    const name = list.value;
    insert.disabled = !name || Object.hasOwn(unavailable, name);
    detail.textContent = '';
    if (!name) return;
    if (insert.disabled) {
      detail.textContent = unavailable[name];
      return;
    }
    const text = name === 'XLOOKUP' ? lookupFunctionDescription : await describe(name).catch(() => '');
    if (list.value === name) detail.textContent = text;
  }
  function filter() {
    const query = search.value.trim().replace(/^=/, '').toUpperCase();
    const matches = catalog.filter(name => name.startsWith(query))
      .concat(catalog.filter(name => !name.startsWith(query) && name.includes(query)));
    const previous = list.value;
    list.replaceChildren(...matches.map(name => new Option(Object.hasOwn(unavailable, name) ? name + ' · Unavailable' : name, name)));
    list.value = matches.includes(query) ? query : matches.includes(previous) ? previous : matches[0] || '';
    count.textContent = matches.length ? matches.length + (matches.length === 1 ? ' function' : ' functions') : 'No matching functions';
    showDescription();
  }
  search.oninput = filter;
  dialog.onkeydown = event => {
    if (event.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      dialog.close();
    } else if (event.key === 'Enter' && [search,list].includes(event.target)) {
      event.preventDefault();
      if (!insert.disabled) dialog.close('insert');
    } else if (event.key === 'ArrowDown' && event.target === search && list.value) {
      event.preventDefault();
      list.focus();
    }
  };
  list.onchange = showDescription;
  list.ondblclick = () => { if (!insert.disabled) dialog.close('insert'); };
  dialog.querySelector('[type=button]').onclick = () => dialog.close();
  document.body.append(dialog);
  filter();
  return new Promise(resolve => {
    dialog.onclose = () => {
      const name = dialog.returnValue === 'insert' ? list.value : null;
      dialog.remove();
      resolve(name);
    };
    dialog.showModal();
    search.focus();
  });
}

function chooseLookupFormula() {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog lookup-dialog';
  dialog.setAttribute('aria-label','Insert XLOOKUP');
  dialog.innerHTML = `<form><h2>Insert XLOOKUP</h2>
    <label>Lookup value or cell<input name="key" required placeholder='e.g. Revenue or A2' autocomplete="off"></label>
    <label>Lookup range<input name="source" required placeholder="A2:A100" spellcheck="false"></label>
    <label>Return range<input name="result" required placeholder="C2:C100" spellcheck="false"></label>
    <label>If not found (optional)<input name="missing" placeholder="#N/A" autocomplete="off"></label>
    <label>Match<select name="match" aria-label="Match"><option value="0">Exact match</option><option value="-1">Exact or next smaller</option>
      <option value="1">Exact or next larger</option><option value="2">Wildcard</option></select></label>
    <label>Search order<select name="order" aria-label="Search order"><option value="1">First to last</option><option value="-1">Last to first</option>
      <option value="2">Binary, sorted ascending</option><option value="-2">Binary, sorted descending</option></select></label>
    <p role="status"></p><div><button type="button">Cancel</button><button type="submit">Insert</button></div></form>`;
  const form = dialog.querySelector('form'), fields = form.elements;
  const status = form.querySelector('[role=status]');
  form.querySelector('[type=button]').onclick = () => dialog.close();
  fields.match.onchange = () => {
    for (const option of fields.order.options) {
      option.disabled = fields.match.value === '2' && Math.abs(Number(option.value)) === 2;
    }
    if (fields.order.selectedOptions[0].disabled) fields.order.value = '1';
  };
  function argument(text) {
    if (lookupReference.test(text) || /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(text) || /^"(?:[^"]|"")*"$/.test(text)) return text;
    return '"' + text.replaceAll('"','""') + '"';
  }
  let formula = null;
  form.onsubmit = event => {
    event.preventDefault();
    const key = fields.key.value.trim();
    const source = fields.source.value.trim(), result = fields.result.value.trim();
    const searchVector = lookupVector(source), resultVector = lookupVector(result);
    if (!key) { fields.key.focus(); return; }
    if (!searchVector || !resultVector || searchVector.length !== resultVector.length || searchVector.horizontal !== resultVector.horizontal) {
      status.textContent = 'Use ranges with the same number of cells, both vertical or both horizontal.';
      (!searchVector ? fields.source : fields.result).focus();
      return;
    }
    const args = [argument(key),source,result];
    const missing = fields.missing.value.trim(), match = fields.match.value, order = fields.order.value;
    if (missing || match !== '0' || order !== '1') args.push(missing ? argument(missing) : '');
    if (match !== '0' || order !== '1') args.push(match);
    if (order !== '1') args.push(order);
    formula = '=XLOOKUP(' + args.join(',') + ')';
    dialog.close();
  };
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.onclose = () => { dialog.remove(); resolve(formula); };
    dialog.showModal();
    fields.key.focus();
  });
}

function chooseTableSize({advanced = false, insert} = {}) {
  const dialog = document.createElement('dialog');
  dialog.className = 'workspace-dialog table-size-dialog';
  dialog.setAttribute('aria-label', 'Insert table');
  dialog.innerHTML = `<form method="dialog"><h2>Insert table</h2>
    <fieldset><label>Columns<input name="columns" type="number" min="1" max="63" required value="2"></label>
    <label>Rows<input name="rows" type="number" min="1" max="100" required value="2"></label></fieldset>
    <p role="status"></p><div><button type="button" data-advanced>More options…</button>
    <button type="button" data-cancel>Cancel</button><button value="insert">Insert</button></div></form>`;
  const form = dialog.querySelector('form');
  const more = form.querySelector('[data-advanced]');
  more.hidden = !advanced;
  more.onclick = () => dialog.close('advanced');
  form.querySelector('[data-cancel]').onclick = () => dialog.close();
  let submitting = false;
  if (insert) {
    dialog.oncancel = event => { if (submitting) event.preventDefault(); };
    form.onsubmit = async event => {
      event.preventDefault();
      if (submitting) return;
      submitting = true;
      const {columns,rows} = form.elements;
      const size = {columns:columns.valueAsNumber, rows:rows.valueAsNumber};
      dialog.setAttribute('aria-busy','true');
      for (const button of form.querySelectorAll('button')) button.disabled = true;
      try {
        await insert(size);
        dialog.close('insert');
      } catch (error) {
        form.querySelector('[role=status]').textContent = error.message;
      } finally {
        submitting = false;
        dialog.removeAttribute('aria-busy');
        for (const button of form.querySelectorAll('button')) button.disabled = false;
      }
    };
  }
  document.body.append(dialog);
  return new Promise(resolve => {
    dialog.onclose = () => {
      const result = dialog.returnValue;
      const {columns, rows} = form.elements;
      dialog.remove();
      resolve(result === 'insert' ? {columns:columns.valueAsNumber, rows:rows.valueAsNumber}
        : result === 'advanced' ? {advanced:true} : null);
    };
    dialog.showModal();
    form.elements.columns.select();
  });
}
