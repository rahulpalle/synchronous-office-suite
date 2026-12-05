// Present native choice dialogs through the same controls as the workspace.
// The engine remains responsible for availability, selection, validation and undo.
function connectChoiceDialogs(css, bridge, model, port) {
  const context = bridge.getUnoComponentContext();
  const toolkit = css.awt.Toolkit.create(context);
  const ui = context
    .getServiceManager()
    .createInstanceWithContext('com.sun.star.ui.test.UITest', context);
  const openTitles = new Set();
  let active,
    sequence = 0;
  const send = (data) => port.postMessage({kind: 'choice-dialog', ...data});
  const label = (node) =>
    (node.Text || node.DisplayText || '').replace(/~~|~/g, (mark) => (mark === '~~' ? '~' : ''));
  function snapshot(root) {
    const fields = [],
      buttons = [];
    const tree = JSON.parse(root.getHierarchy());
    if (tree.Modal !== 'true' || !tree.ID || !tree.Text) return;
    function read(node, group = '') {
      if (node.Visible === 'false') return true;
      const type = node.ImplementationName.replace(/^\d+/, '');
      const children = node.children || [];
      if (type === 'VclFrame')
        group = label(children.find((c) => c.ImplementationName.endsWith('FixedText')) || {});
      if (
        [
          'Dialog',
          'ModalDialog',
          'VclFrame',
          'VclVBox',
          'VclHBox',
          'VclGrid',
          'VclHButtonBox',
          'VclAlignment',
          'ImplBorderWindow'
        ].includes(type)
      )
        return children.every((c) => read(c, group));
      const entry = {
        id: node.ID,
        text: label(node),
        disabled: node.Enabled === 'false',
        group,
        mnemonic: node.Text?.match(/~([^~])/)?.[1]?.toLowerCase()
      };
      if (type === 'FixedText') {
        if (entry.text && entry.text !== group) fields.push({...entry, kind: 'label'});
        return true;
      }
      if (!entry.id) return false;
      if (type === 'RadioButton' || type === 'CheckBox') {
        if (!entry.text || !/^[a-z]$/.test(entry.mnemonic || '') || node.TriStateEnabled === 'true')
          return false;
        fields.push({
          ...entry,
          kind: type === 'RadioButton' ? 'radio' : 'checkbox',
          checked: (node.Checked || node.Selected) === 'true'
        });
        return true;
      }
      if (type === 'ListBox' && tree.ID === 'SelectSourceDialog' && entry.id === 'rangelb') {
        const count = Number(node.EntryCount);
        const names = count
          ? model
              .getPropertyValue('NamedRanges')
              .getElementNames()
              .filter((name) =>
                Boolean(model.getPropertyValue('NamedRanges').getByName(name).getReferredCells())
              )
          : [];
        // Imported documents can include database or non-range names. Leave
        // the full native chooser available if its entries cannot be matched.
        if (count !== names.length || (node.SelectEntryText && !names.includes(node.SelectEntryText)))
          return false;
        fields.push({
          ...entry,
          kind: 'select',
          text: 'Named range',
          values: names,
          value: node.SelectEntryText
        });
        return true;
      }
      if (
        ['OKButton', 'CancelButton', 'HelpButton', 'PushButton'].includes(type) &&
        ['ok', 'cancel', 'help'].includes(entry.id)
      ) {
        buttons.push(entry);
        return true;
      }
      return false;
    }
    if (
      !read(tree) ||
      !fields.some((f) => ['checkbox', 'radio'].includes(f.kind)) ||
      !['cancel', 'ok'].every((id) => buttons.some((b) => b.id === id))
    )
      return;
    return {id: tree.ID, title: tree.Text, fields, buttons};
  }
  function restore() {
    if (!active) return;
    const {win, position, token} = active;
    active = undefined;
    try {
      win.setPosSize(position.X, position.Y, 0, 0, 3);
    } catch {}
    send({token, closed: true});
  }
  function opened({Source: win}) {
    try {
      const title = win.getTitle?.();
      if (!title) return;
      if (active?.spec.title === title) return;
      if (!openTitles.has(title)) {
        openTitles.add(title);
        port.postMessage({kind: 'native-dialog-title', title});
        styleOfficeWindows([win], true);
      }
      const root = ui?.getTopFocusWindow();
      if (!root || root.getType() !== 'DialogUIObject') return;
      const spec = snapshot(root);
      if (!spec || spec.title !== win.getTitle()) return;
      // Qt notifies both while constructing the window and when showing it.
      // A duplicate notification must not overwrite an in-flight selection.
      if (active?.spec.id === spec.id) return;
      restore();
      const bounds = win.getPosSize();
      const stage = model.getCurrentController().getFrame().getContainerWindow().getPosSize();
      const position = {
        X: Math.max(0, (stage.Width - bounds.Width) >> 1),
        Y: Math.max(0, (stage.Height - bounds.Height) >> 1)
      };
      active = {win, root, spec, position, token: ++sequence};
      win.setPosSize(-16000, -16000, 0, 0, 3);
      send({token: active.token, spec});
    } catch (error) {
      restore();
      console.warn('Office dialog theme', error.Message || error.message);
    }
  }
  const listener = bridge.unoObject([css.awt.XTopWindowListener], {
    windowOpened: opened,
    windowClosed({Source}) {
      const title = Source.getTitle?.();
      if (!openTitles.delete(title)) return;
      if (active?.spec.title === title) restore();
      port.postMessage({kind: 'native-dialog-title', title: [...openTitles].at(-1) || ''});
    },
    windowClosing() {},
    windowMinimized() {},
    windowNormalized() {},
    windowActivated() {},
    windowDeactivated() {},
    disposing() {}
  });
  toolkit.addTopWindowListener(listener);
  function refresh(current, verify) {
    if (current !== active) return;
    const asyncCallback = css.awt.AsyncCallback.create(context);
    const callback = bridge.unoObject([css.awt.XCallback], {
      notify() {
        if (active !== current) return;
        try {
          const spec = snapshot(current.root);
          if (!spec || (verify && !verify(spec))) {
            restore();
            return;
          }
          current.win.setPosSize(-16000, -16000, 0, 0, 3);
          current.spec = spec;
          send({token: current.token, spec});
        } catch {
          restore();
        }
      }
    });
    current.afterAction = callback;
    asyncCallback.addCallback(callback, null);
  }
  function apply({token, id, value}) {
    if (!active || active.token !== token) return;
    try {
      const action = [...active.spec.fields, ...active.spec.buttons].find((item) => item.id === id);
      if (!action || action.disabled) {
        send({token, spec: active.spec});
        return;
      }
      const current = active;
      // The next wizard screen is positioned relative to the dialog being
      // dismissed. Return the native window to the viewport before continuing.
      if (!action.kind || action.kind === 'select')
        current.win.setPosSize(current.position.X, current.position.Y, 0, 0, 3);
      const state = (object) => Object.fromEntries(object.getState().map((p) => [p.Name, p.Value]));
      const coords = (s) => s.split('x').map(Number);
      const control = state(current.root.getChild(id));
      const [left, top] = coords(control.AbsPosition),
        [w, h] = coords(control.Size);
      const [rootX, rootY] = coords(state(current.root).AbsPosition);
      const click = new css.awt.MouseEvent({
        Source: current.win,
        Modifiers: 0,
        Buttons: 1,
        ClickCount: 1,
        PopupTrigger: false,
        X: left - rootX + Math.min(10, w >> 1),
        Y: top - rootY + (h >> 1)
      });
      const press = (code, char = '\0', modifiers = 0) => {
        const key = new css.awt.KeyEvent({
          Source: current.win,
          Modifiers: modifiers,
          KeyCode: code,
          KeyChar: char,
          KeyFunc: 0
        });
        toolkit.keyPress(key);
        toolkit.keyRelease(key);
      };
      let verify;
      if (action.kind === 'select') {
        if (!action.values.includes(value)) {
          restore();
          return;
        }
        // The selection list follows its named-range radio button in tab order.
        // Focus the active list, then use its native type-ahead selection.
        toolkit.mousePress(click);
        toolkit.mouseRelease(click);
        press(css.awt.Key.HOME);
        for (const char of value) press(0, char);
        press(css.awt.Key.RETURN);
        verify = (spec) => spec.fields.find((field) => field.id === id)?.value === value;
      } else if (action.kind === 'radio' || action.kind === 'checkbox') {
        // Native dialogs can assign the same letter to a radio and Cancel.
        // Focus an unambiguous radio in that group and use the arrow keys
        // to reach the requested option without activating another button.
        const actions = [...current.spec.fields, ...current.spec.buttons].filter(
          (item) => !item.disabled
        );
        const unique = (item) =>
          actions.filter((other) => other.mnemonic === item.mnemonic).length === 1;
        const group = actions.filter((item) => item.kind === 'radio' && item.group === action.group);
        const anchor = unique(action) ? action : action.kind === 'radio' && group.find(unique);
        if (!anchor) {
          restore();
          return;
        }
        current.win.setFocus();
        const char = anchor.mnemonic;
        press(css.awt.Key.A + char.charCodeAt(0) - 97, char, css.awt.KeyModifier.MOD2);
        if (anchor !== action) {
          const steps = group.indexOf(action) - group.indexOf(anchor);
          for (let i = 0; i < Math.abs(steps); i++) press(steps > 0 ? css.awt.Key.DOWN : css.awt.Key.UP);
        }
        const checked = action.kind === 'radio' || !action.checked;
        verify = (spec) => spec.fields.find((field) => field.id === id)?.checked === checked;
      } else {
        toolkit.mousePress(click);
        toolkit.mouseRelease(click);
      }
      // The native event queue applies the selected control before the worker
      // can read the resulting state. Fall back to the original dialog if a
      // control or its accelerator behaves differently in this document.
      setTimeout(() => refresh(current, verify), 80);
    } catch (error) {
      restore();
      console.warn('Office dialog action', error.Message || error.message);
    }
  }
  // Keep the UNO proxies alive for the lifetime of the open document.
  return {toolkit, listener, apply};
}
