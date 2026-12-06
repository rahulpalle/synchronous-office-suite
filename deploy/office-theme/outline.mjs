import {readFileSync,writeFileSync} from 'node:fs';

// The pinned editor paints each visible Writer page here, including side-by-side pages.
// Paint just outside the same rectangle, before its content and selection are drawn.
function drawPaperEdge(page, fill) {
  if (fill?.trim().toLowerCase() !== '#000000') return;
  const context = this.context;
  const pixel = app.dpiScale;
  context.save();
  context.strokeStyle = '#606060';
  context.lineWidth = pixel;
  // The raster tile includes its last pixel on the right and bottom edges.
  const left = Math.floor(page.v1X) - pixel / 2;
  const top = Math.floor(page.v1Y) - pixel / 2;
  const right = Math.ceil(page.v2X) + 1 + pixel / 2;
  const bottom = Math.ceil(page.v3Y) + 1 + pixel / 2;
  context.strokeRect(left, top, right - left, bottom - top);
  context.restore();
}

const [input,output] = process.argv.slice(2);
const bundle = readFileSync(input,'utf8');
const entry = /drawWriterPageBackground\((\w+),(\w+)\)\{(?=this\.context\.\s*fillStyle=\2,)/g;
if ([...bundle.matchAll(entry)].length !== 1) {
  throw Error('Check the Writer page painter in the selected Collabora release before building.');
}
let themed = bundle.replace(entry,(match,page,fill) =>
  match + '(' + drawPaperEdge.toString() + ').call(this,' + page + ',' + fill + ');');

// Writer already has Equation. Add the native command next to Symbol in the
// other three Insert ribbons. Preserve the remaining notebookbar descriptors.
const commands = {ZS:'.uno:InsertObjectStarMath',IM:'.uno:InsertMath',CM:'.uno:InsertMath'};
const matched = [];
const symbolButton = /\{id:"CharmapControl",class:"unoCharmapControl",[\s\S]{1,200}?command:"\.uno:InsertSymbol",accessibility:\{[^{}]+\}\}/g;
themed = themed.replace(symbolButton, descriptor => {
  const shortcut = /combination:"([A-Z]+)"/.exec(descriptor.replaceAll('\\\n',''))?.[1];
  if (!Object.hasOwn(commands,shortcut)) return descriptor;
  matched.push(shortcut);
  return descriptor + ',{id:"workspace-equation",type:"toolitem",text:_("Equation"),icon:"lc_insertobjectstarmath.svg",command:"' + commands[shortcut] + '"}';
});
const hiddenCommand = /this\._toolitemHandlers\["\.uno:InsertMath"\]=function\(\)\{\},/g;
if (matched.sort().join(',') !== 'CM,IM,ZS' || [...themed.matchAll(hiddenCommand)].length !== 1)
  throw Error('Review the native equation controls in this Collabora release.');
function routeSheetEquation(event) {
  if (window.app?.map?.getDocType() !== 'spreadsheet' || !event.target.closest?.('button[id^="workspace-equation"]')) return;
  event.preventDefault();event.stopImmediatePropagation();
  app.map.fire('postMessage',{msgId:'UI_WorkspaceSheetEquation',args:{}});
}

// Writer can restore an embedded equation as its selected object on reopen.
// Its OLE shell accepts the table picker but discards the insertion command.
function insertWorkspaceTable(command, closePicker) {
  const editor = app.map;
  if (editor.getDocType() !== 'text' || !['Frame','OLE'].includes(editor.context?.context)) {
    app.socket.sendMessage(command);
    closePicker();
    return;
  }
  closePicker();
  const notice = document.createElement('div');
  notice.className = 'workspace-table-placement';
  notice.setAttribute('role','status');
  const cancel = document.createElement('button');
  cancel.type = 'button';
  cancel.textContent = _('Cancel');
  notice.append(document.createTextNode(_('Click in the document text to place the table.')),cancel);
  document.body.append(notice);
  function clear() {
    notice.remove();
    app.events.off('contextchange', place);
    document.removeEventListener('keydown', onKey, true);
    document.removeEventListener('pointerdown', onPointer, true);
  }
  function place() {
    if (!['Text','Table'].includes(editor.context?.context)) return;
    clear();
    app.socket.sendMessage(command);
  }
  function onKey(event) {
    if (event.key === 'Escape') clear();
  }
  function onPointer(event) {
    if (!event.target.closest('#document-container')) clear();
  }
  cancel.onclick = clear;
  app.events.on('contextchange',place);
  document.addEventListener('keydown',onKey,true);
  document.addEventListener('pointerdown',onPointer,true);
  const cursor = app.file.textCursor?.rectangle;
  if (cursor?.height > 0) {
    app.socket.sendMessage('selecttext type=reset x='+cursor.x1+' y='+Math.round((cursor.y1+cursor.y2)/2));
  }
}
const tablePicker = /('uno \.uno:InsertTable \{[^;]{1,240};)app\.socket\.sendMessage\((\w+)\),(\w+)\(\)/g;
if ([...themed.matchAll(tablePicker)].length !== 1) throw Error('Review the native table picker before building.');
themed = themed.replace(tablePicker,(match,prefix,command,close) =>
  prefix + '('+insertWorkspaceTable.toString()+')('+command+','+close+')');

function compactOffice(event) {
  const editor = window.app?.map;
  if (event.source !== window.parent || event.origin !== editor?.wopi?.PostMessageOrigin) return;
  let message;
  try { message = typeof event.data === 'string' ? JSON.parse(event.data) : event.data; } catch { return; }
  if (message?.MessageId !== 'Workspace_CompactEditor' || !matchMedia('(max-width: 700px)').matches) return;
  if (editor.isPresentationOrDrawing()) editor.navigator?.closePanel();
  // The core can still be constructing the Property deck at Document_Loaded.
  // Send the close on the same queue even if the deck has not yet appeared.
  if (editor.sidebar) {
    app.socket.sendMessage('uno .uno:SidebarHide');
    editor.sidebar.closeSidebar();
  }
}
writeFileSync(output,themed.replace(hiddenCommand,'') +
  '\ndocument.addEventListener("click",'+routeSheetEquation.toString()+',true);' +
  '\nwindow.addEventListener("message",'+compactOffice.toString()+');\n');
