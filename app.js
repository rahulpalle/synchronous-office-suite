
const types = {
  Space: ['space', 'Space'], Project: ['project', 'Project'], Chat: ['scout', 'Chats'],
  Doc: ['doc', 'Docs'], Slide: ['slide', 'Slides'], Sheet: ['sheet', 'Sheets'], Chart: ['chart', 'Charts'],
  Note: ['note', 'Notes'],
  Form: ['form', 'Forms'], Drawing: ['drawing', 'Drawings'], Folder: ['folder', 'Folders']
};
const connectors = { Drafts: 'draft', Scheduled: 'calendar', Meetings: 'video', Email: 'mail', Calendar: 'calendar' };
const isContainer = file => ['Folder', 'Project', 'Space'].includes(file.type);
const fileTypes = Object.keys(types).filter(type => !['Folder', 'Space'].includes(type));
const providerViews = ['Email', 'Calendar', 'Meetings'];
const seedTime=Number(window.betaAccount?.values['synchronous.created']) || Date.now();
const seeds = [
  ['Weekly Review', 'Folder'], ['Operations', 'Folder'], ['Team Resources', 'Folder'],
  ['Weekly metrics', 'Sheet', [['Metric', 'Last week', 'This week'], ['Revenue', '42800', '45100'], ['Orders', '320', '349'], ['Refunds', '11', '8']]],
  ['Weekly review', 'Slide', [['Weekly review', 'Team discussion']]],
  ['Operating plan', 'Doc', 'List objectives, owners, and milestones for this quarter.'],
  ['Team sync notes', 'Note', 'Decisions\n\nAction items\n'],
  ['Workflow map', 'Drawing', '']
].map(([name, type, content], index) => ({
  id: 'sample-' + index, name, type, content, parent: index === 3 ? 'sample-0' : null,
  updated: seedTime - index * 3600000, starred: index === 3
}));

const $ = id => document.getElementById(id);
let files = JSON.parse(workspaceStorage.getItem('synchronous.files') ?? 'null') ?? seeds;
if (!workspaceStorage.getItem('synchronous.files')) {
  try { workspaceStorage.setItem('synchronous.files',JSON.stringify(files)); } catch {}
}
let view = 'Home';
let folder = null;
let newest = true;
const librarySorts = [
  ['newest', 'Newest first'], ['oldest', 'Oldest first'],
  ['az', 'Name A–Z'], ['za', 'Name Z–A']
];
const libraryCollator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
function libraryDefaults() {
  return { search: '', starred: false, days: '', type: '', label: '', sort: 'newest' };
}
let library = libraryDefaults();
function libraryView() {
  if (library.layout) return library.layout;
  const saved = workspaceStorage.getItem('synchronous.libraryView.' + view);
  const fallback=workspacePreference('defaultFileView');
  return saved === 'grid' || saved === 'list' ? saved : ['grid','list'].includes(fallback) ? fallback : view === 'Notes' ? 'grid' : 'list';
}
const date = new Intl.DateTimeFormat(undefined, { month: 'short', day: 'numeric', year: 'numeric' });

function element(tag, value, className) {
  const node = document.createElement(tag);
  if (value) node.textContent = value;
  if (className) node.className = className;
  return node;
}
function button(value, click, className) {
  const node = element('button', value, className);
  node.type = 'button';
  node.addEventListener('click', click);
  return node;
}
// Apply only changed records so a save in one tab preserves unrelated edits in another.
function mergeChangedRecords(previous, next, latest) {
  const old = new Map(previous.map(item => [item.id,item]));
  const updated = new Map(next.map(item => [item.id,item]));
  const current = new Map(latest.map(item => [item.id,item]));
  for (const id of new Set([...old.keys(),...updated.keys()])) {
    if (old.get(id) === updated.get(id)) continue;
    if (JSON.stringify(old.get(id)) !== JSON.stringify(current.get(id))) {
      throw Error('This item changed in another tab. Reopen the latest version before saving.');
    }
    if (updated.has(id)) current.set(id,updated.get(id));
    else current.delete(id);
  }
  return [...current.values()];
}
function persistRecords(key, previous, next) {
  try {
    const latest = JSON.parse(workspaceStorage.getItem(key) ?? 'null') ?? previous;
    const merged = mergeChangedRecords(previous,next,latest);
    workspaceStorage.setItem(key,JSON.stringify(merged));
    return merged;
  } catch (error) {
    workspaceAlert(error.message || 'The workspace could not save this change.');
    return null;
  }
}
function save(next, {background=false,sharedRefresh=false}={}) {
  const merged = persistRecords('synchronous.files',files,next);
  if (!merged) return false;
  const previous=files;
  files = merged;
  if(!sharedRefresh){
    const previousById=new Map(previous.map(file=>[file.id,file.updated]));
    const saved=merged.filter(file=>!file.trash && previousById.get(file.id)!==file.updated).length;
    if(saved) recordHomeActivity(saved);
  }
  for(const id of sharedEditingSessions.keys()){
    const changed=merged.find(f=>f.id===id && !f.trash);
    if(changed && !sharedRefresh)trackSharedEdit(previous.find(f=>f.id===id),changed);
  }
  if(window.synchronousStaticPreview){
    const reports=new Map(merged.filter(f=>f.type==='Chart' && !f.trash).map(f=>[f.id,f]));
    for(const old of previous){
      if(old.type!=='Chart' || old.trash)continue;
      const source=reports.get(old.id)?.content?.source;
      if(!old.content?.source?.url || sameReportFeed(source,old.content.source))continue;
      const schedule=reportCloudSchedule(old.id);
      if(schedule && !sameReportFeed(schedule,source)){
        forgetReportSchedule(old.id);void stopSheetSchedule(schedule.id).catch(()=>{});
      }
    }
    const liveIds=new Set(merged.map(f=>f.id));
    for(const old of previous)if(old.sheetQuery?.cloudId && !liveIds.has(old.id))stopSheetSchedule(old.sheetQuery.cloudId).catch(()=>{});
  }
  if(!background)render();
  if (activeEditor || !$('assistant-panel').inert) workspaceNavigation.changed();
  return true;
}
const iconPaths = {
  message: 'M21 11.5a9 9 0 0 1-13 8L3 21l1.3-5A9 9 0 1 1 21 11.5Z M8 11.5h.1m3.8 0h.1m3.8 0h.1',
  scout: 'M5 12.4V5.8a1.8 1.8 0 0 1 3.6 0v4.6M8.6 5.8V3.4a1.8 1.8 0 0 1 3.6 0v7M12.2 5.2a1.8 1.8 0 0 1 3.6 0v8a1.8 1.8 0 0 0 3.6 0v-3a1.8 1.8 0 0 0-3.6 0M19.4 13.2v3.6a5.3 5.3 0 0 1-5.3 5.3H9.6a5.5 5.5 0 0 1-5.3-4l-.8-2.7a2.8 2.8 0 0 1 2.3-3.6l5.6-.7a1.7 1.7 0 0 1 .7 3.3l-3.8 1.1.9 1.6',
  stop:'M6 6h12v12H6z',
  richTextField:'M3 5h18v14H3zM6 9h9M6 12h12M6 15h7',
  checkboxField:'M4 4h16v16H4zM7 12l3 3 7-7',
  dropdownField:'M3 6h18v12H3zM6 12h5m3-1 2 2 2-2',
  comboField:'M3 5h18v14H3zM14 5v14m2-8 2 2 2-2M6 9h4m-2 0v6m-2 0h4',
  more: 'M4 12h.5m7.25 0h.5m7.25 0h.5',
  libraryList: 'M4 6h1m4 0h11M4 12h1m4 0h11M4 18h1m4 0h11',
  libraryGrid: 'M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z',
  sliders:'M3 6h6m4 0h8M3 12h12m4 0h2M3 18h4m4 0h10M9 4v4m6 2v4m-8 2v4',
  jumpToPage:'M9 3h8l4 4v14H9v-4m8-14v5h4M2 13h12m-4-4 4 4-4 4',
  originalSize:'M3 3h18v18H3zM7 14l7-7m-5 0h5v5',
  refresh:'M20 10a8 8 0 0 0-14-4L3 9m0-5v5h5m-4 5a8 8 0 0 0 14 4l3-3m0 5v-5h-5',
  chart:'M3 3v18h18M7 16v-5m5 5V6m5 10V9',
  sessionWindow:'M4 5h16a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1zm-1 4h18m-14 5h4m-4 2h7',
  activityFlame:'M12 3c1 4-2 5-2 8-1-1-2-2-2-4-2 3-3 5-3 7a7 7 0 0 0 14 0c0-4-2-7-7-11zm0 18c-2-1-3-2-3-4 0-1 1-3 3-4 2 2 3 3 3 4 0 2-1 3-3 4',
  activityHourglass:'M5 3h14M5 21h14M7 3v3c0 2 2 4 5 6-3 2-5 4-5 6v3m10-18v3c0 2-2 4-5 6 3 2 5 4 5 6v3m-7-3 2-2 2 2',
  wrapText:'M3 6h18M3 11h13a4 4 0 0 1 0 8h-5m3-3-3 3 3 3M3 16h4',
  mergeCells:'M3 4h18v16H3zM12 4v3m0 10v3m-8-8h5m-2-2 2 2-2 2m13-2h-5m2-2-2 2 2 2',
  textColor:'M5 16 11 3h2l6 13M8 12h8M3 21h18',
  textLarger:'m2 19 6-15 6 15M4 14h8m4-5 3-3 3 3',
  textSmaller:'m2 19 6-15 6 15M4 14h8m4-8 3 3 3-3',
  doubleUnderline:'M6 3v5a6 6 0 0 0 12 0V3M3 17h18M3 21h18',
  overline:'M3 3h18M5 21l6-14h2l6 14M8 16h8',
  upperCase:'m2 19 4-14h2l4 14M4 14h6m3-9h5c5 0 5 7 0 7h-5 6c5 0 5 7-1 7h-5z',
  lowerCase:'M3 11c5-4 8-1 8 2v6m0-5H7c-6 0-5 7 0 5l4-3m5-12v15m0-6c4-6 9 1 5 5-3 3-5 0-5-2',
  smallCaps:'m2 19 5-15h2l5 15M4 14h8m3 5 3-9h1l3 9m-6-3h5',
  selectAll:'M8 3H3v5m13-5h5v5M3 16v5h5m13-5v5h-5M7 7h10v10H7z',
  textOutline:'m3 20 7-16h4l7 16h-4l-2-4H9l-2 4zm7-7h4l-2-5z',
  textShadow:'m3 18 6-14h2l6 14M5 13h10m0-6 6 14h-5',
  verticalType:'M4 3h16v18H4zM7 6h10m-5 0v11m-3-3 3 3 3-3',
  verticalTop:'M3 4h18m-9 16V8m-4 4 4-4 4 4',
  verticalMiddle:'M3 12h4m10 0h4M12 2v6m-3-3 3 3 3-3m-3 17v-6m-3 3 3-3 3 3',
  verticalBottom:'M3 20h18M12 4v12m-4-4 4 4 4-4',
  lineSpacing:'M3 7l3-3 3 3M6 4v16m-3-3 3 3 3-3m4-13h8m-8 8h8m-8 8h8',
  curve:'M3 18C6 1 17 23 21 6M2 17h3v3H2zm17-14h3v3h-3z',
  polygon:'m3 9 12-6 5 7-4 10-12-3z',
  arrowLine:'M3 12h17m-6-6 6 6-6 6',
  shapes:'M3 4h9v9H3zM14 9a6 6 0 1 1-5 6',
  smile:'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zM8 10h.1m7.8 0h.1m-8 4q4 5 8 0',
  namedRange:'M3 4h18v16H3zM3 9h18M9 9v11m4-6h5',
  pivot:'M3 3h18v18H3zM3 9h18M9 3v18m3-5h5v-4m-3 3 3-3 3 3',
  functionFx:'M3 20c4 1 5-3 6-9l1-5c.6-3 3-4 6-3M5 9h9m0 5 6 7m0-7-6 7',
  fillColor:'m4 12 8-8 8 8-8 8zM8 3l6 6M5 12h14m2 3s-4 4-2 6c2 2 5-1 2-6z',
  pointer:'m4 3 5 18 3-7 8-2z',
  connector:'M3 4h4v4H3zm14 12h4v4h-4zM7 6h5v12h5',
  layout:'M3 4h18v16H3zM3 9h18m-10 0v11',
  addLayer:'m3 9 8-5 8 5-8 5zM3 13l8 5 3-2m4-2v7m-3-3.5h6',
  editLayer:'m3 8 8-5 8 5-8 5zM3 12l7 4m2 4 1-4 6-6 3 3-6 6z',
  sort:'M8 20V4m-4 4 4-4 4 4m3-1h6m-6 5h4m-4 5h2',
  paint:'M3 4h13v6H3zM16 7h4v6h-9v3m-2 0h4v5H9z',
  justify:'M3 5h18M3 10h18M3 15h18M3 20h18',
  slidePlus:'M3 4h18v12H3zM8 20h8m-4-13v6m-3-3h6',
  picture:'M3 4h18v16H3zM4 17l5-5 4 3 3-4 5 6M8 8h.01',
  type:'M3 5h18m-9 0v15m-4 0h8',
  group:'M3 3h13v13H3zM8 16v5h13V8h-5',
  subscript:'M3 6l11 12M14 6 3 18m14-3c4-3 6 1 3 3l-3 3h5',
  superscript:'M3 7l11 13M14 7 3 20m14-16c4-3 6 1 3 3l-3 3h5',
  filter:'M3 6h7m4 0h7m-18 6h12m4 0h2M3 18h2m4 0h12M10 4v4m5 2v4M5 16v4',
  pin: 'm9 3 9 3-2 2-1 5 2 3-1 1-6-2-5 6 2-7-4-2 1-1 4-1 2-5z',
  archive: 'M3 4h18v5H3zM5 9v11h14V9m-10 4h6',
  tag: 'M3 3h8l10 10-8 8L3 11zM7 7h.01',
  hand: 'M8 13V6a1.5 1.5 0 0 1 3 0v6-8a1.5 1.5 0 0 1 3 0v8-6a1.5 1.5 0 0 1 3 0v7-4a1.5 1.5 0 0 1 3 0v6a7 7 0 0 1-12 5l-5-6a1.6 1.6 0 0 1 2-2l3 2',
  left: 'M3 5h18M3 10h11M3 15h18M3 20h11',
  center: 'M3 5h18M7 10h10M3 15h18M7 20h10',
  right: 'M3 5h18M10 10h11M3 15h18M10 20h11',
  sum: 'M18 4H6l8 8-8 8h12',
  paste: 'M9 5H5v16h14V5h-4M9 3h6v5H9z',
  cut: 'M9 17a3 3 0 1 1-6 0 3 3 0 0 1 6 0Zm12 0a3 3 0 1 1-6 0 3 3 0 0 1 6 0ZM8 15 18 3M16 15 6 3',
  copy: 'M8 8h12v13H8zM16 5V3H4v14h2',
  play: 'm7 4 14 8-14 8z',
  previous: 'm15 5-7 7 7 7',
  next: 'm9 5 7 7-7 7',
  rectangle: 'M3 5h18v14H3z',
  ellipse: 'M21 12a9 7 0 1 1-18 0 9 7 0 1 1 18 0Z',
  line: 'M4 20 20 4',
  grid: 'M3 3h18v18H3zM3 12h18M12 3v18',
  row: 'M3 3h18v10H3zm9 12v7m-4-3h8',
  column: 'M3 3h10v18H3zm15 5v8m-4-4h8',
  up: 'M12 21V3m-6 6 6-6 6 6',
  down: 'M12 3v18m-6-6 6 6 6-6',
  percent: 'M4 20 20 4M9 6a3 3 0 1 1-6 0 3 3 0 0 1 6 0Zm12 12a3 3 0 1 1-6 0 3 3 0 0 1 6 0Z',
  back: 'M20 12H4m7-7-7 7 7 7',
  save: 'M4 3h13l4 4v14H3V3zm3 0v6h9V3M7 21v-8h10v8',
  export: 'M12 3v12m-5-5 5 5 5-5M4 16v5h16v-5',
  close: 'm6 6 12 12M18 6 6 18',
  microphone: 'M9 7a3 3 0 0 1 6 0v5a3 3 0 0 1-6 0zm-3 5a6 6 0 0 0 12 0m-6 6v3m-3 0h6',
  send: 'M12 20V4m-6 6 6-6 6 6',
  undo: 'M8 6 3 11l5 5M3 11h12a5 5 0 0 1 0 10',
  redo: 'm16 6 5 5-5 5m5-5H9a5 5 0 0 0 0 10',
  print: 'M6 8V3h12v5M6 17H3V8h18v9h-3M6 14h12v7H6zm11-3h1',
  find: 'M16 10a6 6 0 1 1-12 0 6 6 0 0 1 12 0Zm-2 4 6 6',
  bold: 'M7 4h6a4 4 0 0 1 0 8H7zm0 8h7a4 4 0 0 1 0 8H7z',
  italic: 'M10 4h8M6 20h8m1-16-6 16',
  underline: 'M6 4v7a6 6 0 0 0 12 0V4M4 21h16',
  strike: 'M18 7a5 5 0 0 0-10-1c-1 3 3 4 5 5m3 3c4 2 2 6-2 6-3 0-5-1-6-3M3 12h18',
  bullets: 'M9 6h12M9 12h12M9 18h12M3 6h.01M3 12h.01M3 18h.01',
  numbered: 'M9 6h12M9 12h12M9 18h12M3 4h1v4m-1 3h2l-2 3h2m-2 3h2v3H3',
  rule: 'M3 12h18',
  link: 'm10 13 4-4m-7 7-1 1a3 3 0 0 1-4-4l5-5a3 3 0 0 1 4 0m6 0 1-1a3 3 0 0 1 4 4l-5 5a3 3 0 0 1-4 0',
  bell: 'M18 8a6 6 0 0 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9M10 21h4',
  cloud: 'M6 19a4.5 4.5 0 0 1-.7-8.95 6.5 6.5 0 0 1 12.55-1.15A5.1 5.1 0 0 1 18 19Z',
  clear: 'M5 5h14m-5 0-4 11M5 20l14-14',
  indent: 'M3 5h18M3 19h18M12 10h9m-9 4h9M3 9l4 3-4 3',
  outdent: 'M3 5h18M3 19h18M12 10h9m-9 4h9M7 9l-4 3 4 3',
  contract: 'm6 15 6-6 6 6',
  summary: 'M5 4h14v16H5zM8 8h8m-8 4h8m-8 4h5',
  plus: 'M12 5v14M5 12h14',
  externalLink: 'M13 4h7v7m0-7L10 14m-1-9H5a1 1 0 0 0-1 1v13a1 1 0 0 0 1 1h13a1 1 0 0 0 1-1v-5',
  import: 'M12 16V4m-4 4 4-4 4 4M4 15v5h16v-5',
  trash: 'M4 7h16M9 7V4h6v3m3 0-1 13H7L6 7m4 4v5m4-5v5',
  panel: 'M3 5h18v14H3zM9 5v14',
  sidebar: 'M6 4.5h12a3 3 0 0 1 3 3v9a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3v-9a3 3 0 0 1 3-3ZM9 4.5v15',
  plug: 'M9 3v5m6-5v5M7 8h10v3a5 5 0 0 1-5 5m-5-5a5 5 0 0 0 5 5v5',
  home: 'm3 10 9-7 9 7M5 9v11h5v-6h4v6h5V9',
  space: 'M4 4h7v7H4zM14 4h6v7h-6zM4 14h7v6H4zM14 14h6v6h-6z',
  recent: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0ZM12 7v5l3 2',
  star: 'm12 3 2.7 5.5 6.1.9-4.4 4.3 1 6.1-5.4-2.9-5.4 2.9 1-6.1-4.4-4.3 6.1-.9Z',
  doc: 'M6 3h8l4 4v14H6zM14 3v5h4M9 12h6m-6 4h6',
  sheet: 'M4 5h16v14H4zM4 10h16m-16 4h16M10 5v14',
  slide: 'M4 5h16v13H4zm5 15h6M8 9h8m-8 4h4',
  note: 'M5 4h14v16H5zM9 8h6m-6 4h6',
  form: 'M6 4h12v16H6zM9 8h1m3 0h2m-6 4h1m3 0h2m-6 4h1m3 0h2',
  drawing: 'm5 16-1 4 4-1L19 8l-3-3Z M13 8l3 3',
  folder: 'M3 7h7l2 2h9v10H3z',
  project: 'M4 6h16v13H4zM8 6V4h8v2m-12 6h16',
  people: 'M15 20v-2a5 5 0 0 0-10 0v2m9-13a3.5 3.5 0 1 1-7 0 3.5 3.5 0 0 1 7 0Zm3-3a3.5 3.5 0 0 1 0 7m1 3a5 5 0 0 1 3 4v2',
  profile: 'M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2m12-13a4 4 0 1 1-8 0 4 4 0 0 1 8 0Z',
  documentSearch: 'M11 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h8l5 5v3m-5-8v5h5m-.5 4.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7ZM15 19l-3 3',
  chat: 'M20.5 11.5a7.5 7.5 0 0 1-7.5 7.5h-2l-5 2v-4a7.5 7.5 0 0 1 5-13h2a7.5 7.5 0 0 1 7.5 7.5Z M8.5 11.5h.01m3.5 0h.01m3.5 0h.01',
  video: 'M3 6h12v12H3zM15 9l6-3v12l-6-3',
  draft: 'M13 4H5v16h14v-8M10 14l1-4 8-8 3 3-8 8z',
  mail: 'M3 5h18v14H3zM3 6l9 7 9-7',
  calendarGrid: 'M5 5h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2ZM7 3v4m10-4v4M3 10h18M9 10v11m6-11v11M3 15.5h18',
  calendar: 'M4 6h16v14H4zM8 4v4m8-4v4M4 10h16',
};

function outlineIcon(name) {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  const path = document.createElementNS(ns, 'path');
  svg.setAttribute('class', 'outline-icon');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('aria-hidden', 'true');
  path.setAttribute('d', iconPaths[name]);
  svg.append(path);
  return svg;
}
function creationIcon(name) {
  const svg = outlineIcon(name);
  svg.classList.add('creation-icon');
  const symbol = svg.firstElementChild;
  symbol.setAttribute('transform', 'scale(.93)');
  symbol.setAttribute('stroke-width', '1.8');
  const plus = document.createElementNS(svg.namespaceURI, 'path');
  plus.setAttribute('d', 'M18 12.7a5.3 5.3 0 1 0 0 10.6 5.3 5.3 0 1 0 0-10.6Z M18 15.4v5.2m-2.6-2.6h5.2');
  plus.setAttribute('fill', 'var(--create-badge-bg, #000)');
  svg.append(plus);
  return svg;
}

function ribbonTool(label, glyph, action, showLabel = false) {
  const control = button('', action, 'ribbon-tool');
  control.title = label;
  control.setAttribute('aria-label', label);
  control.append(typeof glyph === 'string' ? outlineIcon(glyph) : glyph);
  if (showLabel) control.append(element('span', label));
  return control;
}

function pageCreate(label, glyph, action) {
  const control = ribbonTool(label, creationIcon(glyph), action);
  control.classList.add('page-create');
  return control;
}

function toolbarSearch(input) {
  const label=element('label','','library-search');
  label.append(outlineIcon('find'),input);
  return label;
}

function ribbonGroup(label, ...controls) {
  const group = element('div', '', 'ribbon-group');
  group.setAttribute('role', 'group');
  group.setAttribute('aria-label', label);
  const items = element('div', '', 'ribbon-controls');
  items.append(...controls);
  group.append(items, element('small', label));
  return group;
}

function ribbonSelect(label, options, change) {
  const select = element('select');
  select.title = label;
  select.setAttribute('aria-label', label);
  for (const value of options) select.append(new Option(value, value));
  select.onchange = () => change(select.value);
  return select;
}

function insertText(control,text) {
  control.setRangeText(text,control.selectionStart,control.selectionEnd,'end');
  control.focus();
  control.dispatchEvent(new Event('input',{bubbles:true}));
}

function icon(type) {
  const node = element('span', '', 'file-icon');
  node.append(outlineIcon(types[type][0]));
  node.setAttribute('aria-hidden', 'true');
  return node;
}
function navigate(next, parent = null, plugin = null) {
  workspaceNavigation.remember();
  if (!closeEditor(()=>navigate(next,parent,plugin))) return;
  const changed = view !== next || folder !== parent;
  library = libraryDefaults();
  view = next;
  selectedPlugin = plugin;
  folder = parent;
  $('search').value = '';
  $('search-box').hidden = true;
  $('search-toggle').setAttribute('aria-expanded','false');
  render();
  workspaceNavigation.changed();
  if(changed || plugin) window.scrollTo(0,0);
  if(changed && !matchMedia('(prefers-reduced-motion: reduce)').matches && workspacePreference('sidebarMotion')!=='off')
    $('workspace-content').animate([{opacity:.55,transform:'translateY(3px)'},{opacity:1,transform:'none'}],{duration:150,easing:'ease-out'});
}
let menuTrigger;
function closeFileMenu() {
  const menu = $('file-menu');
  if (menu.matches(':popover-open')) menu.hidePopover();
  menuTrigger?.setAttribute('aria-expanded', 'false');
  menuTrigger = undefined;
}
function actionTrigger(file) {
  const actions = button('', () => showFileMenu(file, actions), 'icon-button file-actions');
  actions.dataset.id = file.id;
  actions.setAttribute('aria-label', 'Actions for ' + file.name);
  actions.setAttribute('aria-controls', 'file-menu');
  actions.setAttribute('aria-expanded', 'false');
  actions.title = 'File actions';
  const dots = element('span', '', 'action-dots');
  dots.setAttribute('aria-hidden', 'true');
  actions.append(dots);
  return actions;
}
function showFileMenu(file, trigger) {
  const wasOpen = menuTrigger === trigger && $('file-menu').matches(':popover-open');
  closeFileMenu();
  if (wasOpen) return;

  const menu = $('file-menu');
  const original=file.cloudOriginal && providerLink(file.cloudOriginal,'Open cloud original');
  if (file.trash) menu.replaceChildren(
    button('Restore', () => { closeFileMenu(); restoreFile(file); }),
    ...(workspaceStorage.getItem(shareKey(file)) ? [button('Manage share link', () => { closeFileMenu(); managePublishedShare(file); })] : []),
    button('Delete permanently', () => { closeFileMenu(); manageFile(file, 'Delete permanently'); }, 'delete-action')
  );
  else menu.replaceChildren(
    button(isContainer(file) ? 'Open ' + file.type.toLowerCase() : 'Open file', () => {
      closeFileMenu();
      openWorkspaceFile(file);
    }),
    ...(file.type === 'Doc' && (!file.officeExtension || file.officeExtension === 'docx')
      ? [button('Mail merge', () => { closeFileMenu(); documentMailMerge(file); })] : []),
    ...(file.type === 'Note' ? noteFileActions(file) : []),
    ...(file.type === 'Sheet' ? [button('Build report', () => { closeFileMenu(); reportFromWorksheet(file); })] : []),
    ...((workspaceHasServer || hasFileRoles(file)) && !file.responseSourceForm ? [button('Share', () => { closeFileMenu(); manageShare(file); })] : []),
    button('Rename', () => { closeFileMenu(); manageFile(file, 'Rename'); }),
    button('Move to folder', () => { closeFileMenu(); manageFile(file, 'Move'); }),
    ...(original ? [original] : []),
    button('Make a copy', () => { closeFileMenu(); duplicateFile(file); }),
    ...(supportsOfficeTemplate(file)?[button(isWorkspaceTemplate(file)?'Remove from templates':'Use as template',()=>{
      closeFileMenu();
      save(files.map(item=>item.id===file.id?{...item,officeTemplate:!isWorkspaceTemplate(item)}:item));
    })]:[]),
    ...(file.officeBlob ? [button('Version history', () => { closeFileMenu(); showOfficeHistory(file); })] : []),
    ...(roleFileTypes.has(file.type)?[button('Export Synchronous file',()=>{closeFileMenu();exportSynchronousFile(file);})]:[]),
    button('Export ' + (file.officeExtension?.toUpperCase() ?? nativeExport[file.type]?.[0] ?? exportFormat(file)[0]), () => { closeFileMenu(); exportFile(file); }),
    ...(file.type === 'Sheet' ? [button('Export CSV', () => { closeFileMenu(); exportWorksheetCsv(file); })] : []),
    button('Move to Trash', () => { closeFileMenu(); trashFile(file); }, 'delete-action'),
    button(file.starred ? 'Remove from Starred' : 'Add to Starred', () => {
      const history = trigger.closest('#assistant-history-list');
      const previousGroup = trigger.closest('section')?.getAttribute('aria-label');
      closeFileMenu();
      save(files.map(item => item.id === file.id ? { ...item, starred: !item.starred } : item));
      const candidates = [...(history || document).querySelectorAll('.file-actions')].filter(item=>item.dataset.id===file.id && item.getClientRects().length);
      const replacement = candidates.find(item=>item.closest('section')?.getAttribute('aria-label')===previousGroup) || candidates[0];
      (replacement ?? (history ? $('assistant-library-new') : document.querySelector('.library-toolbar:not([hidden]) .library-search input') ?? $('sort'))).focus({preventScroll:true});
    })
  );
  menuTrigger = trigger;
  trigger.setAttribute('aria-expanded', 'true');
  menu.showPopover({ source: trigger });
  const position = trigger.getBoundingClientRect();
  menu.style.left = Math.max(8, position.right - menu.offsetWidth) + 'px';
  menu.style.top = (position.bottom + menu.offsetHeight + 12 <= window.innerHeight
    ? position.bottom + 4 : Math.max(8, position.top - menu.offsetHeight - 4)) + 'px';
  menu.firstElementChild.focus({preventScroll:true});
}

const sidebarTypes = ['Project', 'Folder', 'Chat', 'Doc', 'Slide', 'Sheet', 'Chart', 'Note', 'Form', 'Drawing'];

const homeActivityKey='synchronous.homeActivity';
const homeActivityMaxWeeks=52;
let homeActivityObserver;
function activityDateKey(day) {
  return day.getFullYear()+'-'+String(day.getMonth()+1).padStart(2,'0')+'-'+String(day.getDate()).padStart(2,'0');
}
function readHomeActivity() {
  try { return JSON.parse(workspaceStorage.getItem(homeActivityKey) || '{}') || {}; }
  catch { return {}; }
}
const activityTimingKey='synchronous.activeTime';
const activitySampleMs=5000;
const activityIdleMs=60000;
const activityApps=new Map([
  ['Docs','Docs'],['Sheets','Sheets'],['Slides','Slides'],['Charts','Charts'],
  ['Notes','Notes'],['Forms','Forms'],['Drawings','Drawings'],['Chats','Chats'],
  ['Email','Mail']
]);
let activeActivityApp='Other';
let activityLastInput=Date.now();
let activityLastSample=activityLastInput;
let activityWasForeground=!document.hidden && document.hasFocus();
let updateActivityTime;
function readActivityTiming() {
  try { return JSON.parse(workspaceStorage.getItem(activityTimingKey) || '{}') || {}; }
  catch { return {}; }
}
function sampleActivityTime() {
  const now=Date.now();
  const start=Math.max(activityLastSample,now-activitySampleMs);
  const end=Math.min(now,activityLastInput+activityIdleMs);
  const foreground=activityWasForeground;
  activityWasForeground=!document.hidden && document.hasFocus();
  activityLastSample=now;
  if(!foreground || end<=start) return;
  const timing=readActivityTiming();
  const days=timing.days || {};
  let cursor=start;
  while(cursor<end){
    const time=new Date(cursor),date=activityDateKey(time);
    const remainingHour=3600000-time.getMinutes()*60000-time.getSeconds()*1000-time.getMilliseconds();
    const stop=Math.min(end,cursor+remainingHour);
    const day=days[date] || {hours:Array(24).fill(0),sessions:0};
    const elapsed=stop-cursor;
    day.hours[time.getHours()]+=elapsed;
    day.apps ||= {};
    day.apps[activeActivityApp]=(day.apps[activeActivityApp] || 0)+elapsed;
    if(cursor===start && (!timing.lastActive || start-timing.lastActive>=30*60000)) day.sessions++;
    days[date]=day;
    cursor=stop;
  }
  const earliest=new Date(now);
  earliest.setDate(earliest.getDate()-29);
  try {
    workspaceStorage.setItem(activityTimingKey,JSON.stringify({
      lastActive:end,
      days:Object.fromEntries(Object.entries(days).filter(([date])=>date>=activityDateKey(earliest)))
    }));
    updateActivityTime?.();
  } catch {}
}

function switchActivityApp(app) {
  if(app===activeActivityApp) return;
  sampleActivityTime();
  activeActivityApp=app;
}

function listenForActivityInput(target) {
  for(const type of ['pointerdown','pointermove','keydown','wheel','input']){
    target.addEventListener(type,event=>{
      const app=event.target?.closest?.('#assistant-panel') ? 'Other' : activityApps.get(activeSidebarPage()) || 'Other';
      switchActivityApp(app);
      const now=Date.now();
      if(!activityWasForeground || now-activityLastInput>=activityIdleMs) sampleActivityTime();
      activityLastInput=now;
    },{capture:true,passive:true});
  }
}
listenForActivityInput(document);
document.addEventListener('load',event=>{
  if(event.target instanceof HTMLIFrameElement){
    try {
      if(event.target.contentDocument) listenForActivityInput(event.target.contentDocument);
    } catch {}
  }
},true);
document.addEventListener('visibilitychange',sampleActivityTime);
window.addEventListener('focus',sampleActivityTime);
window.addEventListener('blur',sampleActivityTime);
window.addEventListener('pagehide',sampleActivityTime);
setInterval(sampleActivityTime,activitySampleMs);

function recordHomeActivity(count) {
  const activity=readHomeActivity(),today=new Date(),key=activityDateKey(today);
  const earliest=new Date(today);
  earliest.setDate(earliest.getDate()-(homeActivityMaxWeeks*7-1));
  activity[key]=(Number(activity[key]) || 0)+count;
  try {
    workspaceStorage.setItem(homeActivityKey,JSON.stringify(Object.fromEntries(
      Object.entries(activity).filter(([day])=>day>=activityDateKey(earliest)))));
  } catch {}
}
function createActivityTooltip(target) {
  const tooltip=element('div','','home-activity-tooltip');
  tooltip.setAttribute('popover','manual');
  tooltip.setAttribute('role','tooltip');
  target.append(tooltip);
  function showActivityTooltip(dot,label) {
    const rect=dot.getBoundingClientRect();
    tooltip.textContent=label;
    if(!tooltip.matches(':popover-open')) tooltip.showPopover();
    const width=tooltip.offsetWidth,height=tooltip.offsetHeight;
    tooltip.style.left=Math.max(8,Math.min(rect.left+rect.width/2-width/2,innerWidth-width-8))+'px';
    tooltip.style.top=(rect.top>=height+12 ? rect.top-height-6 : rect.bottom+6)+'px';
  }
  return {show:showActivityTooltip,hide:()=>tooltip.hidePopover()};
}
function renderActivityHeatmap(target) {
  const {show:showActivityTooltip,hide:hideActivityTooltip}=createActivityTooltip(target);
  const calendar=element('div','','home-activity-grid');
  calendar.setAttribute('role','group');
  let visibleWeeks=0;
  homeActivityObserver=new ResizeObserver(([entry])=>{
    if(!entry.contentRect.width) return;
    const styles=getComputedStyle(calendar);
    const square=parseFloat(styles.gridTemplateRows.split(' ')[1]);
    const gap=parseFloat(styles.columnGap);
    const weeks=Math.max(1,Math.min(homeActivityMaxWeeks,Math.floor((entry.contentRect.width-26)/(square+gap))));
    if(weeks===visibleWeeks) return;
    visibleWeeks=weeks;
    hideActivityTooltip();
    calendar.replaceChildren();
    calendar.setAttribute('aria-label','File activity for '+weeks+' weeks');
    const counts=readHomeActivity(),today=new Date();
    const monthEnd=new Date(today.getFullYear(),today.getMonth()+1,0);
    const daysShown=(weeks-1)*7+monthEnd.getDay()+1;
    const firstDay=new Date(monthEnd);
    firstDay.setDate(monthEnd.getDate()-daysShown+1);
    target.style.setProperty('--activity-weeks',weeks);
    const monthFormat=new Intl.DateTimeFormat(undefined,{month:'short'});
    const dayFormat=new Intl.DateTimeFormat(undefined,{month:'long',day:'numeric',year:'numeric'});
    for (const [label,row] of [['Mon',3],['Wed',5],['Fri',7]]) {
      const weekday=element('span',label,'home-activity-weekday');
      weekday.style.gridRow=row;
      weekday.setAttribute('aria-hidden','true');
      calendar.append(weekday);
    }
    const secondWeekEnd=new Date(firstDay);
    secondWeekEnd.setDate(firstDay.getDate()+13);
    const dots=[];
    for(let index=0;index<daysShown;index++){
      const day=new Date(firstDay);
      day.setDate(firstDay.getDate()+index);
      const column=2+Math.floor(index/7);
      const count=Number(counts[activityDateKey(day)]) || 0;
      const upcoming=day>today;
      const label=upcoming ? dayFormat.format(day)+' · Upcoming' :
        count+' '+(count===1?'commit':'commits')+' on '+dayFormat.format(day);
      const dot=button('',()=>showActivityTooltip(dot,label),'home-activity-dot');
      dot.style.gridRow=2+index%7;
      dot.style.gridColumn=column;
      dot.dataset.level=upcoming?'future':count===0?'0':count<3?'1':count<6?'2':'3';
      dot.setAttribute('aria-label',label);
      const isToday=activityDateKey(day)===activityDateKey(today);
      if(isToday) dot.setAttribute('aria-current','date');
      dot.tabIndex=isToday?0:-1;
      dot.addEventListener('pointerenter',()=>showActivityTooltip(dot,label));
      dot.addEventListener('pointerleave',()=>{if(document.activeElement!==dot) hideActivityTooltip();});
      dot.addEventListener('focus',()=>showActivityTooltip(dot,label));
      dot.addEventListener('blur',()=>hideActivityTooltip());
      dot.addEventListener('keydown',event=>{
        if(event.key==='Escape'){
          hideActivityTooltip();
          return;
        }
        const shift={ArrowUp:-1,ArrowDown:1,ArrowLeft:-7,ArrowRight:7}[event.key];
        if(!shift) return;
        event.preventDefault();
        const target=dots[index+shift];
        if(!target) return;
        dot.tabIndex=-1;
        target.tabIndex=0;
        target.focus();
      });
      dots.push(dot);
      calendar.append(dot);
      if(day.getDate()===1 || (index===0 && day.getMonth()===secondWeekEnd.getMonth())){
        const month=element('span',monthFormat.format(day),'home-activity-month');
        month.style.gridColumn=column;
        month.setAttribute('aria-hidden','true');
        calendar.append(month);
      }
    }
  });
  homeActivityObserver.observe(calendar);
  target.append(calendar);
}

function renderActivityAnalytics(heatmap) {
  const analytics=element('div','','activity-analytics');
  const stats=element('div','','activity-metrics');
  const counts=readHomeActivity();
  const streakDay=new Date();
  if(!counts[activityDateKey(streakDay)]) streakDay.setDate(streakDay.getDate()-1);
  let streak=0;
  while(streak<homeActivityMaxWeeks*7 && counts[activityDateKey(streakDay)]>0){
    streak++;
    streakDay.setDate(streakDay.getDate()-1);
  }
  const sessionValue=element('strong','','activity-metric-value');
  const peakValue=element('strong','','activity-metric-value');
  for(const [label,icon,value,detail] of [
    ['Sessions','sessionWindow',sessionValue,'Last 30 days · 30-minute inactivity cutoff'],
    ['Streak','activityFlame',element('strong',streak+' '+(streak===1?'day':'days'),'activity-metric-value'),'Consecutive days with commits'],
    ['Peak','activityHourglass',peakValue,'Most active time today']
  ]){
    const card=element('section','','activity-page-panel');
    const heading=element('h2');
    heading.append(outlineIcon(icon),element('span',label));
    heading.title=detail;
    card.append(heading,value);
    stats.append(card);
  }

  const charts=element('div','','activity-analytics-charts');
  const timePanel=element('section','','activity-page-panel');
  const average=element('strong','','activity-metric-value');
  const summary=element('div','','activity-time-average');
  summary.append(element('small','Avg'),average);
  const timeTooltip=createActivityTooltip(timePanel);
  const plot=element('div','','activity-time-plot');
  const axis=element('div','','activity-time-axis');
  axis.setAttribute('aria-hidden','true');
  for(const [text,position] of [['12h',0],['6h',50],['0h',100]]){
    const label=element('span',text);
    label.style.top=position+'%';
    axis.append(label);
  }
  const chart=element('div','','activity-time-chart');
  chart.setAttribute('role','group');
  chart.setAttribute('aria-label','Active time by day this week');
  const ticks=element('div','','activity-time-ticks');
  ticks.setAttribute('aria-hidden','true');
  const hourFormat=new Intl.DateTimeFormat(undefined,{hour:'numeric'});
  const hourLabel=hour=>hourFormat.format(new Date(2000,0,1,hour));
  const weekdayFormat=new Intl.DateTimeFormat(undefined,{weekday:'long',month:'short',day:'numeric'});
  const duration=ms=>{
    const seconds=Math.floor(ms/1000),minutes=Math.floor(seconds/60);
    if(minutes>=60) return Math.floor(minutes/60)+' hr '+(minutes%60)+' min';
    return minutes ? minutes+' min' : seconds+' sec';
  };
  const bars=['','M','','W','','F',''].map(label=>{
    const bar=element('span','','activity-time-bar');
    bar.setAttribute('role','img');
    bar.tabIndex=0;
    const showDuration=()=>timeTooltip.show(bar,bar.getAttribute('aria-label'));
    bar.addEventListener('pointerenter',showDuration);
    bar.addEventListener('pointerleave',()=>{if(document.activeElement!==bar) timeTooltip.hide();});
    bar.addEventListener('focus',showDuration);
    bar.addEventListener('blur',timeTooltip.hide);
    bar.addEventListener('click',showDuration);
    bar.addEventListener('keydown',event=>{if(event.key==='Escape') timeTooltip.hide();});
    const fill=element('i');
    bar.append(fill);
    chart.append(bar);
    ticks.append(element('span',label));
    return [bar,fill];
  });
  plot.append(axis,chart,ticks);
  const tasks=element('section','','activity-page-panel activity-tasks-panel');
  tasks.append(element('h2','Tasks'),element('small','Active time by app · today'));
  const taskList=element('ul','','activity-task-list');
  const taskRows=[...new Set(activityApps.values()),'Other'].map(app=>{
    const row=element('li');
    const track=element('span','','activity-task-track');
    track.setAttribute('aria-hidden','true');
    const fill=element('span');
    track.append(fill);
    row.append(element('span',app),track);
    taskList.append(row);
    return {app,fill,row};
  });
  tasks.append(taskList);
  updateActivityTime=()=>{
    const now=new Date(),start=new Date(now);
    start.setDate(now.getDate()-29);
    const days=readActivityTiming().days || {};
    const today=activityDateKey(now);
    const hours=days[today]?.hours || Array(24).fill(0);
    const max=Math.max(...hours);
    let sessions=0;
    for(const [date,day] of Object.entries(days)){
      if(date>=activityDateKey(start) && date<=today) sessions+=day.sessions;
    }
    sessionValue.textContent=sessions.toLocaleString();
    peakValue.textContent=max ? hourLabel(hours.indexOf(max)) : '—';
    const totalMs=hours.reduce((sum,ms)=>sum+ms,0);

    const apps=days[today]?.apps || {};
    const knownTime=taskRows.reduce((sum,{app})=>app==='Other'?sum:sum+(apps[app] || 0),0);
    const taskValues=taskRows.map(({app})=>app==='Other'?Math.max(0,totalMs-knownTime):apps[app] || 0);
    const taskMax=Math.max(1,...taskValues);
    taskRows.forEach(({app,fill,row},index)=>{
      const value=taskValues[index];
      fill.style.width=(value/taskMax*100)+'%';
      row.title=app+': '+duration(value);
      row.setAttribute('aria-label',row.title);
    });
    const weekStart=new Date(now);
    weekStart.setDate(now.getDate()-now.getDay());
    const week=bars.map((_,index)=>{
      const day=new Date(weekStart);
      day.setDate(weekStart.getDate()+index);
      const value=days[activityDateKey(day)]?.hours.reduce((sum,ms)=>sum+ms,0) || 0;
      return {day,value};
    });
    const elapsedDays=week.slice(0,now.getDay()+1);
    average.textContent=duration(elapsedDays.reduce((sum,{value})=>sum+value,0)/elapsedDays.length);
    bars.forEach(([bar,fill],index)=>{
      const {day,value}=week[index];
      const label=weekdayFormat.format(day)+': '+duration(value);
      bar.setAttribute('aria-label',label);
      fill.style.height=Math.min(100,value/(12*3600000)*100)+'%';
      fill.classList.toggle('today',index===now.getDay());
    });
  };
  updateActivityTime();
  timePanel.append(element('h2','Time'),summary,element('small','Daily average this week · local time'),plot);

  const models=element('section','','activity-page-panel activity-model-panel');
  models.append(element('h2','Models'),element('small','Share of completed requests · last 30 days'));
  const breakdown=element('div','','activity-model-breakdown');
  models.append(breakdown);
  void loadActivityModelUsage(breakdown);
  charts.append(timePanel,models,tasks);
  analytics.append(stats,heatmap,charts);
  return analytics;
}

const activityModelLabels=new Map([
  ['gpt6luna','GPT-6 Luna'],['opus55','Opus 5.5'],
  ['gpt56sol','GPT-5.6 Sol'],['fable52','Fable 5.2']
]);

function drawActivityModels(target,rows) {
  const counts=new Map([...activityModelLabels.values()].map(name=>[name,0]));
  for(const {model,requests} of rows || []){
    if(!Number.isFinite(requests) || requests<=0) continue;
    const id=String(model).toLowerCase().replace(/^.*[/:]/,'').replace(/-\d{4}-?\d{2}-?\d{2}$/,'').replace(/[^a-z0-9]/g,'');
    const name=activityModelLabels.get(id.replace(/^claude/,'')) ||
      (id==='gptsol56' ? 'GPT-5.6 Sol' : 'Other models');
    counts.set(name,(counts.get(name)||0)+requests);
  }
  const total=[...counts.values()].reduce((sum,count)=>sum+count,0);
  const shades=['#efefef','#b6b6b6','#828282','#545454','#363636'];
  const percent=new Intl.NumberFormat(undefined,{style:'percent',maximumFractionDigits:1});
  const legend=element('ul','','activity-model-legend');
  const stops=[];
  let offset=0,index=0;
  for(const [name,count] of counts){
    const shade=shades[index++];
    const share=total ? count/total : 0;
    if(share){
      const end=offset+share*100;
      stops.push(shade+' '+offset+'% '+end+'%');
      offset=end;
    }
    const row=element('li');
    const bullet=element('span','','activity-model-mark');
    bullet.style.backgroundColor=shade;
    bullet.setAttribute('aria-hidden','true');
    row.append(bullet,element('span',name));
    if(rows) row.append(element('strong',count.toLocaleString()),element('small',percent.format(share)));
    legend.append(row);
  }
  const donut=element('div','','activity-model-donut');
  if(stops.length) donut.style.backgroundImage='conic-gradient('+stops.join(',')+')';
  const center=element('div');
  if(rows) center.append(element('strong',total.toLocaleString()),element('small','requests'));
  donut.append(center);
  target.replaceChildren(donut,legend);
}

async function loadActivityModelUsage(target) {
  const chart=element('div','','activity-model-chart');
  const status=element('p','Loading model usage…','activity-analytics-status');
  status.setAttribute('role','status');
  target.append(chart);
  drawActivityModels(chart);
  if(!workspaceHasServer && !workspaceStaticPreview) return;
  target.append(status);
  try {
    const response=await fetch(scoutEndpoint('usage','days=30'),{cache:'no-store',signal:AbortSignal.timeout(10000)});
    if(response.status===401 || response.status===403){
      status.textContent='Sign in to view your Scout model usage.';
      return;
    }
    if(!response.ok) throw Error('Could not load model usage.');
    const {rows,scope}=await response.json();
    drawActivityModels(chart,rows);
    status.textContent=rows.length && scope==='server-session' ? 'Requests recorded since the server started.' :
      !rows.length ? 'No Scout model requests recorded in this period.' : '';
    status.hidden=!status.textContent;
  } catch {
    status.textContent='Could not load model usage.';
  }
}

function renderActivityPage(target) {
  const page=element('section','','activity-page');
  const heatmap=element('section','','activity-page-panel activity-commits-panel');
  heatmap.append(element('h2','Commits'));
  renderActivityHeatmap(heatmap);
  const today=new Date(),start=new Date(today);
  start.setDate(today.getDate()-29);
  const first=activityDateKey(start),last=activityDateKey(today);
  const contributions=Object.entries(readHomeActivity()).reduce((total,[date,count])=>
    date>=first && date<=last ? total+(Number(count) || 0) : total,0);
  const footer=element('div','','activity-commits-footer');
  footer.append(element('span','You have '+contributions.toLocaleString()+
    (contributions===1?' contribution':' contributions')+' in the last 30 days'));
  const legend=element('span','','activity-commits-legend');
  legend.append(element('span','Less'));
  for(let level=0;level<4;level++){
    const swatch=element('span','','home-activity-dot');
    swatch.dataset.level=level;
    swatch.setAttribute('aria-hidden','true');
    legend.append(swatch);
  }
  legend.append(element('span','More'));
  footer.append(legend);
  heatmap.append(footer);

  page.append(renderActivityAnalytics(heatmap));
  target.append(page);
}

function homeNotificationText() {
  const sync=$('workspace-sync-error');
  return sync.hidden ? '' : sync.textContent.trim();
}

function workspaceAppIcon(name) {
  if (!$('home-icon-' + name)) return outlineIcon(name);
  const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  icon.setAttribute('class', 'home-app-icon');
  icon.setAttribute('viewBox', '0 0 24 24');
  icon.setAttribute('aria-hidden', 'true');
  const artwork = document.createElementNS(icon.namespaceURI, 'use');
  artwork.setAttribute('href', '#home-icon-' + name);
  icon.append(artwork);
  return icon;
}

function renderHome() {
  const home = $('home-grid');
  const available = files.filter(file => !file.trash).sort((a, b) => b.updated - a.updated);
  const apps = [
    ['Email', 'mail'],
    ['Messages', 'message'],
    ['Meetings', 'video'],
    ['Calendar', 'calendar'],
    ...sidebarTypes.map(type => [types[type][1], types[type][0]])
  ];
  const launcher = element('section', '', 'home-launcher');
  const shortcuts = element('div', '', 'home-shortcuts');
  launcher.setAttribute('aria-label', 'Application shortcuts');
  launcher.append(shortcuts);
  for (const [label, icon] of apps) {
    const shortcut = button('', () => navigate(label), 'home-shortcut');
    shortcut.append(workspaceAppIcon(icon), element('span', label === 'Email' ? 'Mail' : label === 'Project' ? 'Projects' : label));
    shortcuts.append(shortcut);
  }
  const date = new Intl.DateTimeFormat(undefined, { month:'short', day:'numeric' });
  const eventDate = new Intl.DateTimeFormat(undefined, { month:'short', day:'numeric', hour:'numeric', minute:'2-digit' });
  const homePreviewLimit = 3;
  const fileRows = items => items.slice(0, homePreviewLimit).map(file => ({
    title:file.name, icon:types[file.type]?.[0], detail:file.updated ? date.format(file.updated) : '',
    open:() => openWorkspaceFile(file)
  }));
  const recordRows = items => items.slice(0, homePreviewLimit).map(record => ({
    title:record.title, icon:record.type==='meeting'?'video':record.type==='event'?'calendar':'draft',
    detail:record.when && Number.isFinite(calendarDate(record.when).getTime()) ? eventDate.format(calendarDate(record.when)) : '',
    open:() => editRecord(record)
  }));
  function card(title, icon, destination, rows, empty = 'Nothing here yet.') {
    const panel = element('section', '', 'home-panel');
    const heading = element('h2');
    const link = destination
      ? button('', typeof destination === 'function' ? destination : () => navigate(destination), 'home-panel-link')
      : element('span', '', 'home-panel-link');
    link.dataset.homeCard = title;
    link.append(workspaceAppIcon(icon), element('span', title));
    if (destination) link.append(element('span', '›', 'home-panel-arrow'));
    heading.append(link);
    panel.append(heading);
    if (!rows.length) {
      panel.append(element('p', empty, 'home-empty'));
      return panel;
    }
    const list = element('ul');
    for (const {title, icon:rowIcon, detail, open} of rows.slice(0, homePreviewLimit)) {
      const row = element('li');
      const item = button('', open, 'home-item');
      item.append(outlineIcon(rowIcon || icon));
      item.append(element('span', title, 'home-item-title'));
      if (detail) item.append(element('time', detail));
      row.append(item);
      list.append(row);
    }
    panel.append(list);
    return panel;
  }
  const upcoming = localRecordsFor('Scheduled');
  const drafts = recordRows(localRecordsFor('Drafts').reverse());
  let messageDrafts = [];
  try {
    const saved = JSON.parse(workspaceStorage.getItem(messageDraftsKey) || '[]');
    if (Array.isArray(saved)) messageDrafts = saved.slice(0, homePreviewLimit).map(draft => ({
      title:draft.email, detail:'Draft', open:() => navigate('Messages')
    }));
  } catch {}
  const byType = type => fileRows(available.filter(file => file.type === type));
  const communications = element('div', '', 'home-dashboard');
  communications.append(
    card('Mail', 'mail', 'Email', [], 'No mail yet.'),
    card('Messages', 'message', 'Messages', messageDrafts, 'No messages yet.'),
    card('Meetings', 'video', 'Meetings', recordRows(upcoming.filter(record => record.type === 'meeting')), 'No upcoming meetings.'),
    card('Calendar', 'calendar', 'Calendar', recordRows(upcoming.filter(record => record.type === 'event' && calendarDate(record.when).toDateString() === new Date().toDateString())), 'No upcoming events today.'),
  );
  const libraryCards = element('div', '', 'home-dashboard');
  libraryCards.append(
    card('Recents', 'recent', 'Recent', fileRows(available.filter(file => !isContainer(file)))),
    card('Starred', 'star', 'Starred', fileRows(available.filter(file => file.starred))),
    card('Drafts', 'draft', 'Drafts', drafts, 'No email drafts.'),
    card('Scheduled', 'scheduled', 'Scheduled', recordRows(upcoming), 'Nothing scheduled.'),
  );
  const plugins = card('Plugins', 'plug', 'Plugins', []);
  const installed = pluginApps.filter(app => addedPlugins.has(app.name));
  const featured = ['Google Drive', 'Notion', 'GitHub', 'Slack', 'Figma',
    'Gmail', 'Google Calendar', 'Zoom', 'Dropbox', 'Canva',
    'Microsoft Teams', 'Microsoft OneDrive', 'Microsoft Outlook', 'Airtable', 'Miro'];
  const suggested = featured
    .filter(name => !addedPlugins.has(name))
    .map(name => pluginApps.find(app => app.name === name))
    .filter(Boolean);
  const shownPlugins = [...installed, ...suggested].slice(0, 15);
  const pluginRow = element('div', '', 'home-plugin-row');
  for (const app of shownPlugins) {
    const shortcut = button('', () => {
      openPluginDetail(app);
    });
    shortcut.title = app.name;
    shortcut.setAttribute('aria-label', app.name + ' in Plugins');
    shortcut.append(pluginIcon(app));
    pluginRow.append(shortcut);
  }
  plugins.querySelector('.home-empty').replaceWith(pluginRow);
  const tools = element('div', '', 'home-dashboard');
  tools.append(card('Projects', 'project', 'Project', byType('Project')),
    card('Folders', 'folder', 'Folders', byType('Folder')),
    card('Chats', 'scout', 'Chats', byType('Chat')),
    card('Reviews', 'review', null, [], 'No reviews yet.'));
  const activity=card('Activity','activity','Activity',[]);
  activity.querySelector('.home-empty').remove();
  renderActivityHeatmap(activity);
  const openNotifications=()=>$('notifications-toggle').click();
  const notification=homeNotificationText();
  const statusCards = element('div', '', 'home-dashboard');
  statusCards.append(
    card('Shared', 'link', workspaceStaticPreview ? 'Shared' : null, fileRows(available.filter(file=>existingSharedId(file))), 'No shared files yet.'),
    card('Notifications', 'bell', openNotifications,
      notification?[{title:notification,open:openNotifications}]:[], 'No notifications yet.'),
    activity,
    plugins
  );
  home.replaceChildren(launcher, communications, libraryCards, tools, statusCards);
}

function fileMatchesQuery(file, query) {
  if (file.name.toLowerCase().includes(query)) return true;
  if (file.trash) return false;
  const terms = [file.officeExcerpt, ...(file.note?.labels || [])];
  if (file.type === 'Note') terms.push(noteText(file));
  if (file.type === 'Doc' && !file.officeBlob) terms.push(documentContent(file).textContent);
  if (file.type === 'Form') terms.push(file.content.description,...(file.content.questions || []));
  if (file.type === 'Chat') terms.push(...file.content.slice(-500).map(messageText));
  if (file.type === 'Chart') terms.push(file.content.source.name,...file.content.columns,...file.content.pages.flatMap(p=>[p.name,...p.visuals.map(v=>v.title)]));
  if (file.type === 'Project') for(const task of file.tasks || []) terms.push(task.title,task.assignee,task.description);
  if (file.type === 'Sheet' && !file.officeBlob) for (const sheet of workbookSheets(file.content)) {
    terms.push(sheet.name);for(const row of sheet.rows.slice(0,500)) terms.push(row.join(' '));
  }
  if (file.type === 'Slide' && !file.officeBlob) for(const [title,body,,right] of file.content) terms.push(title,body,right);
  return terms.some(term=>typeof term==='string' && term.toLowerCase().includes(query));
}

function activeSidebarPage() {
  const editing=activeEditor?.type;
  if(editing && types[editing]) return types[editing][1];
  const current=files.find(f=>f.id===folder);
  return current && types[current.type] ? types[current.type][1] : view;
}
function syncSidebarSelection() {
  const current=activeSidebarPage();
  switchActivityApp(activityApps.get(current) || 'Other');
  for(const link of $('nav').querySelectorAll('[data-view]')) {
    const selected=link.title===current;
    link.classList.toggle('active',selected);
    if(selected) link.setAttribute('aria-current','page');else link.removeAttribute('aria-current');
  }
}
function render() {
  updateActivityTime=undefined;
  homeActivityObserver?.disconnect();
  closeFileMenu();
  syncAssistantConversation();
  refreshAssistantContext();
  const current = files.find(file => file.id === folder);
  $('crumb').textContent = current ? types[current.type][1] + ' / ' + current.name : view;
  $('nav').replaceChildren();
  const providerLinks = providerViews.map(label => [label, connectors[label]]);
  const groups = [
    [['Home', 'home'], ['Plugins', 'plug'], ['Recent', 'recent'], ...(workspaceStaticPreview?[['Shared','link']]:[]), ['Activity', 'chart'], ['Scheduled', 'calendar'], ['Starred', 'star'], ['Drafts', 'draft']],
    [...providerLinks, ['Messages', 'message']],
    sidebarTypes.map(type => [types[type][1], types[type][0]]),
    [['Trash', 'trash']]
  ];
  for (const [index, links] of groups.entries()) {
    if (index) $('nav').append(element('hr', '', 'nav-divider'));
    for (const [label, name] of links) {
      const item = button('', () => {
        dismissMobileSidebar();
        navigate(label);
      });
      item.title = label;
      item.dataset.view = label;
      item.append(outlineIcon(name), element('span', label, 'nav-label'));
      $('nav').append(item);
    }
  }
  syncSidebarSelection();
  const connector = connectors[view];
  const messages = view === 'Messages';
  const activity = view === 'Activity';
  const shared = workspaceStaticPreview && view === 'Shared';
  const notes = view === 'Notes' && !$('search').value.trim();
  disposeCalendar();
  disposeMessages();
  $('local-workspace').replaceChildren();
  const plugins = view === 'Plugins';
  const query = $('search').value.trim().toLowerCase();
  const home = view === 'Home' && !folder && !query;
  $('home-grid').hidden = !home;
  $('workspace-content').classList.toggle('calendar-content', view === 'Calendar');
  $('plugin-detail').hidden = !plugins || !selectedPlugin;
  $('plugin-catalog').hidden = !plugins || Boolean(selectedPlugin);
  $('connector').hidden = !connector && !notes && !messages && !activity && !shared;
  $('file-section').hidden = Boolean(connector) || plugins || home || notes || messages || activity || shared;
  $('folders').replaceChildren();
  $('file-section').querySelector('.project-board')?.remove();
  $('file-section').querySelector('.report-library')?.remove();
  $('file-section').querySelector('.library-toolbar')?.remove();
  if (plugins) {
    refreshPluginAccounts();
    if(selectedPlugin)renderPluginDetail(selectedPlugin);
    else renderPluginCatalog();
    return;
  }
  if (shared) { renderSharedLibrary($('local-workspace')); return; }
  if (activity) { renderActivityPage($('local-workspace')); return; }
  if (notes) { renderNotes($('local-workspace')); return; }
  if (messages) { renderMessages($('local-workspace')); return; }
  if (connector) {
    if (view === 'Calendar') renderMonthCalendar($('local-workspace'));
    else renderLocalWorkspace(view, $('local-workspace'));
    return;
  }
  if (home) {
    renderHome();
    return;
  }
  const kind = sidebarTypes.find(type => types[type][1] === view);
  const globalSearch = view === 'Home' && !!query;
  const matches = files.filter(file => {
    if (view === 'Trash') return file.trash?.root === file.id;
    if (file.trash) return false;
    if (globalSearch) return fileMatchesQuery(file, query);
    if (view === 'Starred') return file.starred;
    if (view === 'Recent') return file.type !== 'Folder';
    if (view === 'Home') return file.parent === folder;
    return file.type === kind;
  });
  if (window.betaAccount && officeDefaults[kind]) matches.push(...betaLibraryFiles(kind));
  if (current) {
    const parentName = files.find(file => file.id === current.parent)?.name || 'Home';
    $('folders').append(button('← Back to ' + parentName, () => navigate('Home', current.parent), 'folder'));
  }
  const section = $('file-section');
  const table = section.querySelector('.table-wrap');
  const grid = $('file-grid');
  function draw() {
    const layout = globalSearch ? 'list' : libraryView();
    const shown = globalSearch ? matches : filterLibraryFiles(matches);
    table.hidden = layout !== 'list';
    grid.hidden = layout !== 'grid';
    grid.replaceChildren();
    $('files').replaceChildren();
    if (layout === 'grid') grid.append(...shown.map(file => libraryFileEntry(file, true)));
    else $('files').append(...shown.map(file => libraryFileEntry(file, false)));
    const dateLabel = view === 'Trash' ? 'Deleted' : 'Last updated';
    const sort = globalSearch ? (newest ? 'newest' : 'oldest') : library.sort;
    $('sort').textContent = dateLabel + ({newest: ' ↓', oldest: ' ↑'}[sort] || '');
    const headers = table.querySelectorAll('th');
    headers.forEach(header => header.removeAttribute('aria-sort'));
    const byName = sort === 'az' || sort === 'za';
    headers[byName ? 0 : 2].setAttribute('aria-sort', sort === 'az' || sort === 'oldest' ? 'ascending' : 'descending');
    if (globalSearch) {
      appendWorkspaceSearchRecords(query, shown.length);
      return;
    }
    const restricted = library.search.trim() || library.starred || library.days || library.type;
    const starters = section.querySelector('.report-library');
    if (starters) starters.hidden = Boolean(restricted);
    $('empty').textContent = restricted ? 'No matching files.' : view === 'Trash' ? 'Trash is empty.' : view === 'Charts' ? 'No saved reports yet.' : 'No files found.';
    $('empty').hidden = shown.length > 0;
    $('count').textContent = shown.length + (shown.length === 1 ? ' file' : ' files');
  }
  if (!globalSearch) {
    const actions = [], extraActions = [];
    if (kind === 'Chat') {
      const menu = libraryPopup('New chat', creationIcon('scout'));
      menu.trigger.classList.add('page-create');
      menu.panel.append(button('Workspace chat', () => {
        menu.panel.hidePopover();
        openWorkspaceFile(create('Chat'), true, {blank: true});
      }), button('New Scout chat', () => {
        menu.panel.hidePopover();
        openAssistantThread(null);
      }));
      actions.push(menu.trigger, menu.panel);
    } else if (kind) {
      actions.push(pageCreate('New ' + kind.toLowerCase(), types[kind][0], () => openWorkspaceFile(create(kind), true, {blank: true})));
    }
    if (canRunOffice && officeDefaults[kind]) extraActions.push(ribbonTool('Import ' + officeDefaults[kind].toUpperCase(), 'import', () => importOfficeFile(kind), true));
    if (canRunOffice && kind === 'Drawing') extraActions.push(ribbonTool('Import diagram', 'import', importDiagram, true));
    if (workspaceHasServer && (officeDefaults[kind] || kind === 'Folder' || current)) {
      extraActions.push(ribbonTool('Cloud files', 'folder', () => browseCloudFiles(), true));
    }
    const moreActions = [];
    const pick = (label, run, allowed = () => true) => moreActions.push([label, () =>
      chooseLibraryItem(label, filterLibraryFiles(matches).filter(file => !file.sharedDocument && allowed(file)), run)]);
    if (kind === 'Project') {
      actions.push(ribbonTool('Build workflow','layout',()=>projectWorkflowDialog()));
      moreActions.push(['Financial planning pack',()=>openFinancialPlan()]);
      moreActions.push(['Import from CSV',()=>importProjectsCsv()]);
      actions.push(ribbonTool('Add project task',creationIcon('form'),()=>
        chooseLibraryItem('Choose a project',filterLibraryFiles(matches),project=>projectTaskDialog(project))));
      moreActions.push(['Export list',()=>{
        const rows=filterLibraryFiles(matches).map(project=>[project.name,(project.tasks || []).length,
          (project.tasks || []).filter(task=>task.status==='Done').length]);
        chartExportCsv('Projects',[['Project','Tasks','Completed tasks'],...rows]);
      }]);
    }
    if (view === 'Trash') {
      pick('Restore', restoreFile);
      pick('Delete permanently', file => manageFile(file,'Delete permanently'));
    } else {
      if (view === 'Starred') pick('Unstar', file =>
        save(files.map(item => item.id === file.id ? {...item,starred:false} : item)));
      if (view === 'Recent') pick('Add to Starred', file =>
        save(files.map(item => item.id === file.id ? {...item,starred:true} : item)), file => !file.starred);
      if (kind === 'Doc') pick('Version history', showOfficeHistory, file => file.officeBlob);
      if (kind === 'Slide' && canRunOffice) pick('Object click animation',slideTriggerDialog,f=>!f.officeExtension || f.officeExtension==='pptx');
      if (kind === 'Slide' && canRunOffice) pick('Animation timeline',slideTimelineDialog,f=>!f.officeExtension || f.officeExtension==='pptx');
      if (kind === 'Slide' && canRunOffice) pick('Slide narration',slideNarration,f=>!f.officeExtension || f.officeExtension==='pptx');
      if (kind === 'Drawing') pick('Export as SVG', file => exportFile(file,true), file => !file.officeBlob && file.content);
      if (kind === 'Folder') pick('Rename', file => manageFile(file,'Rename'));
      if (kind === 'Form') pick('Export responses', async file => {
        try { chartExportCsv(file.name+' responses', await linkedFormRows({responseSourceForm:file.id})); }
        catch (error) { workspaceAlert(error.message); }
      });
      if (['Doc','Sheet','Slide'].includes(kind)) pick('Save as template', file =>
        save(files.map(item => item.id === file.id ? {...item,officeTemplate:true} : item)), file => supportsOfficeTemplate(file) && !isWorkspaceTemplate(file));
      if (kind === 'Chat') pick('Export transcript', file =>
        downloadFile(file.name+'.txt','text/plain',file.content.map(messageText).join('\n\n')));
      if (kind === 'Sheet') {
        if(canRunOffice){moreActions.push(['Connect a data feed',()=>sheetQueryDialog()],['Power Query M editor',()=>sheetQueryDialog(undefined,true)]);pick('Refresh data query',sheetQueryDialog,file=>Boolean(file.sheetQuery));}
        if(canRunOffice && workspaceStaticPreview)moreActions.push(['Cloud refresh schedules',cloudScheduleDialog]);
        if(canRunOffice)moreActions.push(['Import JSON',importJsonWorksheet],['Combine CSV files',combineCsvWorksheets]);
        pick('Export worksheet as CSV',exportWorksheetCsv);
      }
      if (kind === 'Chart') pick('Export data', file => chartExportCsv(file.name,[file.content.columns,...file.content.rows]), file => Array.isArray(file.content?.rows));
      pick('Move to folder', file => manageFile(file,'Move'));
      pick('Download', file => exportFile(file));
    }
    if (kind === 'Drawing' && workspaceStaticPreview) actions.push(ribbonTool('Shared whiteboards','drawing',sharedWhiteboards));
    if (kind === 'Chart') extraActions.push(ribbonTool('Import report', 'import', importChartReport, true));
    if (['Slide','Doc','Sheet'].includes(kind)) actions.push(ribbonTool('Templates','layout',()=>chooseOfficeTemplate(kind)),
      ribbonTool('Brand kits','paint',()=>manageSlideBrands()));
    if (kind === 'Chart' || kind === 'Form') moreActions.unshift(['Brand kits',()=>manageSlideBrands()]);
    if (kind === 'Sheet') extraActions.push(ribbonTool('Import CSV', 'sheet', () => $('csv').click(), true));
    const name = current ? current.name : view === 'Project' ? 'projects' : view.toLowerCase();
    const toolbar = libraryToolbar(name, actions, draw, { mixed: !kind, extraActions, moreActions });
    section.prepend(toolbar);
    if (kind === 'Chart') toolbar.after(chartLibrarySources());
    if (current?.type === 'Project') toolbar.after(renderProjectBoard(current));
  }
  draw();
}

function libraryFileTime(file) {
  return file.trash?.at ?? file.updated ?? 0;
}

function filterLibraryFiles(source) {
  const term = library.search.trim().toLowerCase();
  const cutoff = library.days ? Date.now() - Number(library.days) * 86400000 : 0;
  const shown = source.filter(file =>
    (!library.starred || file.starred) && (!library.type || file.type === library.type) &&
    (!library.label || file.note?.labels?.includes(library.label)) && libraryFileTime(file) >= cutoff &&
    (!term || (file.sharedDocument ? file.name.toLowerCase().includes(term) : fileMatchesQuery(file, term)))
  );
  return shown.sort((a, b) => {
    const byName = libraryCollator.compare(a.name, b.name);
    if (library.sort === 'az') return byName;
    if (library.sort === 'za') return -byName;
    const byDate = libraryFileTime(b) - libraryFileTime(a);
    return (library.sort === 'oldest' ? -byDate : byDate) || byName;
  });
}

function libraryFileEntry(file, useGrid) {
  const entry = element(useGrid ? 'article' : 'tr', '', useGrid ? 'library-card' : '');
  const stamp = libraryFileTime(file);
  entry.dataset.sortTime = String(stamp);
  const type = file.sharedDocument ? file.type + ' · Shared with you' : (file.assistantChat ? 'Assistant' : file.type);
  const when = stamp ? date.format(stamp) : '';
  const actions = file.sharedDocument ? null : actionTrigger(file);
  const open = button('', () => {
    if (file.trash) showFileMenu(file, actions);
    else if (file.sharedDocument) betaOpenShared(file);
    else openWorkspaceFile(file);
  }, useGrid ? 'library-card-open' : 'flat file-name');
  open.setAttribute('aria-label', file.name);
  open.append(icon(file.type), element('span', file.name, 'library-filename'));
  const preview = view === 'Chats' && file.assistantChat && file.content.at(-1);
  if (useGrid) {
    open.append(element('small', [type, when].filter(Boolean).join(' · '), 'library-card-meta'));
    if (preview) open.append(element('small', messageText(preview), 'chat-preview'));
    entry.append(open);
    if (actions) entry.append(actions);
  } else {
    const name = element('td'), tools = element('td', '', 'actions-cell');
    name.append(open);
    if (preview) name.append(element('small', messageText(preview).replace(/\s+/g,' ').slice(0,120), 'chat-preview'));
    if (actions) tools.append(actions);
    entry.append(name, element('td', type), element('td', when), tools);
  }
  return entry;
}

function libraryPopup(label, glyph) {
  const trigger = element('button', '', 'library-button');
  trigger.type = 'button';
  if (glyph === 'filter') trigger.classList.add('toolbar-group-start');
  trigger.title = label;
  trigger.setAttribute('aria-label', label);
  trigger.append(typeof glyph === 'string' ? outlineIcon(glyph) : glyph);
  const panel = element('div', '', 'library-popup');
  panel.popover = 'auto';
  panel.setAttribute('role', 'group');
  panel.setAttribute('aria-label', label);
  trigger.popoverTargetElement = panel;
  panel.addEventListener('beforetoggle', event => {
    if (event.newState !== 'open') return;
    const rect = trigger.getBoundingClientRect();
    const width = Math.min(214, window.innerWidth - 16);
    panel.style.width = width + 'px';
    panel.style.left = Math.max(8, Math.min(rect.right - width, window.innerWidth - width - 8)) + 'px';
    const below = window.innerHeight - rect.bottom;
    const above = below < 260 && rect.top > below;
    panel.style.top = above ? 'auto' : rect.bottom + 5 + 'px';
    panel.style.bottom = above ? window.innerHeight - rect.top + 5 + 'px' : 'auto';
    panel.style.maxHeight = Math.max(64, (above ? rect.top : below) - 13) + 'px';
  });
  return {trigger, panel};
}

function toolbarMore(label, actions) {
  const {trigger, panel} = libraryPopup(label, 'more');
  for (const [title, run] of actions) {
    panel.append(button(title, () => {
      panel.hidePopover();
      run();
    }));
  }
  return [trigger, panel];
}

function libraryToolbar(name, actions, draw, {mixed = false, labels = null, extraActions = [], moreActions = []} = {}) {
  const bar = element('div', '', 'library-toolbar');
  bar.setAttribute('role', 'group');
  bar.setAttribute('aria-label', 'Library controls');
  const search = element('input');
  search.type = 'search';
  search.placeholder = 'Search ' + name;
  search.setAttribute('aria-label', search.placeholder);
  search.value = library.search;
  search.oninput = () => { library.search = search.value; draw(); };
  bar.append(toolbarSearch(search));
  const commands = element('div', '', 'library-actions');
  commands.append(...actions);
  if (!actions.length && view !== 'Trash' && view !== 'Recent') {
    const createMenu = libraryPopup('Create a file', 'plus');
    createMenu.trigger.classList.add('page-create');
    createMenu.panel.append(...sidebarTypes.map(createOption));
    if (folder) createMenu.panel.append(button('Build workflow', projectWorkflowDialog));
    createMenu.panel.addEventListener('click', () => {
      if (createMenu.panel.matches(':popover-open')) createMenu.panel.hidePopover();
    }, { capture: true });
    commands.append(createMenu.trigger, createMenu.panel);
  }
  for (const action of extraActions) {
    action.classList.add('library-extra-shortcut');
    commands.append(action);
  }
  if (commands.childElementCount) bar.append(commands);

  const controls = element('div', '', 'library-display');
  const filter = libraryPopup('Filter files', 'filter');
  const filterFields = [];
  function addSelect(key, title, choices) {
    const field = element('label', title, 'library-filter-field');
    const select = element('select');
    select.setAttribute('aria-label', title);
    for (const [value, text] of choices) select.add(new Option(text, value));
    select.value = library[key];
    if (select.selectedIndex < 0) { select.selectedIndex = 0; library[key] = select.value; }
    select.onchange = () => { library[key] = select.value; update(); };
    field.append(select);
    filter.panel.append(field);
    filterFields.push([key, select]);
  }
  if (mixed) addSelect('type', 'File type', [['', 'All types'], ...Object.keys(types).map(type => [type, type])]);
  if (labels) addSelect('label', 'Filter notes by label', [['', 'All labels'], ...labels.map(label => [label, label])]);
  addSelect('days', view === 'Trash' ? 'Deleted' : 'Last updated', [
    ['', 'Any time'], ['1', 'Past 24 hours'], ['7', 'Past 7 days'], ['30', 'Past 30 days']
  ]);
  const star = element('input');
  if (view !== 'Starred' && view !== 'Trash') {
    const check = element('label', '', 'library-filter-check');
    star.type = 'checkbox';
    star.checked = library.starred;
    star.onchange = () => { library.starred = star.checked; update(); };
    check.append(star, document.createTextNode('Starred only'));
    filter.panel.append(check);
  }
  const reset = button('Clear filters', () => {
    for (const [key, select] of filterFields) library[key] = select.value = '';
    library.starred = star.checked = false;
    update();
    filter.panel.hidePopover();
    filter.trigger.focus();
  }, 'library-clear');
  filter.panel.append(reset);

  const sort = libraryPopup('Sort files', 'sort');
  const sortButtons = librarySorts.map(([value, title]) => {
    const option = button(title, () => {
      library.sort = value;
      update();
      sort.panel.hidePopover();
      sort.trigger.focus();
    });
    sort.panel.append(option);
    return option;
  });
  const views = element('div', '', 'library-views');
  views.setAttribute('role', 'group');
  views.setAttribute('aria-label', 'File layout');
  const viewButtons = ['list', 'grid'].map((layout, index) => {
    const control = ribbonTool(index ? 'Grid view' : 'List view', index ? 'libraryGrid' : 'libraryList', () => {
      library.layout = layout;
      try { workspaceStorage.setItem('synchronous.libraryView.' + view, layout); } catch { /* Keep this layout for the current visit. */ }
      update();
    });
    views.append(control);
    return control;
  });
  function syncControls() {
    const active = !!(library.starred || library.days || library.type || library.label);
    filter.trigger.classList.toggle('is-filtered', active);
    filter.trigger.title = active ? 'Filter files (active)' : 'Filter files';
    reset.disabled = !active;
    librarySorts.forEach(([value], i) => sortButtons[i].setAttribute('aria-pressed', String(library.sort === value)));
    sort.trigger.title = 'Sort files · ' + librarySorts.find(([value]) => value === library.sort)[1];
    viewButtons.forEach((btn, i) => btn.setAttribute('aria-pressed', String(libraryView() === (i ? 'grid' : 'list'))));
  }
  function update() { syncControls(); draw(); }
  const [more, menu] = toolbarMore('More file actions', moreActions);
  for (const action of extraActions) {
    const compactAction = button(action.title, () => {menu.hidePopover();action.click();}, 'compact-library-action');
    menu.append(compactAction);
  }
  controls.append(filter.trigger, filter.panel, sort.trigger, sort.panel, views, more, menu);
  bar.append(controls);
  syncControls();
  return bar;
}

function appendWorkspaceSearchRecords(query, fileCount) {
  const found = workspaceRecords.filter(r=>[r.title,r.body,r.recipient,r.location,...(r.guests || [])].some(v=>v?.toLowerCase().includes(query)));
  for (const record of found) {
    const row=element('tr'), title=element('td'), type={draft:'Email draft',event:'Calendar event',meeting:'Meeting'}[record.type];
    row.dataset.sortTime=String(record.updated || (record.when ? calendarDate(record.when).getTime() : 0));
    const open=button('',()=>editRecord(record),'flat file-name');
    open.append(outlineIcon({draft:'mail',event:'calendar',meeting:'video'}[record.type]),document.createTextNode(record.title));
    title.append(open);row.append(title,element('td',type),element('td',record.when?calendarDate(record.when).toLocaleDateString():''),element('td'));$('files').append(row);
  }
  $('sort').textContent='Date'+(newest?' ↓':' ↑');
  $('files').append(...[...$('files').children].sort((a,b)=>(newest?-1:1)*(a.dataset.sortTime-b.dataset.sortTime)));
  const count=fileCount+found.length;
  $('empty').textContent='No matching workspace items.';$('empty').hidden=count>0;
  $('count').textContent=count+(count===1?' result':' results');
}

function create(type, name = 'Untitled ' + type.toLowerCase(), content) {
  return {
    id: crypto.randomUUID(), name, type, content: content ?? (type === 'Chart' ? newChartReport() : ({
      Sheet: Array.from({length: 8}, () => Array(5).fill('')), Slide: [['', '']], Form: { description: '', questions: [] }, Chat: []
    }[type] ?? '')),
    updated: Date.now(), starred: false, parent: folder
  };
}
function field(label, tag, value, parent) {
  const wrapper = element('label', label);
  const input = element(tag);
  input.setAttribute('aria-label', label);
  input.value = value;
  wrapper.append(input);
  parent.append(wrapper);
  return input;
}
let activeEditor;
const autosaveKey = 'synchronous.officeAutosave';
const autosaveDelay = 1500;
function autosaveEnabled() { return $('office-autosave').checked; }
function applyAutosave(enabled) {
  $('office-autosave').checked = enabled;
  for (const control of document.querySelectorAll('.autosave-switch:not(:disabled)')) {
    control.setAttribute('aria-checked', String(enabled));
  }
  window.dispatchEvent(new Event('workspace-autosave-change'));
  activeEditor?.scheduleSave?.();
}
function setAutosave(enabled) {
  try { workspaceStorage.setItem(autosaveKey, String(enabled)); }
  catch {
    applyAutosave(workspaceStorage.getItem(autosaveKey) !== 'false');
    workspaceAlert('The autosave preference could not be saved.');
    return;
  }
  applyAutosave(enabled);
}
function autosaveSwitch(shared = false) {
  const control = button('Autosave', () => setAutosave(!autosaveEnabled()), 'autosave-switch');
  control.setAttribute('role','switch');
  control.setAttribute('aria-checked',String(shared || autosaveEnabled()));
  control.disabled = shared;
  control.title = shared ? 'Autosave is always on for collaborative documents' : 'Automatically save edits in workspace editors';
  return control;
}
function closeEditor(resume, onStay) {
  if (!activeEditor) return true;
  workspaceNavigation.remember();
  const editor=activeEditor;
  if (typeof resume==='function') {
    editor.afterClose=resume;
    editor.onStay=onStay;
  }
  function stayed() {
    editor.closing=false;
    editor.afterClose=undefined;
    const notify=editor.onStay;
    editor.onStay=undefined;
    notify?.();
  }
  if (editor.closing) return false;
  if(editor.saveBeforeLeave && !editor.closeConfirmed){
    const pending=editor.saveBeforeLeave();
    if(pending){
      editor.closing=true;
      pending.then(allowClose=>{
        if(activeEditor!==editor)return;
        if(allowClose===false){stayed();return;}
        editor.closeConfirmed=true;editor.closing=false;
        if(closeEditor())editor.afterClose?.();
      },stayed);
      return false;
    }
  }
  if (activeEditor.busy?.()) { stayed(); return false; }
  if (!editor.closeConfirmed && editor.dirty()) {
    editor.closing = true;
    workspaceConfirm('Discard unsaved changes?', 'Discard').then(discard => {
      editor.closing = false;
      if (!discard || activeEditor !== editor) { stayed(); return; }
      editor.closeConfirmed = true;
      if (closeEditor()) editor.afterClose?.();
    });
    return false;
  }
  const trigger = activeEditor.trigger;
  activeEditor.dispose?.();
  activeEditor = undefined;
  syncSidebarSelection();
  $('file-path').replaceChildren();
  $('file-path').hidden = true;
  $('workspace-path').hidden = false;
  refreshAssistantContext();
  $('editor').hidden = true;
  $('editor').closest('main').classList.remove('full-height-editor');
  $('workspace-content').hidden = false;
  restoreSidebar();
  if (trigger?.isConnected) trigger.focus({preventScroll:true});
  workspaceNavigation.changed();
  return true;
}

function openWorkspaceFile(file, isNew = false, options = {}) {
  if(!isNew && !options.sharedReady && hasFileRoles(file)){
    const link=existingSharedId(file);
    if(link)return showFileAccess(file,link,true);
  }
  if (file.type === 'Chat' && file.assistantChat) return openAssistantThread(file.id);
  const linkedResponses=file.type==='Sheet' && Boolean(file.responseSourceForm);
  if (location.protocol === 'file:' && nativeExport[file.type] && !file.officeBlob && !linkedResponses) {
    if (closeEditor(() => transferLocalOfficeFile(file))) transferLocalOfficeFile(file);
    return;
  }
  if (file.officeBlob && !canRunOffice) {
    workspaceConfirm('This file needs the Synchronous local server for editing. Download the saved file?', 'Download')
      .then(download => { if (download) downloadSavedOfficeFile(file); });
    return;
  }
  if (nativeExport[file.type] && !linkedResponses && !canRunOffice) {
    workspaceAlert('The full editor requires an isolated browser tab. Open the workspace directly over HTTPS or run its local server.');
    return;
  }
  if (isContainer(file) && !isNew) return navigate('Home', file.id);
  if (!closeEditor(()=>openWorkspaceFile(file,isNew,options))) return;
  const trigger = document.activeElement;
  const body = $('editor-body');
  const form = element('form', '', 'editor-form');
  form.id = 'active-file-form';
  const back = ribbonTool('Back to files', 'back', () => {
    if (!workspaceNavigation.backToList()) closeEditor();
  });
  const name = element('input');
  name.value = file.name;
  name.required = true;
  name.pattern = '.*\\S.*';
  name.title = 'Rename file';
  name.setAttribute('aria-label', 'File name');
  name.setAttribute('form', form.id);
  const path = $('file-path');
  path.replaceChildren(back, element('span',types[file.type][1]), element('span','/'), name);
  const sharedSession=sharedEditingSessions.get(file.id);
  if(sharedSession)showSharedBadge(file,sharedSession);
  path.hidden = false;
  $('workspace-path').hidden = true;
  const savedMessage=window.betaAccount?'Saved to your account':'Saved';
  const status = element('span', isNew ? 'Unsaved' : savedMessage, 'sr-only');
  status.setAttribute('role','status');
  const submit = ribbonTool('Save', 'save', () => form.requestSubmit());
  submit.title = 'Save · ' + status.textContent;
  let readFile;
  const download = ribbonTool('Export', 'export', () => {
    if (!useOffice && name.reportValidity()) exportSynchronousFile(readFile());
  });
  const actions = element('div', '', 'editor-file-actions');
  actions.setAttribute('role','group');
  actions.setAttribute('aria-label','File actions');
  const useOffice = canRunOffice && !linkedResponses && (file.officeBlob || nativeExport[file.type]);
  const editableFile = !isContainer(file);
  if (editableFile) actions.append(autosaveSwitch(Boolean(useOffice && window.betaAccount)));
  actions.append(submit, download, status);
  let insertChart;
  if(['Doc','Slide'].includes(file.type) && location.protocol!=='file:' && (!file.officeExtension || file.officeExtension===officeDefaults[file.type])) {
    insertChart=ribbonTool('Insert workspace chart','chart',()=>chooseChartForEditor(activeEditor));
    insertChart.disabled=Boolean(useOffice);actions.append(insertChart);
  }
  if (workspaceHasServer || hasFileRoles(file)) actions.append(ribbonTool('Share saved version','link',() => {
    const savedFile=files.find(f=>f.id===file.id && !f.trash);
    if (!savedFile || activeEditor?.dirty()) {
      workspaceAlert('Save your edits before sharing this version.');return;
    }
    manageShare(savedFile);
  }));
  const surface = element('div', '', 'editor-surface');
  form.append(surface);
  body.replaceChildren(form);
  if(linkedResponses){
    actions.replaceChildren();
    name.readOnly=true;
    activeEditor={type:file.type,trigger,form,readFile:()=>file,isNew:()=>false,dirty:()=>false,
      dispose:linkedResponseSheet(file,surface,actions)};
    showFileEditor(back,file);
    return;
  }
  if (useOffice) {
    activeEditor = (window.betaAccount ? mountHostedOffice : mountOfficeFile)(file, isNew, { form, surface, name, actions, submit, download, insertChart, trigger, status, blank: options.blank, csv: options.csv, drawingSource: options.drawingSource });
    showFileEditor(isNew ? name : back,file);
    return;
  }
  let content = () => file.content;
  let afterSave,dispose;
  let metadata = () => ({});
  if (file.type === 'Chart') {
    const editor = chartEditor(file, surface, options);
    content = editor.content;
    dispose = editor.dispose;
  } else if (file.type === 'Chat') {
    const editor=chatEditor(file,surface,form);
    content=editor.content;
    metadata=editor.metadata;
    afterSave=editor.afterSave;dispose=editor.dispose;
  } else if (file.type === 'Form') {
    content = formEditor(file,surface,form,name);
  } else if (file.type === 'Note') {
    const editor = buildNoteEditor(file, surface);
    content = editor.content;
    metadata = () => ({ note: editor.metadata() });
  }
  let toolbar = surface.querySelector('.document-toolbar, .app-ribbon');
  if (!toolbar) {
    toolbar = element('div','','app-ribbon');
    surface.prepend(toolbar);
  }
  toolbar.prepend(actions);
  readFile = () => ({ ...file, name: name.value.trim(), content: content(), ...metadata() });
  const snapshot = () => JSON.stringify([name.value, content(), metadata()]);
  let saved = snapshot();
  let autosaveTimer, accountSave;
  const dirty = () => saved !== snapshot();
  function showStatus(message) {
    status.textContent = message;
    submit.title = 'Save · ' + message;
    submit.classList.toggle('unsaved', message !== savedMessage);
  }
  showStatus(status.textContent);
  function scheduleSave() {
    clearTimeout(autosaveTimer);
    if (!editableFile) return;
    autosaveTimer = setTimeout(() => {
      if (!dirty()) {
        if (!accountSave) showStatus(isNew ? 'Unsaved' : savedMessage);
      } else if (autosaveEnabled() && name.validity.valid) persist();
    }, autosaveDelay);
  }
  function markDirty() {
    // Read and serialize the editor after typing pauses, especially for large workbooks.
    showStatus('Unsaved changes');
    scheduleSave();
  }
  form.addEventListener('input', markDirty);
  form.addEventListener('change', markDirty);
  name.addEventListener('input', markDirty);
  function persist() {
    clearTimeout(autosaveTimer);
    if (!name.reportValidity()) return false;
    const latest = files.find(item => item.id === file.id);
    if (!isNew && JSON.stringify(file) !== JSON.stringify(latest)) {
      showStatus('Save conflict');
      workspaceAlert('This file changed in another tab. Export your edits before reopening the latest version.');
      return false;
    }
    const updated = { ...structuredClone(readFile()), updated: Date.now() };
    const next = isNew ? [...files, updated] : files.map(item => item.id === file.id ? updated : item);
    if (!save(withResponseTasks(latest, updated, next))) {
      showStatus('Could not save changes');
      return false;
    }
    const openContainer = isNew && isContainer(file);
    isNew = false;
    file = updated;
    afterSave?.();
    saved = snapshot();
    if (window.betaAccount) {
      showStatus('Saving to your account…');
      const writing = accountSave = betaFlush();
      writing.then(() => {
        if (accountSave === writing) {
          accountSave = undefined;
          if (!dirty()) showStatus(savedMessage);
        }
      }, error => showStatus(error.message));
    } else showStatus(savedMessage);
    if (openContainer) navigate('Home', updated.id);
    return true;
  }
  form.addEventListener('submit', event => {
    event.preventDefault();
    persist();
  });
  function saveBeforeLeave() {
    if (dirty()) {
      if (!editableFile || !autosaveEnabled()) return;
      if (!name.validity.valid) return;
      if (!persist()) return Promise.reject();
    }
    if (accountSave) {
      // Leave only once the server acknowledges the last edit.
      form.inert = true;
      name.readOnly = true;
      return betaFlush().catch(error => {
        form.inert = false;
        name.readOnly = false;
        showStatus(error.message);
        throw error;
      });
    }
  }
  activeEditor = {type:file.type, trigger, form, readFile,
    ...(content.scoutSelection ? {
      readScoutSelection:()=>({...content.scoutSelection(),version:snapshot()}),
      async applyScoutSelection(target,replacement){
        if(target.version!==snapshot() || !isNew && JSON.stringify(file)!==JSON.stringify(files.find(item=>item.id===file.id)))
          throw Error('The file changed. Select the content again and retry.');
        if(!name.reportValidity())throw Error('Give the open file a name before applying this edit.');
        content.applyScout(target,replacement);
        if(!persist())throw Error('The edit is in your open file. Save it from the editor.');
        if(accountSave)await accountSave;
      }
    } : {}),
    assistantBase(current) {
      if(isNew || JSON.stringify(file)!==JSON.stringify(current))throw Error('Reopen the latest version of this file before changing it.');
      if(dirty() && !autosaveEnabled())throw Error('Save your current edits before applying this action.');
      if(!name.validity.valid)throw Error('Give the file a name before applying this action.');
      return dirty()?readFile():current;
    },
    acceptAssistantFile(updated) {
      clearTimeout(autosaveTimer);file=updated;name.value=file.name;
      if(file.type==='Note')surface.querySelector('.note-writing-area').value=file.content || '';
      saved=snapshot();showStatus(savedMessage);
    },saveForInsertion:async()=>{if(!persist())throw Error('Could not save the current file.');return file;}, isNew:()=>isNew, dirty, scheduleSave, saveBeforeLeave,
    dispose() { clearTimeout(autosaveTimer); dispose?.(); }};
  showFileEditor(isNew ? name : back,file);
}
function showFileEditor(focusTarget,file) {
  activeEditor.routeFile={id:file.id,type:file.type,sharedDocument:file.sharedDocument};
  workspaceNavigation.changed();
  $('editor').closest('main').classList.toggle('full-height-editor',Boolean($('editor-body').querySelector('.office-surface,.report-editor')));
  syncSidebarSelection();
  $('search-box').hidden = true;
  $('search-toggle').setAttribute('aria-expanded', 'false');
  $('workspace-content').hidden = true;
  $('editor').hidden = false;
  if (narrowSidebar.matches) mobileSidebarCollapsed = true;
  setSidebarCollapsed(true);
  refreshAssistantContext();
  focusTarget.focus();
}

window.addEventListener('beforeunload', event => {
  if (activeEditor?.dirty()) event.preventDefault();
});


function analyze(sheet) {
  const sheets = workbookSheets(sheet.content);
  const [headers = [], ...rows] = sheet.officeExtension ? (sheet.officeSheetPreview || []) : evaluateSheet(sheets[0].rows,sheets,sheets[0].name);
  const shape = sheet.officeExtension ? 'First worksheet · comparing ' + rows.length + ' rows in the first three columns' : rows.length + ' data rows · ' + headers.length + ' columns';
  const changes = rows.flatMap(([label, before, after], index) => {
    if (!label?.trim() || !before?.trim() || !after?.trim()) return [];
    const change = Number(after) - Number(before);
    if (!Number.isFinite(change)) return [];
    return [label + ': ' + (change >= 0 ? '+' : '') + new Intl.NumberFormat(undefined, {
      maximumFractionDigits: 6
    }).format(change) + ' (row ' + (index + 2) + ')'];
  });
  return { shape, body: changes.slice(0, 8).join('\n') || 'No comparable numeric values in columns 2 and 3.' };
}

function toggleMenu(open) {
  $('new-menu').hidden = !open;
  $('new').setAttribute('aria-expanded', String(open));
}
const quickCreate = ['Folder', 'Project', 'Chat'];
function createOption(type) {
  const item = button('', () => {
    toggleMenu(false);
    openWorkspaceFile(create(type), true, { blank: true });
  });
  item.append(icon(type), 'New ' + type);
  return item;
}
function chooseWorkspaceImport(directory=false) {
  const input=element('input');
  input.type='file';
  input.multiple=true;
  if(directory) input.setAttribute('webkitdirectory','');
  else input.accept=['.sync','.syncfile','.csv',...Object.keys(officeExtensions).map(extension=>'.'+extension)].join(',');
  const destination=folder;
  input.onchange=()=>{
    const uploads=[...input.files];
    if(uploads.length && closeEditor(()=>importWorkspaceSelection(uploads,destination,directory))){
      void importWorkspaceSelection(uploads,destination,directory);
    }
  };
  input.click();
}
async function importWorkspaceSelection(uploads,destination,directory) {
  const folders=new Map();
  const problems=[];
  let imported;
  for(const upload of uploads){
    const extension=upload.name.split('.').at(-1).toLowerCase();
    const synchronous=extension==='sync' || extension==='syncfile';
    const officeType=Object.hasOwn(officeExtensions,extension) && officeExtensions[extension];
    try{
      if(!synchronous && !officeType && extension!=='csv') throw Error('Unsupported file type');
      if(officeType && !canRunOffice) throw Error('Office import requires the full editor');
      let parent=destination;
      const path=directory ? upload.webkitRelativePath.split('/').slice(0,-1) : [];
      let prefix='';
      for(const name of path){
        prefix+='/'+name;
        if(!folders.has(prefix)){
          const entry={...create('Folder',name),parent};
          if(!save([...files,entry])) throw Error('Could not save the folder');
          folders.set(prefix,entry.id);
        }
        parent=folders.get(prefix);
      }
      if(synchronous){
        imported=await openSynchronousFile(upload,{parent,open:false});
      } else {
        const name=upload.name.replace(/\.[^.]*$/,'') || 'Untitled';
        const file={...create(officeType || 'Sheet',name),parent};
        if(officeType) imported=await commitOfficeBlob({...file,officeExtension:extension},undefined,upload);
        else {
          file.content=parseCSV(await upload.text());
          if(!save([...files,file])) throw Error('Could not save the spreadsheet');
          imported=file;
        }
      }
    }catch(error){problems.push(upload.name+' — '+error.message);}
  }
  if(problems.length) await workspaceAlert('Some files could not be imported. '+problems.slice(0,5).join(' · ')+(problems.length>5?' · '+(problems.length-5)+' more':''));
  if(!imported) return;
  if(!directory && uploads.length===1) openWorkspaceFile(imported);
  else if(directory) navigate('Home',folders.values().next().value || destination);
  else navigate(destination?'Home':'Recent',destination);
}
function importMenuOption(label,action){
  const item=button('',()=>{toggleMenu(false);action();});
  item.append(outlineIcon('import'),label);
  return item;
}
$('new-menu').replaceChildren(
  importMenuOption('Import Files',()=>chooseWorkspaceImport()),
  importMenuOption('Import Folders',()=>chooseWorkspaceImport(true)),
  importMenuOption('Import Projects',()=>importProjectsCsv()),
  element('hr', '', 'menu-divider'),
  ...quickCreate.map(createOption),
  element('hr', '', 'menu-divider'),
  ...fileTypes.filter(type => !quickCreate.includes(type)).map(createOption)
);
$('brand').onclick = event => { event.preventDefault(); navigate('Home'); };
$('new').textContent = '';
$('new').append(outlineIcon('plus'), element('span', 'New', 'nav-label'));
$('new').setAttribute('aria-label', 'New');
$('new').title = 'New';
$('sidebar-toggle').append(outlineIcon('sidebar'));
const narrowSidebar = window.matchMedia('(max-width: 760px)');
let mobileSidebarCollapsed = true;

function setSidebarCollapsed(collapsed, animate = true) {
  document.body.classList.toggle('sidebar-motion', animate && document.body.classList.contains('sidebar-initialized'));
  document.body.classList.toggle('sidebar-collapsed', collapsed);
  $('sidebar-toggle').setAttribute('aria-expanded', String(!collapsed));
  $('sidebar-toggle').setAttribute('aria-label', collapsed ? 'Expand sidebar' : 'Collapse sidebar');
  $('sidebar-toggle').title = $('sidebar-toggle').getAttribute('aria-label');
}

function dismissMobileSidebar() {
  if (!narrowSidebar.matches || mobileSidebarCollapsed) return false;
  mobileSidebarCollapsed = true;
  setSidebarCollapsed(true);
  return true;
}

function restoreSidebar(animate = true) {
  setSidebarCollapsed(narrowSidebar.matches ? mobileSidebarCollapsed :
    workspaceStorage.getItem('synchronous.sidebarCollapsed') === 'true', animate);
}

restoreSidebar(false);
document.body.classList.add('sidebar-initialized');
document.querySelector('.sidebar-dismiss').onclick = () => {
  dismissMobileSidebar();
  $('sidebar-toggle').focus({preventScroll:true});
};
document.querySelector('main').addEventListener('focusin', dismissMobileSidebar);
narrowSidebar.addEventListener('change', () => {
  mobileSidebarCollapsed = true;
  if (activeEditor) setSidebarCollapsed(true, false);
  else restoreSidebar(false);
});
$('sidebar-toggle').onclick = () => {
  const collapsed = !document.body.classList.contains('sidebar-collapsed');
  setSidebarCollapsed(collapsed);
  if (narrowSidebar.matches) {
    mobileSidebarCollapsed = collapsed;
  } else {
    try { workspaceStorage.setItem('synchronous.sidebarCollapsed', String(collapsed)); } catch {}
  }
};
$('new').onclick = () => toggleMenu($('new-menu').hidden);
document.addEventListener('click', event => {
  if (!event.target.closest('.new-wrap')) toggleMenu(false);
});
document.addEventListener('keydown', event => {
  if (activeEditor && (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's') {
    event.preventDefault();
    activeEditor.form.requestSubmit();
    return;
  }
  if (event.key === 'Escape') {
    if (!$('new-menu').hidden) {
      toggleMenu(false);
      $('new').focus();
      return;
    }
    if (!document.querySelector('dialog[open],:popover-open') && dismissMobileSidebar()) {
      $('sidebar-toggle').focus({preventScroll:true});
      return;
    }
    toggleMenu(false);
    if (event.target === $('search')) {
      toggleSearch(false);
      $('search-toggle').focus();
    }
  }
  if (event.key === '/' && !document.querySelector('dialog[open]') && !event.target.isContentEditable && !event.target.closest('input, textarea, select')) {
    event.preventDefault();
    toggleSearch(true);
  }
});
$('sort').onclick = () => {
  if (view === 'Home' && $('search').value.trim()) newest = !newest;
  else library.sort = library.sort === 'newest' ? 'oldest' : 'newest';
  render();
  $('sort').focus();
};
function toggleSearch(visible) {
  if (visible && !closeEditor(()=>toggleSearch(visible))) return;
  if (visible && view === 'Plugins') {
    $('plugin-search').focus();
    return;
  }
  if (visible && (view !== 'Home' || folder)) navigate('Home');
  $('search-box').hidden = !visible;
  $('search-toggle').setAttribute('aria-expanded', String(visible));
  if (visible) {
    $('search').focus();
  } else {
    $('search').value = '';
    render();
  }
}
$('search-toggle').onclick = () => toggleSearch($('search-box').hidden);
$('workspace-notifications').addEventListener('beforetoggle',event=>{
  if(event.newState!=='open')return;
  event.currentTarget.querySelector('p').textContent=homeNotificationText() || 'No notifications yet.';
  const bounds=$('notifications-toggle').getBoundingClientRect();
  const width=Math.min(260,innerWidth-16);
  event.currentTarget.style.top=bounds.bottom+4+'px';
  event.currentTarget.style.left=Math.max(8,bounds.right-width)+'px';
});
$('search').addEventListener('input', render);
$('file-menu').addEventListener('toggle', event => {
  if (event.newState === 'closed' && !$('file-menu').matches(':popover-open')) closeFileMenu();
});
window.addEventListener('resize', closeFileMenu);
document.addEventListener('scroll', event => {
  if (!$('file-menu').contains(event.target)) closeFileMenu();
}, true);
initializeWorkspaceSettings();
$('office-autosave').checked = workspaceStorage.getItem(autosaveKey) !== 'false';
$('office-autosave').onchange = () => setAutosave(autosaveEnabled());
$('csv').onchange = async () => {
  const upload = $('csv').files[0];
  $('csv').value = '';
  if (!upload) return;
  try {
    if (canRunOffice) return openWorkspaceFile(create('Sheet', upload.name.replace(/\.csv$/i, '')), true, { csv: upload });
    if (upload.size > 1024 * 1024) throw new Error('Choose a CSV up to 1 MB.');
    const rows = parseCSV(await upload.text());
    if (rows.length > 500 || rows.some(row => row.length > 50)) {
      throw new Error('Use up to 500 rows and 50 columns.');
    }
    openWorkspaceFile(create('Sheet', upload.name.replace(/\.csv$/i, ''), rows), true);
  } catch (error) {
    workspaceAlert('Could not import CSV. ' + error.message);
  }
};
window.addEventListener('storage',event => {
  if (event.key === autosaveKey) return applyAutosave(event.newValue !== 'false');
  if (event.key === 'synchronous.files' && event.newValue) files = JSON.parse(event.newValue);
  else if (event.key === recordsKey && event.newValue) workspaceRecords = JSON.parse(event.newValue);
  else return;
  render();
});
initializeRecovery();
initializeAssistant();
const connectedKey = /^#account-(drive|onedrive|gmail|outlook)$/.exec(location.hash)?.[1];
if (connectedKey) {
  let previous;
  try {previous=JSON.parse(sessionStorage.getItem('synchronous.cloudReturn'));} catch {}
  sessionStorage.removeItem('synchronous.cloudReturn');
  const views = ['Folders','Docs','Sheets','Slides','Drawings'];
  view = driveService(connectedKey) ? (views.includes(previous?.view) ? previous.view : 'Folders') : 'Email';
  if (!driveService(connectedKey)) activeMailbox=connectedKey;
  history.replaceState(null,'',location.pathname + location.search);
}
if (['#calendar-connected','#calendar-auth-cancelled','#notes-account'].includes(location.hash)) {
  view = location.hash === '#notes-account' ? 'Notes' : 'Calendar';
  history.replaceState(null,'',location.pathname + location.search);
}
if (restoreCalendarLink()) view = 'Calendar';
const linkedLibraries=new Map(['Docs','Sheets','Slides','Drawings','Messages','Meetings'].map(name=>['#'+name.toLowerCase(),name]));
if(linkedLibraries.has(location.hash))view=linkedLibraries.get(location.hash);
render();
workspaceNavigation.initialize();
openFinancialPlanLink();
window.addEventListener('hashchange',openFinancialPlanLink);
if(['#settings-connections','#settings-billing','#settings-storage'].includes(location.hash)){
  const section=location.hash.slice('#settings-'.length);
  history.replaceState(null,'',location.pathname+location.search);
  openWorkspaceSettings(section);
}
if (connectedKey && driveService(connectedKey)) browseCloudFiles(connectedKey);
if (location.protocol !== 'file:') {
  openTransferredOfficeFile();
}
