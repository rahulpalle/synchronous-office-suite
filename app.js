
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
  const badge = document.createElementNS(svg.namespaceURI, 'circle');
  badge.setAttribute('cx', '18');
  badge.setAttribute('cy', '18');
  badge.setAttribute('r', '5');
  badge.setAttribute('fill', 'var(--create-badge-bg, #000)');
  const plus = document.createElementNS(svg.namespaceURI, 'path');
  plus.setAttribute('d', 'M18 15.5v5M15.5 18h5');
  svg.append(badge, plus);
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
  if (parent) libraryPreviews.recordOpen(parent);
  const changed = view !== next || folder !== parent;
  library = libraryDefaults();
  view = next;
  selectedPlugin = plugin;
  folder = parent;
  render();
  workspaceNavigation.changed();
  if(changed || plugin) workspaceNavigation.scroller().scrollTo(0,0);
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
  if (file.sharedDocument) menu.replaceChildren(button('Open file', () => { closeFileMenu(); betaOpenShared(file); }));
  else if (file.trash) menu.replaceChildren(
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
    if(rows) row.append(element('small',percent.format(share)));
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
    file, title:file.name, icon:types[file.type]?.[0], detail:file.updated ? date.format(file.updated) : '',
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
    for (const {title, icon:rowIcon, detail, open, file} of rows.slice(0, homePreviewLimit)) {
      const row = element('li');
      const item = button('', open, 'home-item');
      warmOfficeOnIntent(item,file);
      enableScoutFileDrag(item,file);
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
  if (file.type === 'Form') terms.push(file.content.description,...(file.content.fields || file.content.questions || []).map(q=>typeof q==='string' ? q : q.label));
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
  libraryOfficeCandidate=undefined;
  libraryPreviews.reset();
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
      const item = button('', () => navigate(label));
      item.title = label;
      item.dataset.view = label;
      item.dataset.icon = name;
      item.append(outlineIcon(name), element('span', label, 'nav-label'));
      $('nav').append(item);
    }
  }
  syncSidebarSelection();
  const connector = connectors[view];
  const messages = view === 'Messages';
  const activity = view === 'Activity';
  const shared = workspaceStaticPreview && view === 'Shared';
  const notes = view === 'Notes';
  disposeCalendar();
  disposeMessages();
  $('local-workspace').replaceChildren();
  const plugins = view === 'Plugins';
  const home = view === 'Home' && !folder;
  $('home-grid').hidden = !home;
  $('workspace-content').classList.toggle('calendar-content', view === 'Calendar');
  $('plugin-detail').hidden = !plugins || !selectedPlugin;
  $('plugin-catalog').hidden = !plugins || Boolean(selectedPlugin);
  $('connector').hidden = !connector && !notes && !messages && !activity && !shared;
  $('file-section').hidden = Boolean(connector) || plugins || home || notes || messages || activity || shared;
  $('folders').replaceChildren();
  $('file-section').querySelector('.project-board')?.remove();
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
  if (officeDefaults[kind]) prepareOfficeEngine();
  if (kind==='Chart') chartLibrary('plot').catch(()=>{});
  const matches = files.filter(file => {
    if (view === 'Trash') return file.trash?.root === file.id;
    if (file.trash) return false;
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
    const layout = libraryView();
    const shown = filterLibraryFiles(matches);
    if (officeDefaults[kind]) {
      libraryOfficeCandidate=shown.find(canPrepareOfficeFile) || {type:kind};
      scheduleWorkspacePreload();
    }
    table.hidden = layout !== 'list';
    grid.hidden = layout !== 'grid';
    libraryPreviews.reset();
    grid.replaceChildren();
    $('files').replaceChildren();
    if (layout === 'grid') grid.append(...shown.map(file => libraryFileEntry(file, true)));
    else $('files').append(...shown.map(file => libraryFileEntry(file, false)));
    const dateLabel = view === 'Trash' ? 'Deleted' : 'Last updated';
    const sort = library.sort;
    $('sort').textContent = dateLabel + ({newest: ' ↓', oldest: ' ↑'}[sort] || '');
    const headers = table.querySelectorAll('th');
    headers.forEach(header => header.removeAttribute('aria-sort'));
    const byName = sort === 'az' || sort === 'za';
    headers[byName ? 0 : 2].setAttribute('aria-sort', sort === 'az' || sort === 'oldest' ? 'ascending' : 'descending');
    const restricted = library.search.trim() || library.starred || library.days || library.type;
    $('empty').textContent = restricted ? 'No matching files.' : view === 'Trash' ? 'Trash is empty.' : view === 'Charts' ? 'No saved reports yet.' : 'No files found.';
    $('empty').hidden = shown.length > 0;
    $('count').textContent = shown.length + (shown.length === 1 ? ' file' : ' files');
  }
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
    const add=pageCreate('New ' + kind.toLowerCase(), types[kind][0], () => openWorkspaceFile(create(kind), true, {blank: true}));
    warmOfficeOnIntent(add,{type:kind});
    actions.push(add);
  }
  if (canRunOffice && officeDefaults[kind]) extraActions.push(ribbonTool('Import ' + officeDefaults[kind].toUpperCase(), 'import', () => importOfficeFile(kind), true));
  if (canRunOffice && kind === 'Drawing') extraActions.push(ribbonTool('Import diagram', 'import', importDiagram, true));
  if (workspaceHasProviderAPI && (officeDefaults[kind] || kind === 'Folder' || current)) {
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
  if (current?.type === 'Project') toolbar.after(renderProjectBoard(current));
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

function libraryFileEntry(file, useGrid, customPreview) {
  const entry = element(useGrid ? 'article' : 'tr', '', useGrid ? 'library-card' : '');
  const stamp = libraryFileTime(file);
  const type = file.sharedDocument ? file.type + ' · Shared with you' : (file.assistantChat ? 'Assistant' : file.type);
  const when = stamp ? date.format(stamp) : '';
  const actions = useGrid || !file.sharedDocument ? actionTrigger(file) : null;
  const open = button('', () => {
    if (file.trash) showFileMenu(file, actions);
    else if (file.sharedDocument) betaOpenShared(file);
    else openWorkspaceFile(file);
  }, useGrid ? 'library-card-open' : 'flat file-name');
  open.setAttribute('aria-label', file.name);
  warmOfficeOnIntent(entry,file);
  enableScoutFileDrag(entry,file);
  const nameLabel = element('span', file.name, 'library-filename');
  const preview = view === 'Chats' && file.assistantChat && file.content.at(-1);
  if (useGrid) {
    open.title = file.name;
    open.append(icon(file.type), nameLabel);
    const header = element('div', '', 'library-card-header');
    header.append(open, actions);
    entry.append(header, customPreview || libraryPreviews.card(file), libraryPreviews.footer(file));
  } else {
    open.append(icon(file.type),nameLabel);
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

let fileSearchSequence = 0;
function pageSearchToggle(searchRow) {
  const search = searchRow.querySelector('input[type=search]');
  searchRow.classList.add('page-search-row');
  searchRow.id = 'file-library-search-' + ++fileSearchSequence;
  searchRow.hidden = !search.value;
  const searchToggle = ribbonTool(search.placeholder, 'find', () => setSearchOpen(searchRow.hidden));
  searchToggle.setAttribute('aria-controls', searchRow.id);
  searchToggle.setAttribute('aria-expanded', String(!searchRow.hidden));
  function setSearchOpen(open) {
    searchRow.hidden = !open;
    searchToggle.setAttribute('aria-expanded', String(open));
    if (open) search.focus();
    else {
      searchToggle.focus();
      if (search.value) {
        search.value = '';
        search.dispatchEvent(new Event('input', {bubbles:true}));
        if (searchRow.matches('form')) searchRow.requestSubmit();
      }
    }
  }
  search.onkeydown = event => {
    if (event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    if (searchToggle.hidden) {
      search.value = '';
      search.dispatchEvent(new Event('input', {bubbles:true}));
      if (searchRow.matches('form')) searchRow.requestSubmit();
    } else setSearchOpen(false);
  };
  return searchToggle;
}

function fitPageSearch(toolbar, toggle, row) {
  // Calendar's five fixed-width actions leave room for search in a narrower pane.
  const inlineSearchWidth = toolbar.matches('.calendar-search-row') ? 340 : 580;
  let inline;
  const resize = new ResizeObserver(([entry]) => {
    if (!entry.contentRect.width) return;
    const wide = entry.contentRect.width >= inlineSearchWidth;
    if (wide === inline) return;
    inline = wide;
    const focused = row.contains(document.activeElement);
    if (wide) toggle.before(row);
    else toolbar.after(row);
    row.hidden = !wide && !focused && !row.querySelector('input').value;
    toggle.hidden = wide;
    toggle.setAttribute('aria-expanded', String(!row.hidden));
    if (focused) row.querySelector('input').focus({preventScroll:true});
  });
  resize.observe(toolbar);
}

function placePageSearch(toolbar) {
  const row = toolbar.querySelector('.library-search, .catalog-search, .account-search');
  const toggle = pageSearchToggle(row);
  if (toolbar.matches('.catalog-toolbar')) toggle.className = 'icon-button';
  row.replaceWith(toggle);
  toolbar.after(row);
  fitPageSearch(toolbar,toggle,row);
  return toggle;
}

function libraryToolbar(name, actions, draw, {mixed = false, labels = null, extraActions = [], moreActions = []} = {}) {
  const bar = element('div', '', 'library-toolbar file-library-toolbar');
  bar.setAttribute('role', 'group');
  bar.setAttribute('aria-label', 'Library controls');
  const search = element('input');
  search.type = 'search';
  search.placeholder = 'Search ' + name;
  search.setAttribute('aria-label', search.placeholder);
  search.value = library.search;
  search.oninput = () => { library.search = search.value; draw(); };
  const searchRow = toolbarSearch(search);
  const searchToggle = pageSearchToggle(searchRow);
  bar.append(searchToggle);
  const commands = element('div', '', 'library-actions');
  const add = actions.find(action => action.classList.contains('page-create'));
  const addMenu = actions.find((action, index) => index > 0 && actions[index - 1] === add && action.hasAttribute('popover'));
  if (add) commands.append(add);
  if (addMenu) commands.append(addMenu);
  if (!add && view !== 'Trash') {
    const createMenu = libraryPopup('Create a file', creationIcon($('nav').querySelector('[aria-current=page]')?.dataset.icon || 'doc'));
    createMenu.trigger.classList.add('page-create');
    createMenu.panel.append(...sidebarTypes.map(createOption));
    if (folder) createMenu.panel.append(button('Build workflow', projectWorkflowDialog));
    createMenu.panel.addEventListener('click', () => {
      if (createMenu.panel.matches(':popover-open')) createMenu.panel.hidePopover();
    }, { capture: true });
    commands.append(createMenu.trigger, createMenu.panel);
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
      workspaceNavigation.remember();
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
  for (const action of [...actions, ...extraActions]) {
    if (action === add || action === addMenu) continue;
    if (action.matches('button')) {
      action.textContent = action.title;
      action.classList.remove('ribbon-tool', 'library-button');
      action.addEventListener('click', () => {
        if (!action.popoverTargetElement) menu.hidePopover();
      }, { capture: true });
    }
    menu.append(action);
  }
  controls.append(filter.trigger, filter.panel, sort.trigger, sort.panel, views, more, menu);
  bar.append(controls);
  syncControls();
  const group = element('div', '', 'file-library-controls');
  group.append(bar, searchRow);
  fitPageSearch(bar,searchToggle,searchRow);
  return group;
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
  scheduleWorkspacePreload();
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
  libraryPreviews.recordOpen(file.id);
  rememberLocalOfficeFile(file);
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
    showFileEditor(window.betaAccount && isNew ? name : back,file);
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
  warmOfficeOnIntent(item,{type});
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
const compactScoutLayout = window.matchMedia('(max-width: 560px)');
let mobileSidebarCollapsed = true;

function setSidebarCollapsed(collapsed, animate = true) {
  if (compactScoutLayout.matches && !$('assistant-panel').inert) collapsed = true;
  document.body.classList.toggle('sidebar-motion', animate && document.body.classList.contains('sidebar-initialized'));
  document.body.classList.toggle('sidebar-collapsed', collapsed);
  $('sidebar-toggle').setAttribute('aria-expanded', String(!collapsed));
  $('sidebar-toggle').setAttribute('aria-label', collapsed ? 'Expand sidebar' : 'Collapse sidebar');
  $('sidebar-toggle').title = $('sidebar-toggle').getAttribute('aria-label');
}

function dismissMobileSidebar() {
  if (!narrowSidebar.matches || document.body.classList.contains('sidebar-collapsed')) return false;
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
narrowSidebar.addEventListener('change', () => {
  // Crossing the initial-layout breakpoint should preserve the user's open panes.
  mobileSidebarCollapsed = document.body.classList.contains('sidebar-collapsed');
});
compactScoutLayout.addEventListener('change', () => {
  if (!$('assistant-panel').inert) {
    if (activeEditor) setSidebarCollapsed(true, false);
    else restoreSidebar(false);
  }
});
$('sidebar-toggle').onclick = () => {
  const collapsed = !document.body.classList.contains('sidebar-collapsed');
  if (!collapsed && compactScoutLayout.matches && !$('assistant-panel').inert) {
    toggleAssistant(false);
    $('sidebar-toggle').focus({preventScroll:true});
  }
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
  if (event.key === 'Escape' && !event.defaultPrevented) {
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
  }
});
$('sort').onclick = () => {
  library.sort = library.sort === 'newest' ? 'oldest' : 'newest';
  render();
  $('sort').focus();
};
const workspaceSearch = initializeWorkspaceSearch();
$('workspace-notifications').addEventListener('beforetoggle',event=>{
  if(event.newState!=='open')return;
  event.currentTarget.querySelector('p').textContent=homeNotificationText() || 'No notifications yet.';
  const bounds=$('notifications-toggle').getBoundingClientRect();
  const width=Math.min(260,innerWidth-16);
  event.currentTarget.style.top=bounds.bottom+4+'px';
  event.currentTarget.style.left=Math.max(8,bounds.right-width)+'px';
});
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
placePageSearch($('plugin-catalog').querySelector('.catalog-toolbar')).id = 'plugin-search-toggle';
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

window.addEventListener('pageshow',scheduleWorkspacePreload);
document.addEventListener('visibilitychange',scheduleWorkspacePreload);
