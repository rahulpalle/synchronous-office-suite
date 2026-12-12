const localDayKey = date => [date.getFullYear(), String(date.getMonth() + 1).padStart(2, '0'), String(date.getDate()).padStart(2, '0')].join('-');
const calendarTime = (date, allDay) => allDay ? localDayKey(date) : localDayKey(date) + 'T' + [date.getHours(),date.getMinutes()].map(n => String(n).padStart(2,'0')).join(':');
const calendarDate = value => new Date(value?.length === 10 ? value + 'T00:00' : value);
const calendarState = { view: 'dayGridMonth', date: null, instance: null };
const calendarViews = { timeGridDay: 'Day', timeGridWeek: 'Week', dayGridMonth: 'Month', multiMonthYear: 'Year', listWeek: 'Agenda' };

function restoreCalendarLink() {
  const params = new URLSearchParams(location.search), view = params.get('calendar'), day = params.get('date');
  if (!Object.hasOwn(calendarViews, view)) return false;
  calendarState.view = view;
  if (/^\d{4}-\d{2}-\d{2}$/.test(day || '')) {
    const date = calendarDate(day);
    if (localDayKey(date) === day) calendarState.date = date;
  }
  return true;
}

function icalDate(time, component, property) {
  const id = component.getFirstProperty(property)?.getParameter('tzid');
  if (time.isDate || !id || time.zone !== ICAL.Timezone.localTimezone) return time.toJSDate();
  // A number of providers omit VTIMEZONE for IANA identifiers. Use the browser's timezone database.
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone: id, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', hourCycle: 'h23', minute: '2-digit', second: '2-digit' });
  const desired = Date.UTC(time.year, time.month - 1, time.day, time.hour, time.minute, time.second);
  let stamp = desired;
  for (let pass = 0; pass < 4; pass++) {
    const p = Object.fromEntries(parts.formatToParts(stamp).map(({type,value}) => [type,value]));
    const difference = desired - Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second);
    if (!difference) break;
    stamp += difference;
  }
  return new Date(stamp);
}

function calendarFields(event, start = event.startDate, end = event.endDate) {
  const source = event.component;
  const endValue = !start.isDate && start.compare(end) === 0 ? '' :
    calendarTime(icalDate(end, source, source.hasProperty('dtend') ? 'dtend' : 'dtstart'), end.isDate);
  return { title: event.summary || 'Untitled event', body: event.description || '', allDay: start.isDate,
    when: calendarTime(icalDate(start, source, 'dtstart'), start.isDate),
    end: endValue,
    guests: source.getAllProperties('attendee').map(p => String(p.getFirstValue())).filter(v => /^mailto:/i.test(v)).map(v => v.slice(7)),
    availability: source.getFirstPropertyValue('transp') === 'TRANSPARENT' ? 'free' : 'busy',
    reminder: relativeReminder(source),
    url: source.getFirstPropertyValue('url') || '', location: event.location || '' };
}

function readCalendarFile(text) {
  const root = new ICAL.Component(ICAL.parse(text));
  if (root.name !== 'vcalendar') throw Error('Choose an iCalendar file.');
  const groups = new Map();
  for (const component of root.getAllSubcomponents('vevent')) {
    const uid = component.getFirstPropertyValue('uid');
    if (!uid) throw Error('An event is missing its UID.');
    if (!groups.has(uid)) groups.set(uid, []);
    groups.get(uid).push(component);
  }
  const records = [];
  for (const [uid, components] of groups) {
    const master = components.find(c => !c.hasProperty('recurrence-id'));
    if (!master) throw Error('The file contains a changed occurrence without its series.');
    if (master.getFirstPropertyValue('status') === 'CANCELLED') continue;
    const calendar = new ICAL.Component('vcalendar');
    for (const prop of root.getAllProperties()) calendar.addProperty(new ICAL.Property(structuredClone(prop.toJSON())));
    if (!calendar.hasProperty('prodid')) calendar.addPropertyWithValue('prodid','-//Synchronous//Calendar//EN');
    for (const component of [...root.getAllSubcomponents('vtimezone'), ...components]) {
      calendar.addSubcomponent(new ICAL.Component(structuredClone(component.toJSON())));
    }
    const event = new ICAL.Event(calendar.getAllSubcomponents('vevent').find(c => !c.hasProperty('recurrence-id')));
    const fields = calendarFields(event);
    records.push({ id: crypto.randomUUID(), type: safeMeetingUrl(fields.url) ? 'meeting' : 'event', ...fields,
      icalUid: uid, ...{ [event.isRecurring() ? 'series' : 'icalSource']: calendar.toString() } });
  }
  if (!records.length) throw Error('The file contains no importable events.');
  return records;
}

function importCalendar() {
  const picker = element('input');
  picker.type = 'file'; picker.accept = '.ics,text/calendar';
  picker.onchange = async () => {
    const file = picker.files[0];
    if (!file) return;
    try {
      const incoming = readCalendarFile(await file.text());
      const next = [...workspaceRecords];
      for (const event of incoming) {
        const index = next.findIndex(r => r.icalUid === event.icalUid || r.id + '@synchronous.local' === event.icalUid);
        if (index < 0) next.push(event);
        else next[index] = { ...event, id: next[index].id, exceptions: next[index].exceptions };
      }
      const merged = persistRecords(recordsKey, workspaceRecords, next);
      if (!merged) return;
      workspaceRecords = merged;
      calendarState.date = calendarDate(incoming[0].when);
      render();
    } catch (error) { workspaceAlert('Could not import calendar. ' + error.message); }
  };
  picker.click();
}

function calendarOccurrences(record, start, end) {
  if (!record.series && !record.repeat) {
    const from = calendarDate(record.when);
    const until = calendarDate(record.end);
    const overlaps = from < end && (until > from ? until > start : from >= start || (record.allDay
      ? localDayKey(from) === localDayKey(start) : from.getTime() + 30*60000 > start.getTime()));
    return overlaps ? [{ item: record }] : [];
  }
  const source = record.series || calendarEvent(record);
  const components = new ICAL.Component(ICAL.parse(source)).getAllSubcomponents('vevent');
  const series = new ICAL.Event(components.find(c => !c.hasProperty('recurrence-id')));
  const iterator = series.iterator();
  const hits = [];
  const exceptions = record.exceptions || {};
  function add(item, key) {
    if (calendarDate(item.when) < end && calendarDate(item.end || item.when) >= start) hits.push({ item, key });
  }
  for (let i = 0; ; i++) {
    const time = iterator.next();
    if (!time || icalDate(time, series.component, 'dtstart') >= end) break;
    if (i >= 100000) throw Error('This repeating event exceeds the display limit: ' + record.title);
    const key = time.toString();
    if (Object.hasOwn(exceptions, key)) continue;
    const instance = series.getOccurrenceDetails(time);
    if (instance.item.component.getFirstPropertyValue('status') === 'CANCELLED') continue;
    add({ ...record, ...calendarFields(instance.item, instance.startDate, instance.endDate) }, key);
  }
  for (const [key, item] of Object.entries(exceptions)) if (item) add({ ...record, ...item }, key);
  return hits;
}

function occurrenceChange(record, key, item) {
  const fields = item && Object.fromEntries(['title','body','when','end','allDay','url','location','guests','availability','reminder'].map(k => [k,item[k]]));
  return { ...record, exceptions: { ...(record.exceptions || {}), [key]: fields } };
}

function disposeCalendar() {
  calendarState.gridObserver?.disconnect();
  calendarState.dateObserver?.disconnect();
  calendarState.instance?.destroy();
  calendarState.instance = null;
}

async function calendarShareSnapshot(start,end,providers) {
  const first=calendarDate(start),last=calendarDate(end);
  if(!start || !end || localDayKey(first)!==start || localDayKey(last)!==end || end<start ||
    Date.parse(end)-Date.parse(start)>=366*86400000) throw Error('Choose a calendar range of up to 366 days.');
  const until=new Date(last);until.setDate(until.getDate()+1);
  const events=[];
  function add({title,start,end,allDay,private:privateEvent}){
    const from=calendarDate(start),to=calendarDate(end);
    if(!Number.isFinite(+from) || from>=until || (to>from?to<=first:from<first))return;
    const begin=from<first?first:from,finish=to>until?until:to;
    const stamp=value=>allDay?localDayKey(value):value.toISOString();
    events.push({title:privateEvent?'Busy':String(title || '').trim().slice(0,512) || 'Untitled event',
      start:stamp(begin),end:finish>begin?stamp(finish):null,allDay:Boolean(allDay)});
  }
  for(const record of workspaceRecords){
    if(!['meeting','event'].includes(record.type))continue;
    const source=record.series || record.icalSource;
    const privateEvent=record.private || source && new ICAL.Component(ICAL.parse(source)).getAllSubcomponents('vevent')
      .some(event=>['PRIVATE','CONFIDENTIAL'].includes(String(event.getFirstPropertyValue('class')).toUpperCase()));
    for(const {item} of calendarOccurrences(record,first,until)){
      add({title:item.title,start:item.when,end:item.end,allDay:item.allDay,private:privateEvent});
    }
  }
  const params=new URLSearchParams({start:first.toISOString(),end:until.toISOString()});
  const connected=await Promise.all(providers.map(async provider=>{
    try {return (await cloudCalendarRequest(provider+'/events?'+params)).events;}
    catch(e) {throw Error(calendarNames[provider]+' · '+e.message);}
  }));
  for(const group of connected)for(const event of group)add(event);
  if(events.length>5000)throw Error('Choose a shorter date range to share up to 5,000 events.');
  return {start,end,events};
}

function manageCalendarShare(first,last) {
  const dialog=$('file-action-dialog'),body=$('file-action-body'),area=element('div','','share-manager');
  $('file-action-title').textContent='Share calendar';
  const status=element('p');status.setAttribute('role','status');
  const key='synchronous.share.calendar';
  const readKeys=()=>JSON.parse(workspaceStorage.getItem(key) || 'null');
  function withLock(fn){return navigator.locks?navigator.locks.request(key,fn):fn();}
  body.replaceChildren(area,status);dialog.showModal();
  if(workspaceStaticPreview){
    area.append(element('p','Calendar sharing requires a workspace server.'));
    return;
  }
  if(location.protocol==='file:'){
    const link=element('a','Open full workspace');
    link.href='http://127.0.0.1:8080/?calendar='+calendarState.view+'&date='+localDayKey(calendarState.date);
    area.append(element('p','Open the workspace server to publish a shared calendar link.'),link);
    return;
  }
  const defaults={start:localDayKey(first),end:localDayKey(new Date(last-1))};
  let remote,keys=readKeys(),accounts={};
  const active=()=>dialog.open && area.isConnected;
  function run(label,fn) {
    const control=button(label,async()=>{
      for(const action of area.querySelectorAll('button'))action.disabled=true;
      status.textContent='';
      try{await fn();}catch(e){status.textContent=e.message;}
      finally{for(const action of area.querySelectorAll('button'))action.disabled=false;}
    });
    area.append(control);
  }
  async function load() {
    keys=readKeys();remote=null;
    if(keys)try{remote=await shareRequest(keys);}catch(e){if(e.status!==404)throw e;}
  }
  function draw() {
    if(!active())return;
    area.replaceChildren(element('p','Anyone with the link can view the published event titles and times. Private events appear as Busy. Publish an update to share later changes.'));
    const range=remote?.item.calendar || defaults;
    const start=field('From date','input',range.start,area),end=field('Through date','input',range.end,area);
    start.type=end.type='date';
    const sources=Object.entries(accounts).filter(([,account])=>account.connected).map(([provider])=>{
      const label=element('label','Include '+calendarNames[provider],'calendar-share-source'),input=element('input');
      input.type='checkbox';input.checked=keys?.providers?.includes(provider) || false;
      label.prepend(input);area.append(label);return {input,provider};
    });
    if(remote){
      const url=remote.viewUrl || remote.url;
      const link=field('Calendar link','input',url,area);link.readOnly=true;link.onclick=()=>link.select();
      const open=element('a','Open shared calendar');open.href=url;open.target='_blank';open.rel='noopener noreferrer';
      if(['localhost','127.0.0.1'].includes(new URL(url).hostname))
        area.append(element('p','Share from a hosted workspace to give viewers access on other devices.'));
      run('Copy calendar link',async()=>{
        link.select();
        await navigator.clipboard.writeText(url);status.textContent='Calendar link copied.';
      });
      area.append(open);
    }
    run(remote?'Publish calendar update':'Create share link',async()=>{
      const providers=sources.filter(item=>item.input.checked).map(item=>item.provider);
      const calendar=await calendarShareSnapshot(start.value,end.value,providers);
      if(!active())return;
      const updating=Boolean(remote),expected=keys?.id;
      await withLock(async()=>{
        await load();
        if(updating && (remote?.item.type!=='Calendar' || keys?.id!==expected))
          throw Error('The calendar link changed. Reopen sharing to try again.');
        if(!updating && remote){draw();throw Error('A calendar link already exists. Publish an update to change it.');}
        if(updating){
          await shareRequest(keys,'POST',{calendar});
          keys={...keys,providers};
          workspaceStorage.setItem(key,JSON.stringify(keys));
        }else{
          keys={id:crypto.randomUUID(),owner:crypto.randomUUID(),providers};
          workspaceStorage.setItem(key,JSON.stringify(keys));
          await shareRequest(keys,'PUT',{type:'Calendar',name:'Shared calendar',calendar});
        }
        await load();
      });
      draw();status.textContent=updating?'Calendar updated on the same link.':'Calendar link ready.';
    });
    if(remote)run('Revoke calendar link',async()=>{
      if(!await workspaceConfirm('Remove access to the shared calendar?', 'Revoke link'))return;
      await withLock(async()=>{
        await shareRequest(keys,'DELETE');workspaceStorage.removeItem(key);await load();
      });
      draw();status.textContent='Calendar link revoked.';
    });
  }
  status.textContent='Loading calendar sharing…';
  Promise.all([load(),cloudCalendarRequest('status').then(value=>{accounts=value;}).catch(()=>{})])
    .then(()=>{draw();status.textContent='';}).catch(e=>{status.textContent=e.message;});
}

function renderMonthCalendar(host) {
  const toolbar = element('div', '', 'calendar-toolbar');
  const controls = element('div', '', 'calendar-controls');
  const heading = element('h2');
  heading.setAttribute('aria-live', 'polite');
  const dateText = element('time');
  const shortDate = element('time', '', 'calendar-short-date');
  heading.append(dateText,shortDate);
  const dayFormat = new Intl.DateTimeFormat(undefined,{weekday:'short',month:'short',day:'numeric',year:'numeric'});
  function syncDate() {
    const focused = calendar.getDate();
    calendarState.date = focused;
    dateText.dateTime = date.value = localDayKey(focused);
    dateText.textContent = calendar.view.type === 'multiMonthYear' ? String(focused.getFullYear()) : dayFormat.format(focused);
    dateText.title = focused.toLocaleDateString(undefined,{dateStyle:'full'});
    shortDate.dateTime = dateText.dateTime;
    shortDate.title = dateText.title;
    shortDate.textContent = calendar.view.type === 'multiMonthYear' ? dateText.textContent : focused.toLocaleDateString(undefined,{month:'short',day:'numeric'});
  }
  const calendarHost = element('div', '', 'calendar-grid');
  const warning = element('div', '', 'calendar-warning');
  warning.setAttribute('role','status');
  const select = element('select');
  const viewPicker = element('div', '', 'calendar-view-picker');
  const viewLabel = element('span', '', 'calendar-view-label');viewLabel.setAttribute('aria-hidden','true');
  select.setAttribute('aria-label','Calendar view');
  for (const [id,label] of Object.entries(calendarViews)) select.add(new Option(label,id));
  select.value = calendarState.view;
  select.onchange = () => calendar.changeView(select.value);
  viewPicker.append(viewLabel,select);
  const destination = element('select'); destination.hidden = true; destination.setAttribute('aria-label','Create events in');
  destination.add(new Option('This workspace','local')); destination.onchange = () => {cloudCalendars.destination = destination.value;};
  const encounter = (start, end, allDay) => destination.value !== 'local' ? editCloudEvent(destination.value,null,start,end,allDay) : editRecord({ type:'event', allDay,
    when:calendarTime(start,allDay), end:end ? calendarTime(end,allDay) : '' });
  const previous = ribbonTool('Previous period','previous',() => calendar.prev());
  const next = ribbonTool('Next period','next',() => calendar.next());
  controls.append(previous,button('Today',() => {calendar.today();syncDate();}),next);
  const search = element('input');
  search.type = 'search'; search.placeholder = 'Search this calendar'; search.setAttribute('aria-label',search.placeholder);
  search.value = calendarState.search || '';
  search.oninput = () => { calendarState.search = search.value; calendar.refetchEvents(); };
  const date = element('input');
  date.type = 'date'; date.title = 'Go to date'; date.setAttribute('aria-label','Go to date');
  date.onchange = () => { if (date.value) {calendar.gotoDate(date.value);syncDate();} };
  const cabinet = element('details', '', 'calendar-options');
  const summary = element('summary');summary.title = 'Select date';summary.setAttribute('aria-label',summary.title);
  summary.append(outlineIcon('calendarGrid'));
  const menu = element('div','','calendar-tool-menu');
  const dateLabel = element('label','Go to date');dateLabel.append(date);
  menu.append(dateLabel,destination);
  if (workspaceHasProviderAPI) menu.append(ribbonTool('Calendar accounts','plug',calendarAccounts,true),
    ribbonTool('Refresh calendars','redo',() => calendar.refetchEvents(),true));
  let timing=0;
  const matchesTiming=allDay=>!timing || Boolean(allDay)===(timing===1);
  const filters=toolbarChoiceMenu('Filter calendar','filter',['All events','All-day events','Timed events'],index=>{timing=index;calendar.refetchEvents();});
  cabinet.append(summary,menu);
  cabinet.onkeydown = e => {if(e.key === 'Escape') {cabinet.open = false;summary.focus();}};
  const shareCalendar = ()=>{
    manageCalendarShare(calendar.view.currentStart,calendar.view.currentEnd);
  };
  const period = element('div','','calendar-period');
  period.append(controls,heading,viewPicker);
  toolbar.append(period);
  const searchRow=element('div','','library-toolbar calendar-search-row');
  const [more,morePanel]=toolbarMore('More calendar actions', [
      ['Import calendar file', importCalendar],
      ['Export calendar', exportWorkspaceCalendar],
      ['Show or hide weekends', () => calendar.setOption('weekends', !calendar.getOption('weekends'))],
      ['Export visible agenda', () => {
        const {activeStart,activeEnd}=calendar.view;
        const events=calendar.getEvents().filter(event=>event.start<activeEnd && (event.end || event.start)>=activeStart)
          .sort((left,right)=>left.start-right.start);
        chartExportCsv('Calendar agenda',[['Event','Start','End','All day'],...events.map(e=>[e.title,e.startStr,e.endStr,e.allDay?'Yes':'No'])]);
      }]
    ]);
  const compactNavigation = element('div', '', 'calendar-compact-navigation');
  for (const control of [previous,next]) {
    compactNavigation.append(button(control.title, () => {
      morePanel.hidePopover();
      control.click();
    }));
  }
  morePanel.prepend(compactNavigation);
  searchRow.append(toolbarSearch(search),pageCreate('New event','calendar',()=>encounter(calendar.getDate(),null,false)),
    ribbonTool('Share calendar link','link',shareCalendar),...filters,cabinet,more,morePanel);
  const providerWarnings = element('div','','calendar-warning');
  providerWarnings.setAttribute('role','status');
  host.replaceChildren(toolbar,searchRow,warning,providerWarnings,calendarHost);
  placePageSearch(searchRow);
  const instances = new Map();
  function move(info) {
    const { record, key, item } = instances.get(info.event.id);
    const changed = { ...item, when:calendarTime(info.event.start,info.event.allDay),
      end:info.event.end ? calendarTime(info.event.end,info.event.allDay) : '', allDay:info.event.allDay };
    const latest = workspaceRecords.find(r => r.id === record.id);
    if (JSON.stringify(latest) !== JSON.stringify(record)) { info.revert(); render(); return; }
    const saved = key ? occurrenceChange(record,key,changed) : changed;
    const merged = persistRecords(recordsKey,workspaceRecords,workspaceRecords.map(r => r.id === saved.id ? saved : r));
    if (!merged) { info.revert(); return; }
    workspaceRecords = merged; calendar.refetchEvents();
  }
  const calendar = new FullCalendar.Calendar(calendarHost, {
    initialView:calendarState.view, initialDate:calendarState.date || new Date(), headerToolbar:false,
    height:'100%', editable:true, selectable:true, nowIndicator:true, dayMaxEvents:3,
    navLinks:true, eventResizableFromStart:true, defaultTimedEventDuration:'00:30:00', forceEventDuration:true,
    views: {multiMonthYear:{multiMonthMinWidth:240,multiMonthMaxColumns:4,dayMaxEvents:1,showNonCurrentDates:false}},
    datesSet(info) {
      if(info.view.type==='multiMonthYear') {
        calendarHost.querySelectorAll('.fc-multimonth-title').forEach((title,index)=>{
          const firstDay=new Date(info.view.currentStart.getFullYear(),index,1);
          const openMonth=()=>calendar.changeView('dayGridMonth',firstDay);
          title.tabIndex=0;
          title.setAttribute('role','button');
          title.setAttribute('aria-label','Open '+firstDay.toLocaleDateString(undefined,{month:'long',year:'numeric'}));
          title.onclick=openMonth;
          title.onkeydown=event=>{
            if(event.key==='Enter' || event.key===' '){event.preventDefault();openMonth();}
          };
        });
      }
      syncDate();
      calendarState.view = select.value = info.view.type;
      select.title = calendarViews[info.view.type];viewLabel.textContent = select.title;
      viewLabel.dataset.initial = select.title[0];
    },
    select(info) { calendar.unselect(); encounter(info.start,info.end,info.allDay); },
    eventClick(info) {
      const {provider,remote} = info.event.extendedProps;
      if (provider) { editCloudEvent(provider,remote); return; }
      const hit = instances.get(info.event.id);
      if (hit) editRecord(hit.item,hit.key ? {record:hit.record,key:hit.key} : null);
    },
    eventDrop:move, eventResize:move,
    events(range,done) {
      instances.clear();
      const results = [];
      const issues = [];
      for (const record of workspaceRecords.filter(r => r.type === 'meeting' || r.type === 'event')) {
        try {
          for (const hit of calendarOccurrences(record,range.start,range.end)) {
            const {item,key} = hit;
            if(!matchesTiming(item.allDay))continue;
            const query = search.value.trim().toLowerCase();
            if (query && ![item.title,item.body,item.location,...(item.guests || [])].some(v => v?.toLowerCase().includes(query))) continue;
            const id = record.id + (key ? '/' + key : '');
            instances.set(id,{record,key,item});
            results.push({id,title:item.title,start:item.when,end:item.end || undefined,allDay:Boolean(item.allDay)});
          }
        } catch (error) { issues.push(error.message); }
      }
      warning.textContent = issues.join(' · ');
      done(results);
    }
  });
  calendarState.instance = calendar;
  calendar.render();
  calendarState.gridObserver = new ResizeObserver(() => calendar.updateSize());
  calendarState.gridObserver.observe(calendarHost);
  // Compare the rendered date with the space between Today and the view picker.
  const observer = new ResizeObserver(() => {
    heading.classList.toggle('use-short-date', dateText.getBoundingClientRect().width > heading.clientWidth);
  });
  observer.observe(heading);
  observer.observe(dateText);
  calendarState.dateObserver = observer;
  attachConnectedCalendars(calendar,calendarHost,destination,search,providerWarnings,matchesTiming);
}

// Only edit the reminder expressed by the controls. Preserve imported email, absolute and end alarms.
function editableAlarm(component) {
  return component.getAllSubcomponents('valarm').find(alarm => {
    const trigger = alarm.getFirstProperty('trigger');
    const duration = trigger?.getFirstValue();
    return alarm.getFirstPropertyValue('action') === 'DISPLAY' && trigger?.getParameter('related') !== 'END' &&
      typeof duration?.toSeconds === 'function' && duration.toSeconds() <= 0 && duration.toSeconds() % 60 === 0;
  });
}
function relativeReminder(component) {
  const alarm = editableAlarm(component);
  return alarm ? Math.abs(alarm.getFirstPropertyValue('trigger').toSeconds() / 60) : null;
}
function writeInvitePreferences(component, record) {
  if (record.guests) {
    const remaining = new Map(record.guests.map(address => [address.toLowerCase(),address]));
    for (const attendee of component.getAllProperties('attendee')) {
      const uri = String(attendee.getFirstValue());
      if (/^mailto:/i.test(uri) && !remaining.delete(uri.slice(7).toLowerCase())) component.removeProperty(attendee);
    }
    for (const address of remaining.values()) {
      const attendee = component.addPropertyWithValue('attendee','mailto:' + address);
      attendee.setParameter('rsvp','TRUE');
    }
  }
  if (record.availability) component.updatePropertyWithValue('transp', record.availability === 'free' ? 'TRANSPARENT' : 'OPAQUE');
  if (record.reminder !== undefined && record.reminder !== relativeReminder(component)) {
    const previous = editableAlarm(component);
    if (previous) component.removeSubcomponent(previous);
    if (record.reminder !== null) {
      const alarm = new ICAL.Component('valarm');
      alarm.addPropertyWithValue('action','DISPLAY');
      alarm.addPropertyWithValue('description',record.title);
      alarm.addPropertyWithValue('trigger',ICAL.Duration.fromSeconds(-record.reminder * 60));
      component.addSubcomponent(alarm);
    }
  }
}

function exportWorkspaceCalendar() {
  const root = new ICAL.Component('vcalendar');
  root.addPropertyWithValue('version','2.0');
  root.addPropertyWithValue('prodid','-//Synchronous//Calendar//EN');
  const zones = new Set();
  for (const record of workspaceRecords.filter(item => ['event','meeting'].includes(item.type))) {
    const calendar = new ICAL.Component(ICAL.parse(calendarEvent(record)));
    for (const component of calendar.getAllSubcomponents()) {
      if (component.name === 'vtimezone') {
        const id = component.getFirstPropertyValue('tzid');
        if (zones.has(id)) continue;
        zones.add(id);
      }
      root.addSubcomponent(new ICAL.Component(structuredClone(component.toJSON())));
    }
  }
  downloadFile('Synchronous calendar.ics', 'text/calendar;charset=utf-8', root.toString() + '\r\n');
}

function findCalendarSlot(record, occurrence, when, end, allDay) {
  const start = calendarDate(when);
  const originalEnd = calendarDate(end);
  const dayCount = Math.max(1, Math.round((originalEnd - start) / 86400000) || 1);
  const duration = originalEnd > start ? originalEnd - start : 30 * 60000;
  function finish(date) {
    if (!allDay) return new Date(date.getTime() + duration);
    const result = new Date(date); result.setDate(result.getDate() + dayCount); return result;
  }
  const horizon = new Date(start); horizon.setDate(horizon.getDate() + 30);
  const busy = [];
  for (const entry of workspaceRecords.filter(r => ['event','meeting'].includes(r.type))) {
    if (entry.id === record.id && !occurrence) continue;
    for (const hit of calendarOccurrences(entry, start, finish(horizon))) {
      if (hit.item.availability === 'free' || (entry.id === record.id && hit.key === occurrence?.key)) continue;
      const from = calendarDate(hit.item.when);
      let until = calendarDate(hit.item.end);
      if (!(until > from)) {
        until = new Date(from);
        if (hit.item.allDay) until.setDate(until.getDate() + 1);
        else until.setMinutes(until.getMinutes() + 30);
      }
      busy.push([from,until]);
    }
  }
  let current = start;
  for (const [from,until] of busy.sort((a,b) => a[0] - b[0])) {
    if (from >= finish(current)) break;
    if (until <= current) continue;
    current = new Date(until);
    if (allDay && calendarTime(current,false).slice(-5) !== '00:00') {
      current.setDate(current.getDate() + 1); current.setHours(0,0,0,0);
    }
    if (current > horizon) return null;
  }
  return { when: calendarTime(current,allDay), end: calendarTime(finish(current),allDay) };
}
