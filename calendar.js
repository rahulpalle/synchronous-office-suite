const localDayKey = date => [date.getFullYear(), String(date.getMonth() + 1).padStart(2, '0'), String(date.getDate()).padStart(2, '0')].join('-');
const calendarTime = (date, allDay) => allDay ? localDayKey(date) : localDayKey(date) + 'T' + [date.getHours(),date.getMinutes()].map(n => String(n).padStart(2,'0')).join(':');
const calendarDate = value => new Date(value?.length === 10 ? value + 'T00:00' : value);
const calendarState = { view: 'dayGridMonth', date: null, instance: null };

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
  calendarState.instance?.destroy();
  calendarState.instance = null;
}

function renderMonthCalendar(host) {
  const viewNames = { dayGridMonth: 'Month', timeGridWeek: 'Week', timeGridDay: 'Day', listWeek: 'Agenda' };
  const toolbar = element('div', '', 'calendar-toolbar');
  const controls = element('div', '', 'calendar-controls');
  const heading = element('h2');
  heading.setAttribute('aria-live', 'polite');
  const calendarHost = element('div', '', 'calendar-grid');
  const warning = element('div', '', 'calendar-warning');
  warning.setAttribute('role','status');
  const select = element('select');
  select.setAttribute('aria-label','Calendar view');
  for (const [id,label] of Object.entries(viewNames)) select.add(new Option(label,id));
  select.value = calendarState.view;
  select.onchange = () => calendar.changeView(select.value);
  const destination = element('select'); destination.hidden = true; destination.setAttribute('aria-label','Create events in');
  destination.add(new Option('This workspace','local')); destination.onchange = () => {cloudCalendars.destination = destination.value;};
  const encounter = (start, end, allDay) => destination.value !== 'local' ? editCloudEvent(destination.value,null,start,end,allDay) : editRecord({ type:'event', allDay,
    when:calendarTime(start,allDay), end:end ? calendarTime(end,allDay) : '' });
  const previous = ribbonTool('Previous period','previous',() => calendar.prev());
  const next = ribbonTool('Next period','next',() => calendar.next());
  controls.append(previous,next,button('Today',() => calendar.today()));
  const search = element('input');
  search.type = 'search'; search.placeholder = 'Search this calendar'; search.setAttribute('aria-label',search.placeholder);
  search.value = calendarState.search || '';
  search.oninput = () => { calendarState.search = search.value; calendar.refetchEvents(); };
  const date = element('input');
  date.type = 'date'; date.title = 'Go to date'; date.setAttribute('aria-label','Go to date');
  date.onchange = () => { if (date.value) calendar.gotoDate(date.value); };
  const cabinet = element('details', '', 'calendar-options');
  const summary = element('summary');summary.title = 'Calendar tools';summary.setAttribute('aria-label','Calendar tools');
  summary.append(outlineIcon('filter'));
  const menu = element('div','','calendar-tool-menu');
  const dateLabel = element('label','Go to date');dateLabel.append(date);
  menu.append(search,dateLabel,destination);
  if (location.protocol !== 'file:') menu.append(ribbonTool('Calendar accounts','plug',calendarAccounts,true),
    ribbonTool('Refresh calendars','redo',() => calendar.refetchEvents(),true));
  menu.append(ribbonTool('Export calendar','export',exportWorkspaceCalendar,true));
  cabinet.append(summary,menu);
  cabinet.onkeydown = e => {if(e.key === 'Escape') {cabinet.open = false;summary.focus();}};
  toolbar.append(controls, heading, select, cabinet, ribbonTool('Import calendar file','import',importCalendar), button('New event',() => encounter(calendar.getDate(),null,false),'calendar-new'));
  const providerWarnings = element('div','','calendar-warning');
  providerWarnings.setAttribute('role','status');
  host.replaceChildren(toolbar,warning,providerWarnings,calendarHost);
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
    datesSet(info) { date.value = localDayKey(calendar.getDate()); heading.textContent = info.view.title; calendarState.date = calendar.getDate(); calendarState.view = select.value = info.view.type; },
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
  attachConnectedCalendars(calendar,calendarHost,destination,search,providerWarnings);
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
