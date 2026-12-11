const calendarNames = {google:'Google Calendar',microsoft:'Outlook Calendar'};
const cloudCalendars = {accounts:{},destination:'local'};

async function cloudCalendarRequest(path,method='GET',data) {
  const response = await fetch('/api/calendars/' + path,{method,cache:'no-store',
    headers:{'Content-Type':'application/json','X-Workspace-Calendar':'1'},body:data ? JSON.stringify(data) : undefined});
  const result = await response.json();
  if (!response.ok) throw Error(result.error || 'Calendar request failed.');
  return result;
}
async function calendarAccounts() {
  const dialog = $('file-action-dialog');
  $('file-action-title').textContent = 'Calendar accounts';
  const content = $('file-action-body'); const status = element('p','Loading accounts…');
  content.replaceChildren(status); dialog.showModal();
  try {
    const accounts = await cloudCalendarRequest('status');
    if (!dialog.open || !status.isConnected) return;
    status.remove();
    for (const [provider,account] of Object.entries(accounts)) {
      const row = element('div','','cloud-account');
      const name = element('strong',calendarNames[provider]);
      const info = element('small',account.connected ? 'Connected for this session' : account.configured ? 'Account disconnected' : 'OAuth credentials required on this server');
      row.append(name,info);
      if (account.configured) row.append(button(account.connected ? 'Disconnect' : 'Connect', async () => {
        if (!account.connected) { location.assign('/api/calendars/' + provider + '/connect'); return; }
        try { await cloudCalendarRequest(provider + '/disconnect','POST'); dialog.close(); render(); } catch(error) { info.textContent = error.message; }
      }));
      content.append(row);
    }
    content.append(button('Done',() => dialog.close()));
  } catch(error) { status.textContent = error.message; }
}
async function attachConnectedCalendars(calendar,host,destination,search,warning,matchesTiming) {
  if (!workspaceHasProviderAPI) return;
  try {
    const accounts = await cloudCalendarRequest('status');
    if (!host.isConnected || calendarState.instance !== calendar) return;
    cloudCalendars.accounts = accounts;
    for (const [provider,account] of Object.entries(accounts)) {
      if (!account.connected) continue;
      destination.add(new Option(calendarNames[provider],provider));
      calendar.addEventSource({id:provider,editable:false,color:provider === 'google' ? '#375991' : '#593f7e',
        async events(range,done) {
          try {
            const params = new URLSearchParams({start:range.start.toISOString(),end:range.end.toISOString()});
            const {events} = await cloudCalendarRequest(provider + '/events?' + params);
            const query = search.value.trim().toLowerCase();
            done(events.filter(item => matchesTiming(item.allDay) && [item.title,item.location,...item.guests].some(v => v.toLowerCase().includes(query))).map(event => ({
              id:provider + ':' + event.id,title:event.title,start:event.start,end:event.end,allDay:event.allDay,extendedProps:{provider,remote:event}
            })));
            warning.querySelector('[data-provider="' + provider + '"]')?.remove();
          } catch(error) {
            done([]);
            let line = warning.querySelector('[data-provider="' + provider + '"]');
            if (!line) { line = element('p'); line.dataset.provider = provider; warning.append(line); }
            line.textContent = calendarNames[provider] + ' · ' + error.message;
          }
        }});
    }
    destination.hidden = destination.options.length < 2;
    destination.value = accounts[cloudCalendars.destination]?.connected ? cloudCalendars.destination : 'local';
  } catch(error) {
    if (host.isConnected) warning.textContent = error.message;
  }
}
function editCloudEvent(provider,record,start,end,allDay=false,video=false) {
  const dialog = $('file-action-dialog'), form = element('form');
  const existing = Boolean(record), readonly = existing && !record.editable;
  $('file-action-title').textContent = calendarNames[provider] + (existing ? ' event' : ' · New event');
  $('file-action-body').replaceChildren(form);
  const title = field('Title','input',record?.title || '',form); title.required = true;
  const whole = field('All day','input','',form); whole.type = 'checkbox'; whole.checked = record?.allDay ?? allDay;
  const begin = field('Start','input','',form), finish = field('End (exclusive for all-day events)','input','',form);
  function setType() { for (const input of [begin,finish]) input.type = whole.checked ? 'date' : 'datetime-local'; }
  setType();
  const from = record ? calendarDate(record.start) : start || new Date();
  const until = end ? new Date(end) : new Date(from);
  if (!end && whole.checked) until.setDate(until.getDate()+1);
  else if (!end) until.setMinutes(until.getMinutes()+30);
  begin.value = calendarTime(from,whole.checked); finish.value = calendarTime(record ? calendarDate(record.end) : until,whole.checked);
  begin.required = finish.required = true;
  whole.onchange = () => {
    const values = [begin.value,finish.value]; setType();
    [begin,finish].forEach((input,i) => {input.value = whole.checked ? values[i].slice(0,10) : values[i] + 'T09:00';});
  };
  const place = field('Location','input',record?.location || '',form);
  const guests = field('Guests','input',(record?.guests || []).join(', '),form); guests.type='email'; guests.multiple = true;
  // Keep the organizer's attendee list, responses and provider-managed online meeting body intact on edits.
  guests.readOnly = existing;
  const available = field('Show as','select','',form);
  available.add(new Option('Busy','busy')); available.add(new Option('Free','free')); available.value = record?.availability || 'busy';
  const addVideo = existing ? null : field(provider === 'google' ? 'Add Google Meet' : 'Add Teams meeting','input','',form);
  if (addVideo) {addVideo.type = 'checkbox';addVideo.checked = video;}
  if (readonly) for (const control of form.elements) control.disabled = true;
  const notice = element('p'); notice.setAttribute('role','status'); form.append(notice);
  if (!readonly) notice.textContent = 'Changes are saved to your account. The provider can notify guests.';
  const actions = element('div','','actions');
  if (!readonly) actions.append(element('button',existing ? 'Save changes' : 'Create event','primary'));
  actions.append(button(readonly ? 'Done' : 'Cancel',() => dialog.close()));
  if (record?.join && safeMeetingUrl(record.join)) actions.append(meetingAnchor('Join meeting',record.join));
  if (record?.web && safeMeetingUrl(record.web)) actions.append(meetingAnchor('Open in ' + calendarNames[provider],record.web));
  if (record?.join && safeMeetingUrl(record.join)) {
    actions.append(button('Open meeting notes',() => openMeetingNote({id:provider + ':' + record.id},record.title,'')));
    actions.append(button('Draft follow-up',() => editRecord({type:'draft',title:'Follow-up · ' + record.title,recipient:record.guests.join(', ')})));
  }
  const readFields = () => ({title:title.value.trim(),location:place.value.trim(),availability:available.value,
    start:begin.value,end:finish.value,allDay:whole.checked});
  const initialFields = readFields();
  const requestId = crypto.randomUUID();
  async function submit(method,payload) {
    for (const control of actions.querySelectorAll('button')) control.disabled = true;
    try {
      await cloudCalendarRequest(provider + '/events',method,payload);
      dialog.close(); if (view === 'Meetings') render(); else calendarState.instance?.refetchEvents();
    } catch(error) {notice.textContent = error.message;}
    finally {for (const control of actions.querySelectorAll('button')) control.disabled = false;}
  }
  if (existing && !readonly) actions.append(button('Delete event',async () => {
    if (await workspaceConfirm('Delete this event from ' + calendarNames[provider] + '? The provider can notify guests.', 'Delete event')) submit('DELETE',{id:record.id,etag:record.etag});
  }));
  form.append(actions);
  form.onsubmit = event => {
    event.preventDefault(); if (readonly) return;
    if (!title.value.trim() || !(calendarDate(finish.value) > calendarDate(begin.value))) {notice.textContent = 'Enter a title and an end after the start.';return;}
    const fields = readFields();
    const changed = Object.keys(fields).filter(key => fields[key] !== initialFields[key]);
    if (existing && !changed.length) {dialog.close();return;}
    const stamp = value => whole.checked ? value : calendarDate(value).toISOString();
    submit(existing ? 'PATCH' : 'POST',{id:record?.id,etag:record?.etag,requestId,changed,title:title.value.trim(),location:place.value.trim(),availability:available.value,
      allDay:whole.checked,start:stamp(begin.value),end:stamp(finish.value),guests:guests.value.split(',').map(s => s.trim()).filter(Boolean),video:addVideo?.checked || false});
  };
  dialog.showModal();
}
