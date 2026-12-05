let meetingOrigin = null;
function isLocalRoom(url) {
  return url.protocol === 'http:' && ['localhost','127.0.0.1'].includes(url.hostname) && url.pathname === '/call.html' &&
    /^#[a-f0-9-]{36}$/i.test(url.hash);
}
function newMeetingLink() {
  return new URL('/call.html#' + crypto.randomUUID(),meetingOrigin || location.origin).href;
}
function meetingDestination(value) {
  const raw = value.trim();
  if (/^[a-z]{3}-[a-z]{4}-[a-z]{3}$/i.test(raw)) return 'https://meet.google.com/' + raw.toLowerCase();
  try {
    const url = new URL(raw);
    return safeMeetingUrl(url.href) && !url.username && !url.password ? url.href : '';
  } catch { return ''; }
}
function meetingAnchor(name,url) {
  const link = element('a',name,'join-meeting'); link.href = url; link.target = '_blank'; link.rel = 'noopener noreferrer';
  return link;
}
function renderMeetingLobby(host) {
  const lobby = element('div','','meeting-lobby'); host.prepend(lobby);
  const tools = element('div','','meeting-launch');
  const invite = element('div','','meeting-invite'); invite.hidden = true;
  const launch = ribbonTool('Start meeting','video',() => meetingAnchor('Open room',newMeetingLink()).click(),true);
  const later = ribbonTool('Create invite link','link',() => {
    const link = newMeetingLink();
    invite.hidden = false; invite.replaceChildren();
    const address = field('Meeting link','input',link,invite); address.readOnly = true;
    invite.append(button('Copy link',async () => { try {await navigator.clipboard.writeText(link);} catch {address.select();} }),meetingAnchor('Open room',link));
    if (isLocalRoom(new URL(link))) invite.append(element('p','This room is on this computer. Use Google Meet or Teams for an external call.'));
  },true);
  if (location.protocol !== 'file:') {
    // Wait for the service address before generating an invitation on the wrong host.
    launch.disabled = later.disabled = true;
    fetch('/api/meeting-settings').then(r => r.ok ? r.json() : {}).then(config => {
      meetingOrigin = config.origin || location.origin;
      launch.disabled = later.disabled = false;
    }).catch(() => {meetingOrigin = location.origin; launch.disabled = later.disabled = false;});
    tools.append(launch,later);
  }
  const providers = element('details','','meeting-providers');
  providers.append(element('summary','Other providers'),meetingAnchor('Google Meet','https://meet.google.com/'),meetingAnchor('Microsoft Teams','https://teams.microsoft.com/'));

  const join = element('form','','meeting-join');
  const address = element('input'); address.required = true; address.placeholder = 'Meeting link or Google Meet code'; address.setAttribute('aria-label',address.placeholder);
  address.oninput = () => address.setCustomValidity('');
  const submit = element('button','Join'); submit.type = 'submit';
  join.append(address,submit);
  join.onsubmit = e => { e.preventDefault(); const link = meetingDestination(address.value); if (link) meetingAnchor('Join meeting',link).click();
    else {address.setCustomValidity('Enter a valid meeting link or Google Meet code.');address.reportValidity();} };
  if (location.protocol !== 'file:') providers.append(button('Calendar accounts',calendarAccounts));
  lobby.append(tools,join,providers,invite);
  return providers;
}
function openMeetingNote(record, title, body) {
  const previous = files.find(file => file.meetingId === record.id && !file.trash && file.type === 'Note');
  if (previous) { $('file-action-dialog').close(); openWorkspaceFile(previous); return; }
  const note = create('Note',title + ' · Meeting notes',body);
  note.meetingId = record.id;
  note.note = {labels:['Meetings'],items:[]};
  if (save([...files,note])) { $('file-action-dialog').close(); openWorkspaceFile(note); }
}

function renderMeetings(host) {
  const providers = renderMeetingLobby(host);
  const sources = new Map();
  let requestNumber = 0;
  const status = element('div','','calendar-warning');status.setAttribute('role','status');
  const bar = element('div','','meeting-list-tools');
  const periods = element('div','','meeting-periods');
  const upcoming = button('Upcoming',() => { period = 'upcoming';refresh(); });
  const past = button('Past',() => { period = 'past';refresh(); });
  periods.append(upcoming,past);
  const search = element('input');
  search.type = 'search';search.placeholder = 'Search meetings';search.setAttribute('aria-label',search.placeholder);
  let period = 'upcoming';
  const schedule = ribbonTool('Schedule meeting','calendar',() => editRecord({type:'meeting'}),true);
  bar.append(periods,search,schedule);
  const list = element('div','','meeting-list');host.append(bar,status,list);
  async function refresh() {
    const generation = ++requestNumber;
    sources.clear();status.replaceChildren();draw();
    if (location.protocol === 'file:') return;
    try {
      const accounts = await cloudCalendarRequest('status');
      if (!list.isConnected || requestNumber !== generation) return;
      providers.querySelectorAll('[data-schedule-provider]').forEach(node => node.remove());
      const start = new Date(), end = new Date();
      if (period === 'upcoming') end.setDate(end.getDate() + 90); else start.setDate(start.getDate() - 90);
      const params = new URLSearchParams({start:start.toISOString(),end:end.toISOString()});
      await Promise.all(Object.keys(calendarNames).filter(p => accounts[p]?.connected).map(async provider => {
        const scheduleCloud = button(provider === 'google' ? 'Schedule Google Meet' : 'Schedule Teams meeting',() => {
          editCloudEvent(provider,null,new Date(),null,false,true);
        });
        scheduleCloud.dataset.scheduleProvider = provider;providers.append(scheduleCloud);
        try {
          const result = await cloudCalendarRequest(provider + '/events?' + params);
          if (!list.isConnected || requestNumber !== generation) return;
          sources.set(provider,result.events.filter(event => safeMeetingUrl(event.join)).map(event => ({
            provider,remote:event,title:event.title,when:event.start,end:event.end,allDay:event.allDay,guests:event.guests,url:event.join,location:event.location
          })));
          draw();
        } catch(error) {if (list.isConnected && requestNumber === generation) status.append(element('p',calendarNames[provider] + ' · ' + error.message));}
      }));
    } catch(error) {if (list.isConnected && requestNumber === generation) status.textContent = error.message;}
  }
  function draw() {
    list.replaceChildren();
    upcoming.setAttribute('aria-pressed',String(period === 'upcoming'));past.setAttribute('aria-pressed',String(period === 'past'));
    const now = new Date();
    const records = period === 'upcoming' ? localRecordsFor('Scheduled').filter(r => r.type === 'meeting') :
      localRecordsFor('Meetings').filter(r => calendarDate(r.when) < now).reverse();
    const query = search.value.trim().toLowerCase();
    const found = [...records,...[...sources.values()].flat()].sort((a,b) => (period === 'upcoming' ? 1 : -1) * (calendarDate(a.when) - calendarDate(b.when))).filter(record => [record.title,record.location,record.body,...(record.guests || [])].some(value => value?.toLowerCase().includes(query)));
    for (const record of found) {
      const row = element('div','','meeting-entry');
      const date = calendarDate(record.when);
      const stamp = element('time','','meeting-date');stamp.dateTime = record.when;
      stamp.append(element('small',date.toLocaleDateString(undefined,{month:'short'})),element('strong',String(date.getDate())));
      const open = button('',() => record.provider ? editCloudEvent(record.provider,record.remote) : editRecord(record),'meeting-entry-title');
      open.append(element('strong',record.title),element('small',record.allDay ? 'All day' : date.toLocaleTimeString(undefined,{hour:'numeric',minute:'2-digit'})));
      if (record.provider) open.append(element('small',calendarNames[record.provider]));
      row.append(stamp,open);
      if (safeMeetingUrl(record.url)) row.append(meetingAnchor('Join',record.url));
      list.append(row);
    }
    if (!found.length) {
      const empty = element('div','','meeting-empty');
      empty.append(outlineIcon(query ? 'find' : 'calendar'),element('p',query ? 'No matching meetings.' : period === 'upcoming' ? 'No upcoming meetings' : 'No past meetings'));
      list.append(empty);
    }
  }
  search.oninput = draw;refresh();
}
