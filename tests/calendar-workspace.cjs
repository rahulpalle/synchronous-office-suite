// Covers the normal browser import, recurrence editor, scheduling list and calendar export.
const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { chromium } = require('playwright');
const {mkdtemp,rm}=require('node:fs/promises');
const {tmpdir}=require('node:os');
const {join}=require('node:path');

const calendarFile = [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Test//EN',
  'BEGIN:VEVENT', 'UID:weekly@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Launch review',
  'DTSTART;TZID=America/New_York:20270302T110000', 'DTEND;TZID=America/New_York:20270302T120000',
  'RRULE:FREQ=WEEKLY;COUNT=5', 'EXDATE;TZID=America/New_York:20270309T110000', 'END:VEVENT',
  'BEGIN:VEVENT', 'UID:weekly@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Moved review',
  'RECURRENCE-ID;TZID=America/New_York:20270316T110000', 'DTSTART:20270317T200000Z', 'DTEND:20270317T210000Z', 'END:VEVENT',
  'BEGIN:VEVENT', 'UID:offsite@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Offsite',
  'DTSTART;VALUE=DATE:20270303', 'DTEND;VALUE=DATE:20270305', 'ATTENDEE:mailto:guest@example.test','CLASS:PRIVATE',
  'BEGIN:VALARM','ACTION:DISPLAY','TRIGGER:-PT15M','DESCRIPTION:Reminder','END:VALARM', 'END:VEVENT', 'END:VCALENDAR'
].join('\r\n');

(async () => {
  const { createWorkspaceHandler } = await import('../server.mjs');
  const {createShareService}=await import('../share-service.mjs');
  const directory=await mkdtemp(join(tmpdir(),'synchronous-shared-calendar-'));
  const server = createServer(createWorkspaceHandler({apiKey:'',models:[],shareService:createShareService({directory})}));
  await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page = await browser.newPage({viewport:{width:1366,height:850},timezoneId:'America/Los_Angeles'});
    await page.route('https://**/*', r => r.abort());
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    const nav = name => page.locator('#nav').getByRole('button',{name,exact:true}).click();
    const records = () => page.evaluate(() => JSON.parse(localStorage.getItem('synchronous.records')));
    await page.clock.setFixedTime(new Date('2027-03-01T18:00:00Z'));
    await page.goto('http://127.0.0.1:' + server.address().port);
    await nav('Calendar');
    const today=page.locator('.fc-daygrid-day.fc-day-today');
    assert.equal(await today.evaluate(cell=>getComputedStyle(cell).backgroundColor),'rgb(38, 38, 38)');
    const nextDay=page.locator('.fc-daygrid-day[data-date="2027-03-02"]');
    const cell=await nextDay.boundingBox();
    await page.mouse.move(cell.x+10,cell.y+20);
    await page.mouse.down();
    const highlight=page.locator('.fc-highlight').first();
    await highlight.waitFor();
    assert.equal(await highlight.evaluate(node=>getComputedStyle(node).backgroundColor),'rgba(255, 255, 255, 0.22)');
    await page.mouse.up();
    await page.keyboard.press('Escape');
    const monthHeading=page.locator('.calendar-toolbar h2');
    const searchCalendar=page.getByRole('searchbox',{name:'Search this calendar'});
    for(const width of [390,1366]){
      await page.setViewportSize({width,height:850});
      const header=await page.locator('.calendar-period').boundingBox();
      const picker=await page.getByLabel('Calendar view',{exact:true}).boundingBox();
      assert.ok(Math.abs(header.x+header.width-picker.x-picker.width)<1,'View picker aligns with the right edge');
      const searchBounds=await searchCalendar.boundingBox();
      for(const name of ['New event','Import calendar file','Export calendar','Share calendar link','Filter calendar','Select date','More calendar actions']){
        const bounds=await page.getByLabel(name,{exact:true}).first().boundingBox();
        assert.ok(bounds && Math.abs(bounds.y+bounds.height/2-searchBounds.y-searchBounds.height/2)<4,name+' aligns with search');
      }
    }
    assert.equal(await page.locator('.calendar-view-label').textContent(),'Month');
    await page.getByRole('button',{name:'Next period',exact:true}).click();
    assert.equal(await monthHeading.textContent(),'Thu, Apr 1, 2027');
    await page.getByRole('button',{name:'Today',exact:true}).click();
    assert.equal(await monthHeading.textContent(),'Mon, Mar 1, 2027');
    await page.getByLabel('Select date',{exact:true}).click();
    await page.getByLabel('Go to date',{exact:true}).fill('2027-03-05');
    assert.equal(await monthHeading.innerText(),'Fri, Mar 5, 2027');
    await page.getByLabel('Select date',{exact:true}).click();
    await page.getByRole('button',{name:'Today',exact:true}).click();
    assert.equal(await monthHeading.innerText(),'Mon, Mar 1, 2027');
    const view = page.getByLabel('Calendar view');
    assert.deepEqual(await view.locator('option').allTextContents(),['Day','Week','Month','Year','Agenda']);
    for (const id of ['multiMonthYear','timeGridWeek','timeGridDay','listWeek','dayGridMonth']) {
      await view.selectOption(id);
      await page.locator('.fc-' + id + '-view').waitFor();
      if(id==='multiMonthYear'){
        const months=Array.from({length:12},(_,i)=>new Date(2027,i,1).toLocaleString('en-US',{month:'long'}));
        const titles=page.locator('.fc-multimonth-title');
        assert.deepEqual(await titles.allInnerTexts(),months);
        assert.equal(await page.locator('.calendar-view-label').innerText(),'Year');
        await page.getByRole('button',{name:'Next period'}).click();
        assert.equal(await monthHeading.innerText(),'2028');
        assert.deepEqual(await titles.allInnerTexts(),months);
        await page.getByRole('button',{name:'Open June 2028'}).press('Enter');
        assert.equal(await view.inputValue(),'dayGridMonth');
        assert.match(await monthHeading.innerText(),/Jun 1, 2028/);
        await page.getByRole('button',{name:'Today',exact:true}).click();
      }
    }
    await page.context().grantPermissions(['clipboard-read','clipboard-write']);
    assert.ok((await page.locator('.fc-dayGridMonth-view').boundingBox()).height > 450);
    for (let i=0; i<2; i++) {
      const choose = page.waitForEvent('filechooser');
      await page.getByRole('button',{name:'Import calendar file'}).click();
      await (await choose).setFiles({name:'March.ics',mimeType:'text/calendar',buffer:Buffer.from(calendarFile)});
      await page.getByText('Moved review',{exact:true}).waitFor();
    }
    assert.equal((await records()).length,2);
    assert.equal(await page.getByText('Launch review',{exact:true}).count(),3);
    const dialog = page.locator('#file-action-dialog');
    await page.getByText('Moved review',{exact:true}).click();
    assert.equal(await dialog.getByLabel('Start',{exact:true}).inputValue(),'2027-03-17T13:00');
    await dialog.getByLabel('Title',{exact:true}).fill('Revised agenda');
    await dialog.getByRole('button',{name:'Save',exact:true}).click();
    await page.getByText('Revised agenda',{exact:true}).waitFor();
    await page.getByText('Launch review',{exact:true}).last().click();
    await dialog.getByRole('button',{name:'Delete this occurrence',exact:true}).click();
    const confirmation=page.getByRole('dialog',{name:'Delete this occurrence?',exact:true});
    assert.equal(await confirmation.evaluate(el=>getComputedStyle(el).backgroundColor),'rgb(21, 21, 21)');
    await confirmation.getByRole('button',{name:'Cancel'}).click();
    assert.equal(await dialog.isVisible(),true);
    assert.equal(await page.getByText('Launch review',{exact:true}).count(),3);
    await dialog.getByRole('button',{name:'Delete this occurrence',exact:true}).click();
    await confirmation.getByRole('button',{name:'Delete occurrence',exact:true}).click();
    await dialog.waitFor({state:'hidden'});
    assert.equal(await page.getByText('Launch review',{exact:true}).count(),2);
    await page.getByText('Revised agenda',{exact:true}).click();
    async function exportInvite() {
      const download = page.waitForEvent('download');
      await dialog.getByRole('button',{name:'Download calendar invite'}).click();
      const chunks = [];
      for await (const chunk of await (await download).createReadStream()) chunks.push(chunk);
      return Buffer.concat(chunks).toString();
    }
    const updated = await exportInvite();
    assert.match(updated,/SUMMARY:Revised agenda/);
    assert.match(updated,/STATUS:CANCELLED/);
    assert.match(updated,/EXDATE;TZID=America\/New_York:20270309T110000/);
    await dialog.getByRole('button',{name:'Cancel'}).click();
    await page.getByText('Offsite',{exact:true}).click();
    assert.equal(await dialog.getByLabel('All day').isChecked(),true);
    const offsite = await exportInvite();
    assert.match(offsite,/ATTENDEE:mailto:guest@example.test/);
    assert.match(offsite,/BEGIN:VALARM/);
    assert.match(offsite,/DTEND;VALUE=DATE:20270305/);
    await dialog.getByRole('button',{name:'Cancel'}).click();
    await page.clock.setFixedTime(new Date('2027-03-10T16:00Z'));
    await nav('Scheduled');
    await page.getByRole('button',{name:/Revised agenda/}).click();
    assert.equal(await dialog.getByLabel('Start',{exact:true}).inputValue(),'2027-03-17T13:00');
    await dialog.getByRole('button',{name:'Cancel'}).click();
    await nav('Calendar');
    await page.getByRole('button',{name:'New event',exact:true}).click();
    await dialog.getByLabel('Title',{exact:true}).fill('Design check');
    await dialog.getByLabel('Start',{exact:true}).fill('2027-03-20T10:15');
    await dialog.getByLabel('End (exclusive for all-day events)').fill('2027-03-20T11:15');
    await dialog.getByLabel('Repeat',{exact:true}).selectOption('WEEKLY');
    await dialog.getByRole('button',{name:'Save',exact:true}).click();
    assert.ok(await page.getByText('Design check',{exact:true}).count() >= 2);
    await page.reload(); await nav('Calendar');
    await page.getByText('Revised agenda',{exact:true}).waitFor();
    await page.getByRole('button',{name:'New event',exact:true}).click();
    await dialog.getByLabel('Title',{exact:true}).fill('Availability check');
    await dialog.getByLabel('Start',{exact:true}).fill('2027-03-20T10:30');
    await dialog.getByLabel('End (exclusive for all-day events)').fill('2027-03-20T11:00');
    await dialog.getByRole('button',{name:'Find available time'}).click();
    assert.equal(await dialog.getByLabel('Start',{exact:true}).inputValue(),'2027-03-20T11:15');
    assert.equal(await dialog.getByLabel('End (exclusive for all-day events)').inputValue(),'2027-03-20T11:45');
    await dialog.getByLabel('Guests',{exact:true}).fill('qa@example.test, ops@example.test');
    await dialog.getByLabel('Calendar invite reminder').selectOption('10');
    await dialog.getByLabel('Show as').selectOption('free');
    await dialog.getByRole('button',{name:'Save',exact:true}).click();
    await page.getByLabel('Search this calendar').fill('ops@example.test');
    await page.getByText('Availability check',{exact:true}).waitFor();
    await page.locator('.fc-event').filter({hasText:'Design check'}).first().waitFor({state:'detached'});
    const backup = page.waitForEvent('download');
    await page.getByRole('button',{name:'Export calendar',exact:true}).click();
    const bytes = []; for await(const chunk of await (await backup).createReadStream()) bytes.push(chunk);
    const calendar = Buffer.concat(bytes).toString();
    assert.match(calendar,/ATTENDEE;RSVP=TRUE:mailto:qa@example.test/i);
    assert.match(calendar,/TRIGGER:-PT10M/);assert.match(calendar,/TRANSP:TRANSPARENT/);
    assert.match(calendar,/Revised agenda/);
    await page.route('**/api/calendars/status',route=>route.fulfill({json:{google:{connected:true}}}));
    await page.route('**/api/calendars/google/events?*',route=>route.fulfill({json:{events:[
      {title:'Connected demo',start:'2027-03-18T16:00:00.000Z',end:'2027-03-18T16:30:00.000Z',allDay:false,
        guests:['hidden@example.test'],join:'https://meeting.example.test/private'},
      {title:'Hidden provider title',private:true,start:'2027-03-19',end:'2027-03-20',allDay:true}
    ]}}));
    await page.getByRole('button',{name:'Share calendar link'}).click();
    await dialog.getByLabel('From date').fill('2027-03-01');
    await dialog.getByLabel('Through date').fill('2027-03-31');
    await dialog.getByLabel('Include Google Calendar').check();
    await dialog.getByRole('button',{name:'Create share link',exact:true}).click();
    const linkField=dialog.getByLabel('Calendar link',{exact:true});
    await linkField.waitFor();
    const link=await linkField.inputValue();
    await dialog.getByRole('button',{name:'Copy calendar link',exact:true}).click();
    assert.equal(await page.evaluate(()=>navigator.clipboard.readText()),link);
    const guest=await browser.newPage({timezoneId:'America/New_York'});
    await guest.goto(link);
    await guest.getByRole('heading',{name:'Shared calendar',exact:true}).waitFor();
    const agenda=guest.locator('.shared-calendar-agenda');
    for(const title of ['Revised agenda','Design check','Connected demo','Availability check'])await agenda.getByText(title,{exact:true}).first().waitFor();
    assert.equal(await agenda.getByText('Busy',{exact:true}).count(),2);
    const url=new URL(link),headers={Authorization:'Bearer '+url.hash.slice(1)};
    const snapshot=await (await fetch(url.origin+'/shared/item',{headers})).json();
    assert.equal(snapshot.readOnly,true);
    assert.doesNotMatch(JSON.stringify(snapshot),/Offsite|Hidden provider title|@example.test|meeting.example.test/);
    assert.equal((await fetch(url.origin+'/shared/messages',{method:'POST',headers:{...headers,'Content-Type':'application/json'},
      body:JSON.stringify({name:'Guest',text:'No changes'})})).status,403);
    await dialog.getByLabel('Through date').fill('2027-03-17');
    await dialog.getByRole('button',{name:'Publish calendar update'}).click();
    await dialog.getByText('Calendar updated on the same link.').waitFor();
    assert.equal(await linkField.inputValue(),link);
    await guest.reload();
    await agenda.getByText('Revised agenda',{exact:true}).waitFor();
    assert.equal(await agenda.getByText('Connected demo',{exact:true}).count(),0);
    await dialog.getByRole('button',{name:'Revoke calendar link'}).click();
    await page.getByRole('dialog',{name:'Remove access to the shared calendar?'}).getByRole('button',{name:'Revoke link'}).click();
    await dialog.getByText('Calendar link revoked.').waitFor();
    await guest.reload();
    await guest.getByText('This share is unavailable.',{exact:true}).waitFor();
    await dialog.getByRole('button',{name:'Create share link',exact:true}).click();
    await linkField.waitFor();
    assert.notEqual(await linkField.inputValue(),link);
    await guest.close();
    assert.deepEqual(errors,[]);
    console.log('Calendar passed recurrence, editing, ICS export, and view-only sharing with update and revocation.');
  } finally {
    if (browser) await browser.close();
    await new Promise(resolve=>server.close(resolve));
    await rm(directory,{recursive:true,force:true});
  }
})().catch(error => {console.error(error);process.exitCode=1;});
