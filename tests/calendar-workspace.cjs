// Covers the normal browser import, recurrence editor, scheduling list and calendar export.
const assert = require('node:assert/strict');
const { createServer } = require('node:http');
const { chromium } = require('playwright');

const calendarFile = [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Test//EN',
  'BEGIN:VEVENT', 'UID:weekly@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Launch review',
  'DTSTART;TZID=America/New_York:20270302T110000', 'DTEND;TZID=America/New_York:20270302T120000',
  'RRULE:FREQ=WEEKLY;COUNT=5', 'EXDATE;TZID=America/New_York:20270309T110000', 'END:VEVENT',
  'BEGIN:VEVENT', 'UID:weekly@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Moved review',
  'RECURRENCE-ID;TZID=America/New_York:20270316T110000', 'DTSTART:20270317T200000Z', 'DTEND:20270317T210000Z', 'END:VEVENT',
  'BEGIN:VEVENT', 'UID:offsite@example.test', 'DTSTAMP:20270101T000000Z', 'SUMMARY:Offsite',
  'DTSTART;VALUE=DATE:20270303', 'DTEND;VALUE=DATE:20270305', 'ATTENDEE:mailto:guest@example.test',
  'BEGIN:VALARM','ACTION:DISPLAY','TRIGGER:-PT15M','DESCRIPTION:Reminder','END:VALARM', 'END:VEVENT', 'END:VCALENDAR'
].join('\r\n');

(async () => {
  const { createWorkspaceHandler } = await import('../server.mjs');
  const server = createServer(createWorkspaceHandler({apiKey:'',models:[]}));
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
    const monthHeading=page.locator('.calendar-toolbar h2');
    await page.getByRole('button',{name:'Next period',exact:true}).click();
    assert.equal(await monthHeading.textContent(),'April 2027');
    await page.getByRole('button',{name:'Today',exact:true}).click();
    assert.equal(await monthHeading.textContent(),'March 2027');
    const view = page.getByLabel('Calendar view');
    for (const id of ['timeGridWeek','timeGridDay','listWeek','dayGridMonth']) {
      await view.selectOption(id);
      await page.locator('.fc-' + id + '-view').waitFor();
    }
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
    await page.locator('.calendar-options summary').click();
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
    assert.deepEqual(errors,[]);
    console.log('Calendar passed view changes, recurrent and all-day imports, DST, exceptions, local editing, schedule, reload and ICS export.');
  } finally {
    if (browser) await browser.close();
    server.close();
  }
})().catch(error => {console.error(error);process.exitCode=1;});
