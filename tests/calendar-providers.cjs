// Run the actual OAuth callback and provider handlers against deterministic provider responses.
const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {createHash} = require('node:crypto');
const {chromium} = require('playwright');
(async () => {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const challenges = {}, rows = {google:new Map(),microsoft:new Map()}, writes=[];
  const env = Object.fromEntries(['GOOGLE','MICROSOFT'].flatMap(p => ['ID','SECRET'].map(s => ['SYNCHRONOUS_' + p + '_CLIENT_' + s,'fixture'])));
  const upstream = async (target,opts) => {
    const url = new URL(target), p = /google/.test(url.host) ? 'google' : 'microsoft';
    if (url.pathname.endsWith('/token')) {
      const account = opts.body.get('redirect_uri').includes('/onenote/') ? 'onenote' : p;
      assert.equal(createHash('sha256').update(opts.body.get('code_verifier')).digest('base64url'),challenges[account]);
      assert.equal(opts.body.get('code'),'synthetic');
      return Response.json({access_token:p + '-fixture',expires_in:3600});
    }
    assert.equal(opts.headers.Authorization,'Bearer ' + p + '-fixture');
    if (url.pathname.includes('/onenote/pages')) {
      if (opts.method === 'POST') {
        assert.match(opts.body,/OneNote fixture/); assert.match(opts.body,/data-tag="to-do:completed"/);
        return Response.json({links:{oneNoteWebUrl:{href:'https://www.onenote.com/'}}},{status:201});
      }
      if (url.pathname.endsWith('/content')) return new Response('<html><head><title>Notebook</title></head><body><p>Meeting text</p><p data-tag="to-do:completed">Checked task</p></body></html>');
      return Response.json({value:[{id:'one-1',title:'OneNote fixture'}]});
    }
    if (!opts.method) return Response.json({[p === 'google' ? 'items' : 'value']:[...rows[p].values()]});
    const dto = opts.body ? JSON.parse(opts.body) : undefined;
    writes.push({p,method:opts.method,dto,url:url.href});
    if (opts.method !== 'POST') assert.equal(opts.headers['If-Match'],'"v1"');
    const id = opts.method === 'POST' ? 'fixture' : url.pathname.split('/').at(-1);
    if (opts.method === 'DELETE') rows[p].delete(id);
    else rows[p].set(id,{...rows[p].get(id),...dto,id,
      ...(dto.conferenceData ? {hangoutLink:'https://meet.google.com/abc-defg-hij'} : {}),
      ...(dto.isOnlineMeeting ? {onlineMeeting:{joinUrl:'https://teams.microsoft.com/l/meetup-join/fixture'}} : {}),etag:'"v1"','@odata.etag':'"v1"',organizer:{self:true},isOrganizer:true});
    return Response.json({id});
  };
  const server = createServer(createWorkspaceHandler({calendarOptions:{env,upstream}}));
  await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
  const url = 'http://127.0.0.1:' + server.address().port;
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page = await browser.newPage({viewport:{width:1440,height:900}});
    await page.clock.setFixedTime(new Date('2026-12-03T16:00:00Z'));
    const errors = []; page.on('pageerror',e => errors.push(e.message));
    await page.route('https://**/*',route => route.abort());
    await page.route(/\/api\/(?:calendars\/[^/]+|onenote)\/connect(?:\?return=settings)?$/,async route => {
      const initial = await route.fetch({maxRedirects:0});
      const target = new URL(initial.headers().location), params = target.searchParams;
      const p = target.host === 'accounts.google.com' ? 'google' : 'microsoft';
      assert.ok(['accounts.google.com','login.microsoftonline.com'].includes(target.host));
      const account = params.get('redirect_uri').includes('/onenote/') ? 'onenote' : p;
      challenges[account] = params.get('code_challenge');
      assert.equal(params.get('code_challenge_method'),'S256');
      const cb = new URL(params.get('redirect_uri'));cb.searchParams.set('state',params.get('state'));cb.searchParams.set('code','synthetic');
      await route.fulfill({status:302,headers:{Location:cb.href},body:''});
    });
    await page.goto(url);
    await page.locator('#nav').getByRole('button',{name:'Calendar',exact:true}).click();
    const tools = page.locator('details.calendar-options'), dialog = page.locator('#file-action-dialog');
    const btn = (parent,name) => parent.getByRole('button',{name,exact:true});
    for (const [p,label] of [['google','Google Calendar'],['microsoft','Outlook Calendar']]) {
      await tools.locator('summary').click(); await btn(tools,'Calendar accounts').click();
      await btn(dialog.locator('.cloud-account').filter({hasText:label}),'Connect').click();
      await page.locator('#crumb').getByText('Calendar',{exact:true}).waitFor();
      await tools.locator('summary').click(); await tools.getByLabel('Create events in').selectOption(p);
      await btn(page,'New event').click();
      await dialog.getByLabel('Title',{exact:true}).fill('Provider fixture ' + p);
      await dialog.getByLabel('Start',{exact:true}).fill('2026-12-15T13:00');
      await dialog.getByLabel('End (exclusive for all-day events)').fill('2026-12-15T14:00');
      await dialog.getByLabel('Guests').fill('test@example.test');
      await dialog.getByLabel(p === 'google' ? 'Add Google Meet' : 'Add Teams meeting').check();
      await btn(dialog,'Create event').click();
      await tools.getByLabel('Go to date').fill('2026-12-15');
      const event = page.locator('.fc-event').filter({hasText:'Provider fixture ' + p});
      await event.click(); await dialog.getByLabel('Title',{exact:true}).fill('Rescheduled ' + p);
      await btn(dialog,'Save changes').click();
      await page.locator('#nav').getByRole('button',{name:'Meetings',exact:true}).click();
      await page.locator('.meeting-entry').filter({hasText:'Rescheduled ' + p}).getByRole('link',{name:'Join'}).waitFor();
      await page.locator('.meeting-entry').filter({hasText:'Rescheduled ' + p}).locator('.meeting-entry-title').click();
      await btn(dialog,'Close').click();
      await page.locator('#nav').getByRole('button',{name:'Calendar',exact:true}).click();
      await page.locator('.fc-event').filter({hasText:'Rescheduled ' + p}).click(); await btn(dialog,'Delete event').click();
      await btn(page.locator('.workspace-dialog'),'Delete event').click();
      await dialog.waitFor({state:'hidden'});
      assert.deepEqual(writes.filter(w => w.p === p).map(w => w.method),['POST','PATCH','DELETE']);
      const create = writes.find(w => w.p === p);
      assert.equal(p === 'google' ? create.dto.conferenceData.createRequest.conferenceSolutionKey.type : create.dto.onlineMeetingProvider,
        p === 'google' ? 'hangoutsMeet' : 'teamsForBusiness');
      const patch = writes.find(w => w.p === p && w.method === 'PATCH');
      assert.deepEqual(Object.keys(patch.dto),[p === 'google' ? 'summary' : 'subject']);
      assert.equal(rows[p].size,0);
    }
    await page.locator('#nav').getByRole('button',{name:'Notes',exact:true}).click();
    const imports = page.getByRole('group',{name:'Import',exact:true});
    await btn(page,'Import').click(); await btn(imports,'OneNote pages').click();
    await btn(dialog,'Connect OneNote').click();
    await page.locator('#crumb').getByText('Notes',{exact:true}).waitFor();
    await btn(page,'Import').click(); await btn(imports,'OneNote pages').click();
    await btn(dialog,'OneNote fixture').click();
    assert.equal(await page.getByLabel('Content',{exact:true}).inputValue(),'Meeting text');
    assert.ok(await page.getByLabel('Completed',{exact:true}).isChecked());
    await btn(page,'Back to files').click();
    await btn(page,'Actions for OneNote fixture').click(); await btn(page,'Copy to OneNote').click();
    await btn(dialog,'Create OneNote page').click();
    await dialog.getByText('Page created in OneNote.').waitFor();
    await btn(dialog,'Close').click();
    await btn(page,'Workspace settings').click();
    const settings=page.locator('#settings-dialog');
    await settings.getByRole('tab',{name:'Connections'}).click();
    await btn(settings,'Disconnect Google Calendar').click();
    await btn(settings,'Connect Google Calendar').click();
    await btn(settings,'Disconnect Google Calendar').waitFor();
    assert.equal(await settings.getByRole('tab',{name:'Connections'}).getAttribute('aria-selected'),'true');
    assert.deepEqual(errors,[]);
    console.log('Google and Outlook OAuth PKCE, calendar overlay, online meetings, event create/edit/delete and conditional updates and OneNote text/checklist copying passed with simulated providers.');
  } finally { if(browser)await browser.close();server.closeAllConnections();server.close(); }
})().catch(e => {console.error(e);process.exitCode=1;});
