const {chromium} = require('playwright');
const {createServer} = require('node:http');
const assert = require('node:assert/strict');
const {mkdtemp,rm} = require('node:fs/promises');
const {tmpdir} = require('node:os');
const {join} = require('node:path');
(async () => {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const directory=await mkdtemp(join(tmpdir(),'synchronous-instant-meeting-'));
  const server = createServer(createWorkspaceHandler({meetingArchiveDirectory:directory}));
  await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
  const url = 'http://127.0.0.1:' + server.address().port;
  let browser;
  try {
    browser = await chromium.launch({executablePath:process.env.CHROME_PATH || undefined,
      args:['--use-fake-device-for-media-stream','--use-fake-ui-for-media-stream']});
    const context = await browser.newContext({permissions:['microphone','camera']});
    const page = await context.newPage(); const errors = [];
    const watch = page => page.on('pageerror',err => errors.push(err.message));
    watch(page); await page.goto(url);
    const nav = name => page.locator('#nav').getByRole('button',{name,exact:true}).click();
    const btn = (parent,name) => parent.getByRole('button',{name,exact:true});
    await nav('Meetings'); await page.locator('.meeting-launch-trigger').click(); await btn(page,'Create invite link').click();
    const invite = await page.getByLabel('Meeting link',{exact:true}).inputValue();
    const organizer=await page.locator('.meeting-invite').getByRole('link',{name:'Start as host',exact:true}).getAttribute('href');
    assert.ok(organizer.startsWith(invite+'~'));
    const alice = await context.newPage();
    const bobContext = await browser.newContext({permissions:['microphone','camera']});
    const bob = await bobContext.newPage();
    for (const [person,name] of [[alice,'Alice'],[bob,'Bob']]) {
      watch(person); await person.goto(name==='Alice'?organizer:invite); await person.getByLabel('Your name').fill(name);
      if(name==='Alice')await person.getByLabel('Meeting access').selectOption('private');
      await btn(person,'Camera').click(); await btn(person,'Microphone').click(); await btn(person,name==='Alice'?'Start meeting':'Join now').click();
      if (name==='Bob') {
        await person.getByText('Waiting for the host to admit you…').waitFor();
        assert.equal(await person.locator('#stage').isVisible(),false);
        await btn(alice,'Admit Bob').click();
      }
      await person.locator('#tiles #preview').waitFor();
    }
    await btn(alice,'Participants').click();
    for (const person of [alice,bob]) {
      await person.locator('#tiles .tile[data-connection=connected]').waitFor();
      await person.waitForFunction(() => {
        const video = document.querySelector('#tiles .tile:not(#preview) video');
        return video?.videoWidth > 0 && video.srcObject?.getAudioTracks().some(t => t.readyState === 'live');
      }, null, {timeout:12000}).catch(async error => {
        for (const client of [alice,bob]) console.error(await client.evaluate(async () => ({
          video:[...document.querySelectorAll('video')].map(v => [v.videoWidth,v.paused,v.readyState,v.srcObject?.getTracks().map(t => [t.kind,t.muted])]),
          connections:await Promise.all([...peers.values()].map(async p => ({signals:p.pc.signalingState,
            directions:p.pc.getTransceivers().map(t => [t.mid,t.currentDirection,!!t.sender.track,t.receiver.track.kind]),
            rtp:[...(await p.pc.getStats()).values()].filter(s => ['inbound-rtp','outbound-rtp'].includes(s.type)).map(s => [s.type,s.kind,s.bytesReceived || s.bytesSent])}))),
          status:document.querySelector('#status').textContent})));
        throw error;
      });
    }
    // Exercise real sender replacement with synthetic screen frames, without capturing the desktop.
    await alice.evaluate(() => {
      navigator.mediaDevices.getDisplayMedia = async () => {
        const canvas = document.createElement('canvas'); canvas.width = 320; canvas.height = 180;
        const ctx = canvas.getContext('2d'); ctx.fillStyle = '#16a65a'; ctx.fillRect(0,0,320,180);
        const stream = canvas.captureStream(10);
        const timer = setInterval(() => ctx.fillRect(0,0,320,180),100);
        stream.getVideoTracks()[0].addEventListener('ended',() => clearInterval(timer),{once:true});
        return stream;
      };
    });
    const cameraAspect=await alice.locator('#local-video').evaluate(v=>v.videoWidth/v.videoHeight);
    const remoteAspect=ratio=>bob.waitForFunction(expected=>{
      const video=document.querySelector('.tile:not(#preview) video');
      return video?.readyState>=2 && Math.abs(video.videoWidth/video.videoHeight-expected)<.04;
    },ratio);
    await btn(alice,'Share screen').click();
    await remoteAspect(320/180);
    await bob.locator('.tile:not(#preview) .badge').getByText(/Presenting/).waitFor();
    await btn(alice,'Share screen').click();
    await bob.locator('.tile:not(#preview) .badge').getByText(/Presenting/).waitFor({state:'hidden'});
    await remoteAspect(cameraAspect);
    await btn(alice,'Raise hand').click(); await btn(bob,'Participants').click();
    await bob.locator('#people li').filter({hasText:'Alice · Hand raised'}).waitFor();
    await btn(bob,'Meeting chat').click(); await bob.getByLabel('Message',{exact:true}).fill('Can you see my slide?');
    await btn(bob,'Send').click(); await btn(alice,'Meeting chat').click();
    const message=alice.locator('#messages li').filter({hasText:'Can you see my slide?'});
    await message.getByText('Bob',{exact:true}).waitFor();
    await btn(alice,'Lock meeting').click();
    await alice.waitForFunction(() => document.querySelector('#lock').getAttribute('aria-pressed') === 'true');
    const late = await context.newPage(); await late.goto(invite); await late.getByLabel('Your name').fill('Late arrival');
    await btn(late,'Join now').click(); await late.getByRole('status').getByText('The host has locked this meeting.').waitFor(); await late.close();
    await btn(alice,'Record meeting').click(); await bob.locator('#record-indicator').waitFor();
    await alice.waitForFunction(() => recording?.state === 'recording');
    await bob.getByLabel('Message',{exact:true}).fill('Recording indicator is visible');
    await btn(bob,'Send').click();
    await alice.locator('#messages').getByText(/Recording indicator is visible/).waitFor();
    await alice.evaluate(() => new Promise((resolve,reject) => {
      const timer = setTimeout(() => reject(Error('Recorder produced no media frames')),12000);
      recording.addEventListener('dataavailable',function sample(e) {
        if (e.data.size) {clearTimeout(timer);recording.removeEventListener('dataavailable',sample);resolve();}
      });
    }));
    await btn(alice,'Record meeting').click();
    const recordingFile = alice.waitForEvent('download'); await alice.getByRole('link',{name:'Download recording'}).click();
    const captured = await recordingFile;const chunks=[];
    for await (const chunk of await captured.createReadStream()) chunks.push(chunk);
    const binary = Buffer.concat(chunks);assert.ok(binary.length > 500);
    assert.equal(binary.readUInt32BE(0),0x1a45dfa3);
    const dimensions = await alice.locator('#downloads a').evaluate(link => new Promise((resolve,reject) => {
      const player = document.createElement('video');
      player.onloadedmetadata = () => resolve([player.videoWidth,player.videoHeight]);
      player.onerror = () => reject(Error('Could not play the captured recording'));player.src = link.href;
    }));
    assert.deepEqual(dimensions,[1280,720]);
    await bob.locator('#record-indicator').waitFor({state:'hidden'});
    await btn(bob,'Camera').click();
    await alice.waitForFunction(() => !document.querySelector('.tile:not(#preview) video').classList.contains('on'));
    await btn(alice,'Participants').click();
    await btn(alice,'Remove Bob').click();
    await alice.locator('.workspace-dialog').getByRole('button',{name:'Remove',exact:true}).click();
    await bob.locator('#lobby').waitFor(); await alice.waitForFunction(() => document.querySelectorAll('#tiles .tile').length === 1);
    await btn(alice,'Leave meeting').click();
    assert.equal(await alice.locator('#local-video').evaluate(v => v.srcObject?.getTracks().length || 0),0);
    await page.locator('.meeting-entry-title').filter({hasText:'Instant meeting'}).click();
    await page.locator('.meeting-archives details summary').first().click();
    await page.locator('.meeting-archives pre').filter({hasText:'Recording indicator is visible'}).waitFor();
    await page.locator('#file-action-dialog').getByRole('button',{name:'Close',exact:true}).click();

    await nav('Notes'); await btn(page,'New note').click();
    const editor = page.locator('#editor');
    await page.getByLabel('File name').fill('Launch tasks');
    await editor.getByLabel('Content',{exact:true}).fill('Pilot feedback');
    await btn(editor,'Checklist item').click();
    await editor.getByLabel('List item',{exact:true}).fill('Review fixtures');
    await btn(editor,'Checklist item').click();
    await editor.getByLabel('List item',{exact:true}).last().fill('Prepare report');
    await btn(editor,'Move item up').last().click();
    await editor.getByLabel('Labels (comma separated)').fill('Pilot, QA');
    await editor.getByLabel('Note color').selectOption('Sage');
    await btn(editor,'Link workspace file').click();const noteDialog=page.locator('#file-action-dialog');
    await btn(noteDialog,'Workflow map').click();
    await editor.locator('.note-sketch summary').click();await editor.getByLabel('Ink color').fill('#42aa90');
    const sketch=editor.locator('.drawing-canvas');await sketch.scrollIntoViewIfNeeded();
    const rect=await sketch.boundingBox();await page.mouse.move(rect.x+30,rect.y+30);await page.mouse.down();
    await page.mouse.move(rect.x+80,rect.y+50,{steps:7});await page.mouse.up();
    assert.equal(await sketch.locator('polyline').getAttribute('stroke'),'#42aa90');
    await btn(editor,'Save').click(); await btn(page,'Back to files').click();
    await page.getByLabel('Search notes').fill('fixtures');
    const card = page.locator('.note-card').filter({hasText:'Launch tasks'});
    await btn(card,'Pin note').click(); await card.getByLabel('Review fixtures').check();
    await btn(card,'Archive note').click(); await btn(page,'Archive').click();
    await card.getByRole('checkbox',{checked:true}).waitFor();
    await page.reload(); await nav('Notes'); await btn(page,'Archive').click();
    await card.getByRole('checkbox',{checked:true}).waitFor();
    await btn(page,'Filter files').click();
    await page.getByLabel('Filter notes by label').selectOption('QA');
    await page.keyboard.press('Escape');
    await btn(card,'Unarchive note').click(); await btn(page,'Archive').click();
    await btn(card,'Launch tasks').click(); assert.ok(await editor.getByLabel('Completed').last().isChecked());
    assert.deepEqual(await editor.getByLabel('List item',{exact:true}).evaluateAll(inputs=>inputs.map(el=>el.value)),['Prepare report','Review fixtures']);

    await btn(editor,'Open Workflow map').waitFor();
    assert.equal(await editor.locator('.note-sketch polyline').getAttribute('stroke'),'#42aa90');
    await btn(page,'Back to files').click();
    await btn(card,'Actions for Launch tasks').click();await btn(page,'Calendar reminder').click();
    await noteDialog.getByLabel('Start',{exact:true}).fill('2027-08-05T10:00');
    await noteDialog.getByLabel('End (exclusive for all-day events)').fill('2027-08-05T11:00');
    await btn(noteDialog,'Save').click();
    await btn(page,'Search workspace').click();await page.getByRole('searchbox',{name:'Search workspace'}).fill('Launch tasks');
    await page.getByRole('dialog',{name:'Search workspace'}).getByRole('button',{name:'Launch tasks Calendar event'}).click();
    await btn(noteDialog,'Open linked note').click();await btn(editor,'Open Workflow map').waitFor();
    await btn(page,'Back to files').click();await nav('Notes');
    const imports = page.getByRole('group',{name:'Import',exact:true});
    await btn(page,'Import').click();
    const choose = page.waitForEvent('filechooser');await btn(imports,'Google Keep JSON').click();
    await (await choose).setFiles({name:'keep.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({
      title:'Keep checklist',textContent:'From Keep',listContent:[{text:'Test checked state',isChecked:true}],labels:[{name:'QA'}],isPinned:true}))});
    await btn(page,'Keep checklist').click();assert.equal(await editor.getByLabel('List item',{exact:true}).inputValue(),'Test checked state');
    assert.ok(await editor.getByLabel('Completed',{exact:true}).isChecked());
    assert.deepEqual(errors,[]);
    console.log('Two browsers passed two-way WebRTC media, screen-track switching, chat, raised hands, room lock, host removal and playable recording. Notes passed Keep import, checklists, pinning, archive, labels and reload.');
  } finally { if (browser) await browser.close();server.closeAllConnections();server.close();await rm(directory,{recursive:true,force:true}); }
})().catch(err => {console.error(err);process.exitCode = 1;});
