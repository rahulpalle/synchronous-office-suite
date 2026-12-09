const assert = require('node:assert/strict');
const {randomUUID} = require('node:crypto');
const {readFile,mkdtemp,rm} = require('node:fs/promises');
const {createServer} = require('node:http');
const {tmpdir} = require('node:os');
const {join:joinPath} = require('node:path');
const {chromium} = require('playwright');

async function main() {
  const {createWorkspaceHandler} = await import('../server.mjs');
  const directory=await mkdtemp(joinPath(tmpdir(),'synchronous-meeting-archives-'));
  const server = createServer(createWorkspaceHandler({apiKey:'',models:[],meetingArchiveDirectory:directory}));
  await new Promise(resolve => server.listen(0,'127.0.0.1',resolve));
  const origin = 'http://127.0.0.1:' + server.address().port;
  const room=randomUUID();
  const url = origin + '/call.html#' + room;
  let browser;
  try {
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined,args:[
      '--use-fake-device-for-media-stream','--use-fake-ui-for-media-stream'
    ]});
    async function join(name, width=1100, address=url) {
      const page=await browser.newPage({viewport:{width,height:800},permissions:['microphone','camera']});
      page.setDefaultTimeout(6000);
      await page.addInitScript(()=>{
        window.SpeechRecognition=class {
          start(){window.testSpeech=this;}
          abort(){window.testSpeech=null;}
        };
      });
      await page.goto(address);
      await page.getByLabel('Your name').fill(name);
      await button(page,address.includes('~')?'Start meeting':'Join now').click();
      await button(page,'Meeting chat').waitFor();
      return page;
    }
    const button=(page,name)=>page.getByRole('button',{name,exact:true});
    const api=origin+'/api/meetings/'+room;
    const post=(action,data)=>fetch(api+'/'+action,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)});
    assert.equal((await post('join',{name:'Guest'})).status,404,'An unknown invite must not start a separate room.');
    const workspace=await browser.newPage();
    await workspace.goto(origin);
    await button(workspace,'Meetings').click();
    await button(workspace,'Schedule meeting').click();
    const schedule=workspace.locator('#file-action-dialog');
    await schedule.getByLabel('Title',{exact:true}).fill('Archive pilot');
    await schedule.getByLabel('Start',{exact:true}).fill('2099-06-01T09:30');
    await schedule.getByLabel('Video meeting URL',{exact:true}).fill(url);
    await schedule.getByRole('button',{name:'Save',exact:true}).click();
    await schedule.waitFor({state:'hidden'});
    const organizer=await workspace.locator('.meeting-entry').filter({hasText:'Archive pilot'}).getByRole('link',{name:'Start as host',exact:true}).getAttribute('href');
    assert.match(organizer,/~[a-f0-9-]{36}$/);
    assert.equal((await post('join',{name:'Guest'})).status,403,'Only the organizer can start a reserved room.');
    const host=await join('Host',1100,organizer);
    const hostTile=host.locator('#tiles #preview');
    await hostTile.getByRole('img',{name:'Microphone off'}).waitFor();
    await hostTile.getByRole('img',{name:'Camera off'}).waitFor();
    assert.equal(await hostTile.locator('.badge').textContent(),'Host (you)');
    await button(host,'Assets').click();
    await host.getByLabel('Meeting document').setInputFiles({
      name:'Agenda.txt',mimeType:'text/plain',buffer:Buffer.from('Review the launch plan.')
    });
    await button(host,'Upload document').click();
    await button(host,'Download Agenda.txt').waitFor();
    const assetId=await host.evaluate(()=>assets.keys().next().value);
    const privateUrl=url.replace('/call.html#','/api/meetings/')+'/assets/'+assetId;
    assert.equal((await host.request.get(privateUrl)).status(),403);
    await button(host,'Meeting chat').click();
    await host.getByLabel('Message',{exact:true}).fill('Bring the figures.');
    await button(host,'Send').click();
    await host.getByText('Bring the figures.',{exact:true}).waitFor();

    const guest=await join('Guest',390);
    for(const participant of [host,guest]){
      await button(participant,'Microphone').click();
      await button(participant,'Camera').click();
    }
    for(const participant of [host,guest]){
      await participant.waitForFunction(async()=>{
        const video=document.querySelector('#tiles .tile:not(#preview) video');
        if(!video?.videoWidth || video.paused || !video.srcObject?.getAudioTracks().some(track=>track.readyState==='live' && !track.muted))return false;
        for(const {pc} of peers.values()){
          const stats=await pc.getStats();
          if([...stats.values()].some(report=>report.type==='inbound-rtp' && report.kind==='audio' && report.packetsReceived>0))return true;
        }
        return false;
      },null,{timeout:20000});
      console.log('Remote audio and video arrived in '+(participant===host?'the host':'the guest')+' browser.');
    }
    for(const participant of [host,guest]){
      await button(participant,'Microphone').click();
      await button(participant,'Camera').click();
    }
    const pin=guest.getByRole('button',{name:/^Pin .* in your view$/});
    await pin.click();
    await guest.locator('#preview').waitFor({state:'hidden'});
    assert.ok(await host.locator('#preview').isVisible());
    await pin.click();
    await guest.locator('#preview').waitFor();
    await button(guest,'Assets').click();
    const pendingAsset=guest.waitForEvent('download');
    await button(guest,'Download Agenda.txt').click();
    const asset=await pendingAsset;
    assert.equal(asset.suggestedFilename(),'Agenda.txt');
    assert.equal(await readFile(await asset.path(),'utf8'),'Review the launch plan.');
    const remoteTile=guest.locator('#tiles .tile:not(#preview)');
    await button(host,'Raise hand').click();
    await remoteTile.getByRole('img',{name:'Hand raised'}).waitFor();
    await button(host,'Raise hand').click();
    await remoteTile.getByRole('img',{name:'Hand raised'}).waitFor({state:'hidden'});
    await button(guest,'Meeting chat').click();
    await guest.getByText('Bring the figures.',{exact:true}).waitFor();
    await button(host,'Close meeting sidebar').click();
    await guest.getByLabel('Message',{exact:true}).fill('Ready.');
    await button(guest,'Send').click();
    await host.locator('#chat-button[data-unread]').waitFor();
    await button(host,'Meeting chat').click();
    await host.getByText('Ready.',{exact:true}).waitFor();

    await button(host,'Meeting notes').click();
    await button(guest,'Meeting notes').click();
    const notes=page=>page.getByLabel('Shared meeting notes');
    await notes(guest).fill('Guest draft');
    await notes(host).fill('Decision: ship Friday.');
    await button(host,'Save notes').click();
    await guest.getByText('View the latest saved notes',{exact:true}).waitFor();
    assert.equal(await notes(guest).inputValue(),'Guest draft');
    await guest.getByText('View the latest saved notes',{exact:true}).click();
    await button(guest,'Replace my draft with latest notes').click();
    assert.equal(await notes(guest).inputValue(),'Decision: ship Friday.');

    await button(host,'Transcript and captions').click();
    await button(guest,'Transcript and captions').click();
    assert.equal(await button(guest,'Enable transcription').count(),0);
    await button(host,'Enable transcription').click();
    await guest.getByText('Transcription enabled',{exact:true}).waitFor();
    assert.ok(await button(guest,'Share my captions').isDisabled());
    await button(guest,'Microphone').click();
    await button(guest,'Share my captions').click();
    await guest.evaluate(()=>{
      const result=[{transcript:'Friday is confirmed.'}];
      result.isFinal=true;
      window.testSpeech.onresult({resultIndex:0,results:[result]});
    });
    await host.locator('#transcript-lines li').filter({hasText:'Friday is confirmed.'}).waitFor();
    await host.locator('#live-caption').filter({hasText:'Guest: Friday is confirmed.'}).waitFor();
    await host.getByLabel('Show live captions').uncheck();
    assert.ok(await host.locator('#live-caption').isHidden());
    await button(guest,'Microphone').click();
    await guest.waitForFunction(()=>window.testSpeech===null);
    await button(guest,'Microphone').click();
    await button(guest,'Share my captions').click();
    await button(host,'Stop transcription').click();
    await guest.waitForFunction(()=>window.testSpeech===null);

    const archiveDownload=host.waitForEvent('download');
    await button(host,'Download meeting archive').click();
    const archiveBytes=await readFile(await (await archiveDownload).path());
    assert.equal(archiveBytes.subarray(0,2).toString(),'PK');
    await button(host,'Participants').click();
    await button(host,'End meeting for everyone').click();
    await button(host,'End meeting').click();
    await button(guest,'Join now').waitFor();
    for(const [label,content] of [['chat','Ready.'],['transcript','Friday is confirmed.'],['notes','Decision: ship Friday.']]){
      const pending=guest.waitForEvent('download');
      await button(guest,'Download '+label).click();
      assert.ok((await readFile(await (await pending).path(),'utf8')).includes(content));
    }
    await workspace.locator('.meeting-launch-trigger').click();
    const instant=workspace.waitForEvent('popup');
    await button(workspace,'Start meeting').click();
    const call=await instant;
    await call.waitForURL(url=>url.pathname==='/call.html');
    await button(call,'Start meeting').waitFor();
    await call.close();
    await workspace.locator('.meeting-entry-title').filter({hasText:'Archive pilot'}).click();
    const picker=workspace.waitForEvent('filechooser');
    await button(workspace,'Import meeting archive').click();
    await (await picker).setFiles({name:'meeting.zip',mimeType:'application/zip',buffer:archiveBytes});
    await button(workspace,'Download meeting archive').waitFor();
    assert.equal(await workspace.getByLabel('Content',{exact:true}).inputValue(),'Decision: ship Friday.');
    const retained=await workspace.evaluate(async()=>{
      const note=files.find(item=>item.meetingArchiveKey);
      const stored=await readOfficeArchive(await readOfficeRevision(note.meetingArchiveKey));
      const {manifest}=await inspectArchive(await makeWorkspaceBackup());
      return {
        asset:await (await stored.read('assets/1-Agenda.txt',1000)).text(),
        transcript:await (await stored.read('transcript.txt',1000)).text(),
        backedUp:manifest.blobs.some(item=>item.key===note.meetingArchiveKey)
      };
    });
    assert.equal(retained.asset,'Review the launch plan.');
    assert.match(retained.transcript,/Friday is confirmed\./);
    assert.ok(retained.backedUp);
    const replacement=await join('New host',1100,organizer);
    assert.equal(replacement.url(),url);
    await button(replacement,'Assets').click();
    assert.equal(await replacement.locator('#asset-list li').count(),0);
    await button(replacement,'Meeting chat').click();
    assert.equal(await replacement.locator('#messages li').count(),0);
    await button(replacement,'Meeting notes').click();
    await replacement.getByLabel('Shared meeting notes').fill('Saved automatically.');
    await button(replacement,'Assets').click();
    await replacement.getByLabel('Meeting document').setInputFiles({
      name:'Followup.txt',mimeType:'text/plain',buffer:Buffer.from('One more item.')
    });
    await button(replacement,'Upload document').click();
    await button(replacement,'Download Followup.txt').waitFor();
    const minutes=await workspace.evaluate(async()=>{
      const doc=create('Doc','Minutes','Inline Word preview');
      return Array.from(new Uint8Array(await nativeExport.Doc[3](doc).arrayBuffer()));
    });
    await replacement.getByLabel('Meeting document').setInputFiles({
      name:'Minutes.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(minutes)
    });
    await button(replacement,'Upload document').click();
    await button(replacement,'Download Minutes.docx').waitFor();
    await button(replacement,'Transcript and captions').click();
    await button(replacement,'Enable transcription').click();
    await button(replacement,'Microphone').click();
    await button(replacement,'Share my captions').click();
    await replacement.evaluate(()=>{
      const result=[{transcript:'Saved transcript line.'}];result.isFinal=true;
      window.testSpeech.onresult({resultIndex:0,results:[result]});
    });
    await replacement.locator('#transcript-lines').getByText('Saved transcript line.').waitFor();
    await button(replacement,'Record meeting').click();
    await replacement.waitForFunction(()=>recording?.state==='recording');
    await replacement.evaluate(()=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>reject(Error('Recorder produced no media frames')),5000);
      recording.addEventListener('dataavailable',()=>{clearTimeout(timer);resolve();},{once:true});
      recording.requestData();
    }));
    await button(replacement,'Participants').click();
    await button(replacement,'End meeting for everyone').click();
    await button(replacement,'End meeting').click();
    await replacement.getByText(/Materials were saved|Materials saved/i).waitFor({timeout:20000});
    await button(workspace,'Back to files').click();
    await workspace.locator('.meeting-entry-title').filter({hasText:'Archive pilot'}).click();
    await schedule.locator('.meeting-archives details summary').first().click();
    await workspace.getByText('Saved automatically.',{exact:true}).waitFor();
    await workspace.getByText(/Saved transcript line/).waitFor();
    await button(workspace,'Followup.txt').click();
    await workspace.getByText('One more item.',{exact:true}).waitFor();
    await button(workspace,'Play recording 1').click();
    const player=workspace.locator('video[aria-label="Recording 1"]');
    await player.waitFor();
    await player.evaluate(async video=>{
      await video.play();
      if(!video.videoWidth)throw Error('The recording has no playable video.');
    });
    const recordingDownload=workspace.waitForEvent('download');
    await button(workspace,'Download recording 1').click();
    assert.ok((await readFile(await (await recordingDownload).path())).length>0);
    await button(workspace,'Minutes.docx').click();
    const preview=workspace.locator('iframe[title="Minutes.docx preview"]');
    await preview.waitFor({timeout:90000});
    assert.equal(await preview.evaluate(async frame=>(await (await fetch(frame.src)).blob()).slice(0,5).text()),'%PDF-');
    await button(workspace,'Followup.txt').click();
    await workspace.getByText('One more item.',{exact:true}).waitFor();
    assert.equal(await preview.count(),0);
    assert.equal(await player.count(),1);
    const archivePath=url.replace('/call.html#','/api/meetings/')+'/archive';
    assert.equal((await guest.request.get(archivePath)).status(),404);
    console.log('Meeting assets, tile indicators, chat, notes, captions, host ending and exports passed.');
  } finally {
    await browser?.close();
    server.closeAllConnections();
    await new Promise(resolve=>server.close(resolve));
    await rm(directory,{recursive:true,force:true});
  }
}

main().catch(error=>{console.error(error);process.exitCode=1;});
