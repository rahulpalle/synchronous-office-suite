const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium} = require('playwright');

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined,
      args:['--use-fake-device-for-media-stream','--use-fake-ui-for-media-stream']});
    const page=await browser.newPage({viewport:{width:1440,height:900}});
    await page.goto(process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port);
    await page.evaluate(()=>{
      const deck=create('Slide','Recording check',[
        ['First','','','',{background:'ee1111'}],['Last','','','',{background:'1111ee'}]
      ]);
      save([...files,deck]);navigate('Slides');
    });
    await page.getByRole('button',{name:'Recording check',exact:true}).click();
    const frame=page.frameLocator('.office-frame');
    await frame.locator('#commands[aria-busy="false"]').waitFor({timeout:90000});
    await frame.getByRole('tab',{name:'Slide Show',exact:true}).click();
    const button=name=>frame.getByRole('button',{name,exact:true});
    const playback=await browser.newPage();
    for(const narration of [false,true]){
      if(narration) await button('Record slide show').click();
      else {
        await button('Present with notes').click();
        await button('Record slides').click();
      }
      if(narration) await frame.getByLabel('Include microphone narration').check();
      await button('Start recording').click();
      await button('Stop recording').waitFor();
      // MediaRecorder needs actual elapsed presentation time to encode multiple frames.
      await page.waitForTimeout(800);
      await button('Next slide').click();
      await frame.locator('#show-number').getByText('2 / 2').waitFor();
      await frame.locator('#slide-image').evaluate(image=>image.decode());
      await button('Laser pointer').click();
      const image=frame.locator('#slide-image');
      await image.click();
      await frame.locator('#laser-dot').waitFor();
      assert.equal(await frame.locator('#show-number').innerText(),'2 / 2');
      await page.waitForTimeout(700);
      await image.press('l');
      assert.equal(await frame.locator('#laser-dot').isHidden(),true);
      await page.waitForTimeout(800);
      const [file]=await Promise.all([page.waitForEvent('download'),button(narration?'End show':'Stop recording').click()]);
      if(!narration)await button('End show').click();
      const chunks=[];
      for await(const chunk of await file.createReadStream())chunks.push(chunk);
      const bytes=Buffer.concat(chunks);
      assert.ok(bytes.length>1000);
      assert.match(file.suggestedFilename(), /\.webm$/);
      assert.equal(bytes.includes(Buffer.from('A_OPUS')),narration);
      const colors=await playback.evaluate(async encoded=>{
        const blob=new Blob([Uint8Array.from(atob(encoded),c=>c.charCodeAt(0))],{type:'video/webm'});
        const video=document.createElement('video');
        video.muted=true;
        const url=URL.createObjectURL(blob);video.src=url;
        const canvas=document.createElement('canvas');canvas.width=canvas.height=1;
        const ctx=canvas.getContext('2d',{willReadFrequently:true});
        const colors=new Set();
        const done=new Promise((resolve,reject)=>{
          video.onended=resolve;video.onerror=()=>reject(Error('Cannot decode recorded video'));
        });
        await video.play();
        const timer=setInterval(()=>{
          if(video.readyState<2)return;
          ctx.drawImage(video,video.videoWidth/2,video.videoHeight/2,1,1,0,0,1,1);
          const [r,g,b]=ctx.getImageData(0,0,1,1).data;
          if(r-b>80 && g<35)colors.add('red');
          if(r-b>80 && g>=35 && b>=45)colors.add('laser');
          if(b-r>80)colors.add('blue');
        },40);
        try {await done;return [...colors];}
        finally {clearInterval(timer);URL.revokeObjectURL(url);}
      },bytes.toString('base64'));
      assert.deepEqual(colors.sort(),['blue','laser','red']);
    }
    console.log('Decoded both slides from silent and narrated video downloads. Verified the narration audio track and both recording stop paths.');
  } finally {await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
