// Integration check for a provisioned TURN service. Sends data only between two disposable peers.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {randomUUID}=require('node:crypto');
const {chromium}=require('playwright');
(async()=>{
  const {createMeetingService,meetingNetwork}=await import('../meeting-service.mjs');
  const config=meetingNetwork();
  assert.ok(config.turnUrls.length,'Set SYNCHRONOUS_TURN_URLS and SYNCHRONOUS_TURN_SECRET for this check.');
  const service=createMeetingService(config);
  const server=createServer((req,res)=>req.url==='/'?res.end('<!doctype html><title>Relay check</title>'):service(req,res,req.url));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const peers=await Promise.all([browser.newPage(),browser.newPage()]);
    const origin='http://127.0.0.1:'+server.address().port,room=randomUUID();
    for(const [i,page] of peers.entries()){
      await page.goto(origin);
      await page.evaluate(async({room,i})=>{
        const join=await fetch('/api/meetings/'+room+'/join',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name:'Relay test '+i})});
        const {iceServers}=await join.json();
        window.peer=new RTCPeerConnection({iceServers,iceTransportPolicy:'relay'});
        window.received=new Promise(resolve=>{
          peer.ondatachannel=e=>{e.channel.onmessage=m=>{e.channel.send(m.data+' received');resolve(m.data);};};
        });
      },{room,i});
    }
    const [a,b]=peers;
    async function gather(page){await page.waitForFunction(()=>peer.iceGatheringState==='complete',null,{timeout:18000});return page.evaluate(()=>peer.localDescription.toJSON());}
    await a.evaluate(async()=>{window.channel=peer.createDataChannel('relay');await peer.setLocalDescription(await peer.createOffer());});
    const offer=await gather(a);assert.match(offer.sdp,/ typ relay/);
    await b.evaluate(async offer=>{await peer.setRemoteDescription(offer);await peer.setLocalDescription(await peer.createAnswer());},offer);
    const answer=await gather(b);assert.match(answer.sdp,/ typ relay/);await a.evaluate(d=>peer.setRemoteDescription(d),answer);
    await a.waitForFunction(()=>channel.readyState==='open',null,{timeout:18000});
    const echo=a.evaluate(()=>new Promise(resolve=>{channel.onmessage=e=>resolve(e.data);channel.send('beta relay');}));
    assert.equal(await b.evaluate(()=>received),'beta relay');assert.equal(await echo,'beta relay received');
    console.log('Two isolated browser profiles exchanged data in both directions with relay-only ICE.');
  }finally{await browser?.close();await new Promise(resolve=>server.close(resolve));}
})().catch(error=>{console.error(error);process.exitCode=1;});
