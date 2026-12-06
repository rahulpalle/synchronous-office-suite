// Capture only meeting tiles and WebRTC audio tracks. Mixing track sources keeps later joiners audible.
async function captureMeeting(tiles,audioTracks,onStop) {
  const canvas = document.createElement('canvas');
  canvas.width = 1280; canvas.height = 720;
  const ctx = canvas.getContext('2d');
  // The recording mix needs a clock even when the device has no available speaker.
  const ac = new AudioContext({sinkId:{type:'none'}});
  let stream,timer,recorder;
  const sources = new Map();
  function cleanup() {
    clearInterval(timer);
    for (const source of sources.values()) source.disconnect();
    stream?.getTracks().forEach(track => track.stop());
    ac.close().catch(() => {});
  }
  try {
    await ac.resume();
    const destination = ac.createMediaStreamDestination();
    function paint() {
      const cells = tiles(), columns = Math.ceil(Math.sqrt(cells.length)), rows = Math.ceil(cells.length/columns);
      ctx.fillStyle = '#171a1e';ctx.fillRect(0,0,canvas.width,canvas.height);
      const width = canvas.width / columns, height = canvas.height / rows;
      cells.forEach((tile,index) => {
        const x = width*(index%columns), y = height*Math.floor(index/columns);
        const video = tile.querySelector('video');
        if (video.classList.contains('on') && video.readyState >= 2 && video.videoWidth) {
          const scale = Math.min(width/video.videoWidth,height/video.videoHeight);
          const w = video.videoWidth*scale, h = video.videoHeight*scale;
          ctx.drawImage(video,x+(width-w)/2,y+(height-h)/2,w,h);
        }
        ctx.font='20px sans-serif'; const caption=tile.querySelector('.badge').textContent;
        ctx.fillStyle='#111b';ctx.fillRect(x+8,y+height-36,Math.min(width-16,ctx.measureText(caption).width+14),28);
        ctx.fillStyle='white';ctx.fillText(caption,x+14,y+height-15,width-24);
      });
      const tracks = audioTracks().filter(track => track.readyState === 'live');
      for (const track of tracks) {
        if (sources.has(track)) continue;
        const source = ac.createMediaStreamSource(new MediaStream([track]));source.connect(destination);sources.set(track,source);
      }
      for (const [track,source] of sources) if (!tracks.includes(track)) {source.disconnect();sources.delete(track);}
      stream?.getVideoTracks()[0]?.requestFrame?.();
    }
    stream = canvas.captureStream(10);
    paint(); timer = setInterval(paint,100);
    stream.addTrack(destination.stream.getAudioTracks()[0]);
    const mime = ['video/webm;codecs=vp8,opus','video/webm','video/mp4'].find(type => MediaRecorder.isTypeSupported(type));
    recorder = new MediaRecorder(stream,mime ? {mimeType:mime} : undefined);
    const chunks = [];
    recorder.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
    recorder.onstop = () => {
      cleanup();
      const blob=chunks.length?new Blob(chunks,{type:recorder.mimeType}):null;
      if (blob) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a'); a.href=url; a.download='Meeting ' + new Date().toISOString().replace(/[:.]/g,'-') +
          (recorder.mimeType.includes('mp4') ? '.mp4' : '.webm');a.textContent = 'Download recording'; document.getElementById('downloads').append(a);
      }
      onStop(blob);
    };
    recorder.start(1000);paint();
    return recorder;
  } catch(error) {cleanup();throw error;}
}
