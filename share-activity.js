// Each response is authorized with the share token. The server releases the pending request on a change.
function watchShareActivity(token,update,failed) {
  const controller=new AbortController();
  let version,retry;
  async function read() {
    try {
      while(!controller.signal.aborted){
        const headers={Authorization:'Bearer '+token};
        if(version)headers['X-Activity-Version']=version;
        const response=await fetch('/shared/activity',{headers,cache:'no-store',signal:controller.signal});
        const data=await response.json();
        if(!response.ok){
          failed(data.error || 'Unable to refresh the conversation.');
          if(response.status===403 || response.status===404) return;
          break;
        }
        version=data.changed ? undefined : data.version;
        if(!data.unchanged) update(data);
      }
    } catch(error){ if(!controller.signal.aborted) failed(error.message); }
    if(!controller.signal.aborted) retry=setTimeout(read,3000);
  }
  read();
  return ()=>{controller.abort();clearTimeout(retry);};
}
