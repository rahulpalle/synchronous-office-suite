const endpoint = 'https://graph.microsoft.com/v1.0/me/onenote/pages';
const escape = value => String(value).replace(/[&<>"']/g,ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
export async function oneNotePages(action,request,input,token,upstream,json) {
  const headers = {Authorization:'Bearer ' + token};
  if (action === 'pages' && request.method === 'GET') {
    const url = new URL(endpoint);
    url.searchParams.set('$select','id,title,lastModifiedDateTime,links');
    url.searchParams.set('$orderby','lastModifiedDateTime desc'); url.searchParams.set('$top','50');
    const skip = Number(input.searchParams.get('skip') || 0);
    if (!Number.isSafeInteger(skip) || skip < 0) return json(400,{error:'Invalid page offset.'});
    url.searchParams.set('$skip',String(skip));
    const response = await upstream(url,{headers,redirect:'error',signal:AbortSignal.timeout(20000)});
    if (!response.ok) return json(response.status === 401 ? 401 : 502,{error:'Could not list OneNote pages. Check your account connection.'});
    const body = await response.json();
    return json(200,{pages:body.value.map(page => ({id:page.id,title:page.title || 'Untitled',web:page.links?.oneNoteWebUrl?.href})),
      more:!!body['@odata.nextLink']});
  }
  if (action === 'content' && request.method === 'GET') {
    const id = input.searchParams.get('id'); if (!id) return json(400,{error:'Choose a OneNote page.'});
    const response = await upstream(endpoint + '/' + encodeURIComponent(id) + '/content',{headers,redirect:'error',signal:AbortSignal.timeout(20000)});
    if (!response.ok) return json(502,{error:'Could not read this OneNote page.'});
    const html = await response.text();
    if (html.length > 2000000) return json(413,{error:'This page is too large to import.'});
    return json(200,{html});
  }
  if (action !== 'pages' || request.method !== 'POST') return json(405,{error:'Unknown OneNote action.'});
  const chunks=[]; let size=0;
  for await (const chunk of request) {size+=chunk.length;if(size>256000)return json(413,{error:'This note is too large.'});chunks.push(chunk);}
  let note; try {note=JSON.parse(Buffer.concat(chunks).toString());} catch {return json(400,{error:'Invalid note.'});}
  if (typeof note?.name !== 'string' || !note.name.trim() || typeof note.content !== 'string' || !Array.isArray(note.items) ||
      note.items.some(item => typeof item?.text !== 'string')) return json(400,{error:'Choose a valid note.'});
  const html = '<!doctype html><html><head><title>' + escape(note.name) + '</title></head><body>' +
    note.content.split('\n').map(line => '<p>' + escape(line) + '</p>').join('') +
    note.items.map(item => '<p data-tag="' + (item.done ? 'to-do:completed' : 'to-do') + '">' + escape(item.text) + '</p>').join('') + '</body></html>';
  const response = await upstream(endpoint,{method:'POST',headers:{...headers,'Content-Type':'text/html'},body:html,redirect:'error',signal:AbortSignal.timeout(20000)});
  if (!response.ok) return json(502,{error:'OneNote could not create this page. Check whether it appears in your notebook before retrying.'});
  const page = await response.json(); return json(201,{web:page.links?.oneNoteWebUrl?.href});
}
