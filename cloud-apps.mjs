import { randomUUID } from 'node:crypto';

const drive = 'https://www.googleapis.com/drive/v3/files';
const gmail = 'https://gmail.googleapis.com/gmail/v1/users/me';
const graph = 'https://graph.microsoft.com/v1.0/me';
const formats = {
  document: ['docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
  spreadsheet: ['xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
  presentation: ['pptx','application/vnd.openxmlformats-officedocument.presentationml.presentation'],
  drawing: ['svg','image/svg+xml']
};
const importable = new Set(['doc','docx','odt','rtf','xlsx','xls','ods','pptx','ppt','odp','odg','svg','vsd','vdx','vsdx','csv']);
const fileLimit = 32 * 1024 * 1024;
const graphSelect = 'id,name,webUrl,file,folder,size,lastModifiedDateTime';
const driveFields = 'id,name,mimeType,modifiedTime,size,webViewLink,capabilities(canDownload)';
const messageFields = 'id,subject,from,toRecipients,receivedDateTime,isRead,bodyPreview,webLink,isDraft,hasAttachments';
const mailboxFolders = {inbox:['INBOX','inbox'],sent:['SENT','sentitems'],drafts:['DRAFT','drafts'],trash:['TRASH','deleteditems']};

function fail(status,message) { throw Object.assign(new Error(message),{status}); }
function idPart(value) {
  if (typeof value !== 'string' || !value || value.length > 1024 || /[\x00-\x20/\\]/.test(value) || /^\.{1,2}$/.test(value)) fail(400,'Choose an item from the list.');
  return encodeURIComponent(value);
}
function checked(response) {
  if (!response.ok) {
    const message = {401:'Reconnect the account.',403:'The provider denied permission for this item.',404:'The item is no longer available.',429:'The provider rate limit was reached.'};
    fail(message[response.status] ? response.status : 502,message[response.status] || 'The provider could not complete the operation.');
  }
  return response;
}
async function bounded(body,max) {
  let bytes = 0;
  const chunks = [];
  for await (const chunk of body) {
    bytes += chunk.length;
    if (bytes > max) fail(413,'This item exceeds the size limit.');
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}
function cloudFile(raw,google) {
  const folder = google ? raw.mimeType === 'application/vnd.google-apps.folder' : !!raw.folder;
  const format = google && raw.mimeType?.startsWith('application/vnd.google-apps.') ? formats[raw.mimeType.slice('application/vnd.google-apps.'.length)] : null;
  const ext = format?.[0] || /\.([a-z\d]+)$/i.exec(raw.name)?.[1]?.toLowerCase();
  return {id:raw.id,name:raw.name,folder,ext:!folder && (format || !raw.mimeType?.startsWith('application/vnd.google-apps.')) && importable.has(ext) && raw.capabilities?.canDownload !== false ? ext : null,
    web:google ? raw.webViewLink : raw.webUrl,updated:google ? raw.modifiedTime : raw.lastModifiedDateTime};
}
function formatMessage(raw,google) {
  if (!google) return {id:raw.id,subject:raw.subject || '(No subject)',from:raw.from?.emailAddress?.address || '',to:(raw.toRecipients || []).map(r=>r.emailAddress?.address).join(', '),
    date:raw.receivedDateTime,unread:raw.isRead === false,preview:raw.bodyPreview || '',body:raw.body?.content,html:raw.body?.contentType?.toLowerCase()==='html',web:raw.webLink};
  const headers = raw.payload?.headers || [];
  const header = key => headers.find(h=>h.name.toLowerCase()===key)?.value || '';
  const parts = [],attachments=[];
  function collect(part,location='0') {
    if(!part) return;
    if(part.filename) {
      if(part.body?.attachmentId || typeof part.body?.data==='string') attachments.push({name:part.filename,size:part.body.size || 0,id:part.body.attachmentId || null,part:part.body.attachmentId?null:location});
      return;
    }
    if (['text/plain','text/html'].includes(part.mimeType) && part.body?.data) parts.push(part);
    (part.parts || []).forEach((child,i)=>collect(child,location+'.'+i));
  }
  collect(raw.payload);
  const plain = parts.filter(part=>part.mimeType==='text/plain');
  const selected = plain.length ? plain : parts.filter(part=>part.mimeType==='text/html');
  return {id:raw.id,subject:header('subject') || '(No subject)',from:header('from'),to:header('to'),date:raw.internalDate ? new Date(Number(raw.internalDate)).toISOString() : header('date'),
    unread:raw.labelIds?.includes('UNREAD'),preview:raw.snippet || '',body:selected.map(part=>Buffer.from(part.body.data,'base64url').toString('utf8')).join('\n'),
    html:!plain.length && selected.length>0,attachments};
}
function googleMime(data,reply) {
  const lines = ['MIME-Version: 1.0','To: ' + data.to.join(', ')];
  if (reply) {
    const header = name => (reply.payload?.headers || []).find(h=>h.name.toLowerCase()===name)?.value || '';
    const messageId = header('message-id');
    if (/^<[^<>\s]+>$/.test(messageId)) {
      const references = header('references').match(/<[^<>\s]+>/g) || [];
      lines.push('In-Reply-To: '+messageId,'References: '+[...references.slice(-8),messageId].join(' '));
    }
  }
  // Fold UTF-8 subjects on character boundaries so each encoded word fits RFC 2047.
  const words = []; let word = '';
  for (const char of data.subject) {
    if (Buffer.byteLength(word+char) > 42) {words.push(word);word='';}
    word+=char;
  }
  if (word) words.push(word);
  lines.push('Subject: '+words.map(s=>'=?UTF-8?B?'+Buffer.from(s).toString('base64')+'?=').join('\r\n '));
  const wrap=value=>(value.match(/.{1,76}/g) || []).join('\r\n');
  const attachments=data.attachments || [];
  const boundary='Synchronous_'+randomUUID();
  if(attachments.length) lines.push('Content-Type: multipart/mixed; boundary="'+boundary+'"','','--'+boundary);
  lines.push('Content-Type: text/plain; charset=UTF-8','Content-Transfer-Encoding: base64','',wrap(Buffer.from(data.body).toString('base64')));
  for(const file of attachments) {
    const fallback=file.name.replace(/[^a-zA-Z0-9._ -]/g,'_');
    const filename=encodeURIComponent(file.name).replace(/['()*]/g,c=>'%'+c.charCodeAt(0).toString(16));
    lines.push('--'+boundary,'Content-Type: application/octet-stream','Content-Transfer-Encoding: base64',
      'Content-Disposition: attachment; filename="'+fallback+'";'," filename*=UTF-8''"+filename,'',wrap(file.base64));
  }
  if(attachments.length) lines.push('--'+boundary+'--','');
  return Buffer.from(lines.join('\r\n')).toString('base64url');
}

export async function handleConnectedApp(provider,action,req,res,input,account,upstream,json) {
  const google = provider === 'drive' || provider === 'gmail';
  const storage = provider === 'drive' || provider === 'onedrive';
  const params = input.searchParams;
  const send = (url,method='GET',dto,extra={}) => upstream(url,{method,headers:{Authorization:'Bearer '+account.token,...(dto ? {'Content-Type':'application/json'} : {}),...extra},
    body:dto ? JSON.stringify(dto) : undefined,redirect:'manual',signal:AbortSignal.timeout(25000)});
  const read = async (url,method,dto,extra) => {
    const result = checked(await send(url,method,dto,extra));
    return [202,204].includes(result.status) ? {} : JSON.parse((await bounded(result.body,16*1024*1024)).toString());
  };
  if (action === 'list' && req.method === 'GET') {
    const parent = params.get('parent') || 'root', term = (params.get('q')||'').trim().slice(0,160), folder = params.get('folder') || 'inbox';
    const category = JSON.stringify([parent,term,folder]);
    const cursor = params.get('cursor');
    let url;
    if (cursor) {
      const page = account.pages?.get(cursor);
      if (!page || page.category!==category) fail(400,'Refresh the list to continue.');
      url = new URL(page.url);
    } else if (storage && google) {
      idPart(parent);
      const quote = v=>v.replaceAll('\\','\\\\').replaceAll("'","\\'");
      url = new URL(drive);
      url.search = new URLSearchParams({q:'trashed = false and '+(term ? "name contains '"+quote(term)+"'" : "'"+quote(parent)+"' in parents"),
        fields:'nextPageToken,files('+driveFields+')',orderBy:'folder,name_natural',pageSize:'50',supportsAllDrives:'true',includeItemsFromAllDrives:'true'});
    } else if (storage) {
      const path = parent==='root' ? 'root' : 'items/'+idPart(parent);
      url = new URL(graph+'/drive/'+(term ? "root/search(q='"+encodeURIComponent(term.replaceAll("'","''")).replaceAll("'","%27")+"')" : path+'/children'));
      url.searchParams.set('$select',graphSelect);url.searchParams.set('$top','50');
    } else {
      if (!Object.hasOwn(mailboxFolders,folder)) fail(400,'Choose a mailbox folder.');
      if (google) {
        url = new URL(gmail+(folder==='drafts' ? '/drafts' : '/messages'));
        url.searchParams.set('maxResults','15');
        if (folder!=='drafts') url.searchParams.set('labelIds',mailboxFolders[folder][0]);
        if (folder==='trash') url.searchParams.set('includeSpamTrash','true');
        if (term) url.searchParams.set('q',term);
      } else {
        url = new URL(graph+'/mailFolders/'+mailboxFolders[folder][1]+'/messages');
        url.searchParams.set('$select',messageFields);url.searchParams.set('$top','25');
        if (term) url.searchParams.set('$search','"'+term.replace(/["\\]/g,' ')+'"');
        else url.searchParams.set('$orderby','receivedDateTime desc');
      }
    }
    const data = await read(url);
    let items;
    if (storage) items = (google ? data.files : data.value).map(f=>cloudFile(f,google));
    else if (!google) items = data.value.map(m=>({...formatMessage(m,false),draftId:m.isDraft ? m.id : null}));
    else {
      const drafts = folder==='drafts', refs = (drafts ? data.drafts : data.messages) || [];
      items = await Promise.all(refs.map(async ref=>{
        const id = drafts ? ref.message.id : ref.id;
        const endpoint = new URL(gmail+'/messages/'+idPart(id));
        endpoint.searchParams.set('format','metadata');
        for (const h of ['From','To','Subject','Date']) endpoint.searchParams.append('metadataHeaders',h);
        try { return {...formatMessage(await read(endpoint),true),draftId:drafts ? ref.id : null}; }
        catch(error) {if(error.status===404)return null;throw error;}
      }));
      items = items.filter(Boolean);
    }
    let next;
    if (google && data.nextPageToken) {url.searchParams.set('pageToken',data.nextPageToken);next=url.href;}
    if (!google && data['@odata.nextLink']) {
      const candidate = new URL(data['@odata.nextLink']);
      if (candidate.origin!=='https://graph.microsoft.com') fail(502,'Unexpected provider page.');
      next=candidate.href;
    }
    let nextCursor;
    if (next) {
      account.pages ??= new Map();
      if (account.pages.size>=128) account.pages.delete(account.pages.keys().next().value);
      nextCursor=randomUUID();account.pages.set(nextCursor,{category,url:next});
    }
    return json(200,{items,next:nextCursor});
  }
  if (storage && action === 'content' && req.method === 'GET') {
    const id = idPart(params.get('id'));
    const base = google ? drive+'/'+id : graph+'/drive/items/'+id;
    const raw = await read(base + (google ? '?supportsAllDrives=true&fields='+encodeURIComponent(driveFields) : '?$select='+graphSelect));
    const item = cloudFile(raw,google);
    if (!item.ext) fail(415,'Open this file in its original application.');
    if (Number(raw.size)>fileLimit) fail(413,'Choose a file up to 32 MB.');
    const native = google && raw.mimeType?.startsWith('application/vnd.google-apps.');
    const endpoint = google ? native ? base+'/export?mimeType='+encodeURIComponent(formats[raw.mimeType.split('.').at(-1)][1]) : base+'?alt=media&supportsAllDrives=true' : base+'/content';
    let result = await send(endpoint);
    if (!google && [301,302,303,307,308].includes(result.status)) {
      const target = new URL(result.headers.get('location'));
      if (target.protocol!=='https:' || target.username || target.password) fail(502,'Invalid download address.');
      // Graph returns a signed, temporary URL. Never forward the user's access token to it.
      result=await upstream(target,{redirect:'error',signal:AbortSignal.timeout(25000)});
    }
    checked(result);
    const bytes = await bounded(result.body,fileLimit);
    res.writeHead(200,{'Content-Type':'application/octet-stream','Cache-Control':'no-store','X-Workspace-Extension':item.ext,'X-Content-Type-Options':'nosniff'});
    res.end(bytes);return;
  }
  if (storage) fail(405,'Unknown cloud file action.');
  if (action==='message' && req.method==='GET') {
    const id = idPart(params.get('id'));
    const data = await read(google ? gmail+'/messages/'+id+'?format=full' : graph+'/messages/'+id+'?$select='+messageFields+',body', 'GET',undefined,google ? {} : {Prefer:'outlook.body-content-type="text"'});
    const message=formatMessage(data,google);
    if(!google && data.hasAttachments) {
      let next=graph+'/messages/'+id+'/attachments?$select=id,name,size&$top=100';
      message.attachments=[];
      for(let page=0;next && page<5;page++) {
        const result=await read(next);
        for(const part of result.value || []) if(part['@odata.type']==='#microsoft.graph.fileAttachment') message.attachments.push({id:part.id,name:part.name,size:part.size});
        next=result['@odata.nextLink'];
        if(next && new URL(next).origin!=='https://graph.microsoft.com') fail(502,'Unexpected provider page.');
        if(result['@odata.nextLink'] && !(result.value || []).length) break;
      }
    }
    return json(200,message);
  }
  if (action==='attachment' && req.method==='GET') {
    const message=idPart(params.get('message'));let content;
    const part=params.get('part');
    if(google && part) {
      if(!/^0(?:\.\d{1,4}){0,32}$/.test(part)) fail(400,'Invalid attachment path.');
      const data=await read(gmail+'/messages/'+message+'?format=full');
      let target=data.payload;for(const index of part.split('.').slice(1)) target=target?.parts?.[Number(index)];
      if(!target?.filename || typeof target.body?.data!=='string') fail(404,'Attachment unavailable.');
      content=Buffer.from(target.body.data,'base64url');
    } else {
      const id=idPart(params.get('id'));
      if(google) {
        const item=await read(gmail+'/messages/'+message+'/attachments/'+id);
        if(typeof item.data!=='string')fail(502,'The provider returned an incomplete attachment.');
        content=Buffer.from(item.data,'base64url');
      } else content=await bounded(checked(await send(graph+'/messages/'+message+'/attachments/'+id+'/$value')).body,10*1024*1024);
    }
    if(content.length>10*1024*1024) fail(413,'Download attachments up to 10 MiB here.');
    res.writeHead(200,{'Content-Type':'application/octet-stream','Cache-Control':'no-store','X-Content-Type-Options':'nosniff','Content-Disposition':'attachment'});
    res.end(content);return;
  }
  if (req.method!=='POST') fail(405,'Unknown mailbox action.');
  let data;
  const bytes = await bounded(req,action==='draft'? 3*1024*1024 : 256*1024);
  try {data=JSON.parse(bytes);} catch {fail(400,'Invalid mailbox request.');}
  if (!data || typeof data!=='object') fail(400,'Invalid mailbox request.');
  if (action==='mark') {
    const id=idPart(data.id);
    if (typeof data.unread!=='boolean') fail(400,'Choose a read state.');
    await read(google ? gmail+'/messages/'+id+'/modify' : graph+'/messages/'+id,google ? 'POST' : 'PATCH',google ?
      (data.unread ? {addLabelIds:['UNREAD']} : {removeLabelIds:['UNREAD']}) : {isRead:!data.unread});
    return json(200,{ok:true});
  }
  if (action==='draft') {
    if (!Array.isArray(data.to) || data.to.length>100 || data.to.some(s=>typeof s!=='string' || !/^[^\s,;<>@]+@[^\s,;<>@]+\.[^\s,;<>@]+$/.test(s)) ||
        typeof data.body!=='string' || typeof data.subject!=='string' || /[\r\n]/.test(data.subject) || data.subject.length>998) fail(400,'Enter valid recipients and a single-line subject.');
    const attachments=data.attachments ?? [];
    if(!Array.isArray(attachments) || attachments.length>8) fail(400,'Choose up to eight attachments.');
    let size=0;
    for(const file of attachments) {
      if(!file || typeof file.name!=='string' || !file.name.trim() || file.name.length>200 || /[\x00-\x1f\x7f/\\]/.test(file.name) ||
        typeof file.base64!=='string' || !/^[A-Za-z0-9+/]*={0,2}$/.test(file.base64) || file.base64.length%4!==0) fail(400,'Invalid attachment.');
      size+=Buffer.from(file.base64,'base64').length;
    }
    if(size>2*1024*1024)fail(413,'Attach up to 2 MiB in total.');
    const replyId = data.replyTo ? idPart(data.replyTo) : null;
    const original = replyId && google ? await read(gmail+'/messages/'+replyId+'?format=metadata') : null;
    const dto = google ? {message:{raw:googleMime(data,original),...(original ? {threadId:original.threadId} : {})}} : {subject:data.subject,body:{contentType:'Text',content:data.body},toRecipients:data.to.map(address=>({emailAddress:{address}}))};
    const endpoint = google ? gmail+'/drafts' : replyId ? graph+'/messages/'+replyId+'/createReply' : graph+'/messages';
    const result = await read(endpoint,'POST',replyId && !google ? {message:dto} : dto);
    if(!google && attachments.length) {
      try {
        for(const file of attachments) await read(graph+'/messages/'+idPart(result.id)+'/attachments','POST',{
          '@odata.type':'#microsoft.graph.fileAttachment',name:file.name,contentType:'application/octet-stream',contentBytes:file.base64
        });
      } catch {fail(502,'Outlook created the draft, but an attachment could not be added. Open the draft in Outlook to finish it.');}
    }
    return json(200,{id:result.id});
  }
  if (action==='send') {
    const id=idPart(data.id);
    await read(google ? gmail+'/drafts/send' : graph+'/messages/'+id+'/send','POST',google ? {id:data.id} : undefined);
    return json(200,{ok:true});
  }
  fail(405,'Unknown mailbox action.');
}
