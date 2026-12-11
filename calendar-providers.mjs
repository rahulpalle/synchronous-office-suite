import { oneNotePages } from './onenote-pages.mjs';
import { handleConnectedApp } from './cloud-apps.mjs';
import { randomBytes, createHash } from 'node:crypto';

const catalogs = {
  google: {name:'Google Calendar',auth:'https://accounts.google.com/o/oauth2/v2/auth',token:'https://oauth2.googleapis.com/token',
    scope:'https://www.googleapis.com/auth/calendar.events',events:'https://www.googleapis.com/calendar/v3/calendars/primary/events'},
  microsoft: {name:'Outlook Calendar',auth:'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
    token:'https://login.microsoftonline.com/common/oauth2/v2.0/token',scope:'https://graph.microsoft.com/Calendars.ReadWrite',events:'https://graph.microsoft.com/v1.0/me/events'}
};
catalogs.onenote = {...catalogs.microsoft,name:'OneNote',scope:'https://graph.microsoft.com/Notes.ReadWrite'};
const connectedApps = {
  drive: ['google','Google Drive','https://www.googleapis.com/auth/drive.readonly'],
  onedrive: ['microsoft','OneDrive','https://graph.microsoft.com/Files.Read'],
  gmail: ['google','Gmail','https://www.googleapis.com/auth/gmail.modify'],
  outlook: ['microsoft','Outlook','https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send']
};
for (const [key,[provider,name,scope]] of Object.entries(connectedApps)) {
  catalogs[key] = {...catalogs[provider],name,scope};
}
const nonce = () => randomBytes(32).toString('base64url');
const utc = value => new Date(/(?:Z|[+-]\d\d:\d\d)$/.test(value) ? value : value + 'Z').toISOString();
function localEvent(provider,event) {
  const google = provider === 'google';
  const allDay = google ? Boolean(event.start?.date) : event.isAllDay;
  const stamp = side => allDay ? (event[side].date || event[side].dateTime.slice(0,10)) : utc(event[side].dateTime);
  return {id:event.id,etag:google ? event.etag : event['@odata.etag'],title:(google ? event.summary : event.subject) || 'Untitled event',
    private:['private','confidential','personal'].includes(google ? event.visibility : event.sensitivity),
    start:stamp('start'),end:stamp('end'),allDay,location:google ? event.location || '' : event.location?.displayName || '',
    availability:(google ? event.transparency === 'transparent' : event.showAs === 'free') ? 'free' : 'busy',
    guests:(event.attendees || []).map(a => google ? a.email : a.emailAddress?.address).filter(Boolean),
    join:google ? event.hangoutLink || event.conferenceData?.entryPoints?.find(entry => entry.entryPointType === 'video')?.uri : event.onlineMeeting?.joinUrl,web:google ? event.htmlLink : event.webLink,
    editable:google ? !event.locked && !!event.organizer?.self : event.isOrganizer === true };
}
function eventPayload(provider,event,creating) {
  const timing = value => event.allDay ? {date:value} : {dateTime:new Date(value).toISOString()};
  if (provider === 'google') {
    const dto = {summary:event.title.trim(),location:event.location || '',start:timing(event.start),end:timing(event.end),transparency:event.availability === 'free' ? 'transparent' : 'opaque'};
    if (creating) {
      dto.attendees = event.guests.map(email => ({email}));
      if (event.video) dto.conferenceData = {createRequest:{requestId:event.requestId,conferenceSolutionKey:{type:'hangoutsMeet'}}};
      // Google event IDs use lowercase base32hex characters. The client's stable UUID makes retries idempotent.
      dto.id = event.requestId.replaceAll('-','');
    }
    return dto;
  }
  const stamp = value => ({dateTime:event.allDay ? value + 'T00:00:00' : new Date(value).toISOString().slice(0,-1),timeZone:'UTC'});
  const dto = {subject:event.title.trim(),location:{displayName:event.location || ''},start:stamp(event.start),end:stamp(event.end),
    isAllDay:event.allDay,showAs:event.availability === 'free' ? 'free' : 'busy'};
  if (creating) {
    dto.transactionId = event.requestId;
    dto.attendees = event.guests.map(address => ({emailAddress:{address},type:'required'}));
    if (event.video) { dto.isOnlineMeeting = true; dto.onlineMeetingProvider = 'teamsForBusiness'; }
  }
  return dto;
}

export function createCalendarProviders({env = process.env, upstream = fetch, workspaceOrigin, grants,browserSession} = {}) {
  const sessions = new Map(), refreshing=new Map();
  const credentials = Object.fromEntries(Object.keys(catalogs).map(key => {
    const prefix = 'SYNCHRONOUS_' + (key === 'onenote' ? 'microsoft' : connectedApps[key]?.[0] || key).toUpperCase();
    return [key,{client_id:env[prefix + '_CLIENT_ID'],client_secret:env[prefix + '_CLIENT_SECRET']}];
  }));
  return async function handle(req,res,pathname) {
    const clock = Date.now();
    for (const [id,item] of sessions) if (item.expires < clock) sessions.delete(id);
    const cookie = req.headers.cookie?.match(/(?:^|;\s*)sync_cal=([A-Za-z0-9_-]+)/)?.[1];
    let session = sessions.get(cookie);
    if (session && session.user!==req.workspaceAccount) session=undefined;
    const json = async(status,body) => {
      await session?.persist?.();
      res.writeHead(status,{'Content-Type':'application/json','Cache-Control':'no-store'});res.end(JSON.stringify(body));
    };
    const notePath = pathname.startsWith('/api/onenote/');
    const appPath = pathname.startsWith('/api/accounts/');
    const [, , , segment, subaction] = pathname.split('/');
    const provider = notePath ? 'onenote' : segment, action = notePath ? segment : subaction;
    const listAccounts=pathname==='/api/accounts/status' && req.method==='GET';
    if (appPath ? !listAccounts && !Object.hasOwn(connectedApps,provider) : !notePath && !['google','microsoft','status'].includes(provider))
      return json(404,{error:'Unknown account.'});
    const origin = workspaceOrigin || 'http://' + req.headers.host;
    const input = new URL(req.url,origin);
    if(browserSession){
      session=await browserSession(req,res,action==='connect' && Boolean(credentials[provider]?.client_id && credentials[provider]?.client_secret));
    }else if (!session && (provider === 'status' || action === 'status' || action === 'connect')) {
      if (sessions.size > 1024) return json(429,{error:'Calendar service is busy.'});
      const id = nonce();
      session = {user:req.workspaceAccount,accounts:{},pending:{},expires:clock + 8*3600000};
      sessions.set(id,session);res.setHeader('Set-Cookie','sync_cal=' + id + '; HttpOnly; SameSite=Lax; Path=/api; Max-Age=28800'+(origin.startsWith('https:')?'; Secure':''));
    }
    const persistent=Boolean(grants && req.workspaceAccount);
    const load=key=>persistent?grants.get(req.workspaceAccount,key):session?.accounts[key];
    const store=(key,value)=>{if(persistent)grants.set(req.workspaceAccount,key,value);else session.accounts[key]=value;};
    const forget=key=>{if(persistent)grants.remove(req.workspaceAccount,key);else delete session.accounts[key];};
    const status = key => {
      const entry=load(key);
      return {configured:Boolean(credentials[key].client_id && credentials[key].client_secret),connected:Boolean(entry && (entry.expires>clock || entry.refresh))};
    };
    if (listAccounts) return json(200,Object.fromEntries(Object.keys(catalogs).map(key=>[key,status(key)])));
    if ((appPath || notePath) && action === 'status') return json(200,status(provider));
    if (provider === 'status') return json(200,Object.fromEntries(['google','microsoft'].map(key => [key,status(key)])));
    if (!Object.hasOwn(catalogs,provider))return json(404,{error:'Unknown account.'});
    const service = catalogs[provider], config = credentials[provider];
    if (action==='connect' && (!config.client_id || !config.client_secret))return json(503,{error:service.name+' credentials are not configured on this server.'});
    if (!session && (!persistent || action==='callback'))return json(401,{error:'Connect the account first.'});
    if (req.method !== 'GET' && (req.headers.origin !== origin || req.headers['x-workspace-calendar'] !== '1'))
      return json(403,{error:'Open the calendar in Synchronous.'});
    if (action === 'disconnect' && req.method === 'POST') {forget(provider);if(session)delete session.pending[provider];return json(200,{ok:true});}
    if (!config.client_id || !config.client_secret) return json(503,{error:service.name + ' credentials are not configured on this server.'});
    const redirect_uri = origin + (notePath ? '/api/onenote' : (appPath ? '/api/accounts/' : '/api/calendars/') + provider) + '/callback';
    const returnPath = appPath ? '/#account-' + provider : notePath ? '/#notes-account' : '/#calendar-connected';
    const redirect = async url => {await session?.persist?.();res.writeHead(302,{Location:url,'Cache-Control':'no-store','Referrer-Policy':'no-referrer'});res.end();};
    if (action === 'connect' && req.method === 'GET') {
      const state = nonce(), verifier = nonce();
      session.pending[provider] = {state,verifier,expires:clock + 600000,settings:input.searchParams.get('return')==='settings'};
      const target = new URL(service.auth);
      target.search = new URLSearchParams({client_id:config.client_id,response_type:'code',scope:service.scope,redirect_uri,state,
        code_challenge:createHash('sha256').update(verifier).digest('base64url'),code_challenge_method:'S256',prompt:'select_account'});
      if(persistent){
        if(service.auth===catalogs.google.auth){target.searchParams.set('access_type','offline');target.searchParams.set('prompt','consent select_account');}
        else target.searchParams.set('scope',service.scope+' offline_access');
      }
      return redirect(target.href);
    }
    try {
      if (action === 'callback' && req.method === 'GET') {
        const pending = session.pending[provider];
        if (!pending || pending.expires < clock || input.searchParams.get('state') !== pending.state) return json(400,{error:'Authorization expired. Reconnect from the workspace.'});
        delete session.pending[provider];
        if (!input.searchParams.get('code')) return redirect(pending.settings?'/#settings-connections':appPath || notePath ? returnPath : '/#calendar-auth-cancelled');
        const result = await upstream(service.token,{method:'POST',body:new URLSearchParams({...config,grant_type:'authorization_code',
          redirect_uri,code:input.searchParams.get('code'),code_verifier:pending.verifier}),signal:AbortSignal.timeout(15000)});
        const auth = await result.json();
        if (!result.ok || !auth.access_token) return json(401,{error:'Authorization failed. Check the OAuth registration and callback address.'});
        store(provider,{token:auth.access_token,refresh:persistent?auth.refresh_token:undefined,expires:clock + Number(auth.expires_in || 3600)*1000});
        return redirect(pending.settings?'/#settings-connections':returnPath);
      }
      let account=load(provider);
      if(persistent && account?.refresh && account.expires<=clock+30000){
        const key=req.workspaceAccount+'/'+provider;
        const starting=account;
        if(!refreshing.has(key)){
          const renew=(async()=>{
            const response=await upstream(service.token,{method:'POST',body:new URLSearchParams({...config,grant_type:'refresh_token',refresh_token:starting.refresh}),redirect:'error',signal:AbortSignal.timeout(15000)});
            const data=await response.json();
            // A disconnect or fresh consent wins over an already-running refresh.
            const current=load(provider);
            if(current?.refresh!==starting.refresh || current?.token!==starting.token)return;
            if(!response.ok || !data.access_token){
              if(data.error==='invalid_grant'){forget(provider);return;}
              throw Error('Account refresh unavailable.');
            }
            store(provider,{token:data.access_token,refresh:data.refresh_token || starting.refresh,expires:Date.now()+Number(data.expires_in || 3600)*1000});
          })().finally(()=>refreshing.delete(key));
          refreshing.set(key,renew);
        }
        await refreshing.get(key);account=load(provider);
      }
      if (!account || account.expires <= clock) return json(401,{error:'Reconnect your ' + service.name + ' account.'});
      if (appPath) {
        try { return await handleConnectedApp(provider,action,req,res,input,account,upstream,json); }
        catch (error) {
          if (error.status === 401 && load(provider)?.token===account.token) forget(provider);
          return json(error.status || 502,{error:error.status ? error.message : service.name + ' could not complete the request.'});
        }
      }
      if (notePath) return await oneNotePages(action,req,input,account.token,upstream,json);
      const headers = {Authorization:'Bearer ' + account.token,'Content-Type':'application/json',Prefer:'outlook.timezone="UTC"'};
      const read = (url,options={}) => upstream(url,{headers,...options,redirect:'error',signal:AbortSignal.timeout(20000)});
      const google = provider === 'google';
      if (action === 'events' && req.method === 'GET') {
        const start = new Date(input.searchParams.get('start')), end = new Date(input.searchParams.get('end'));
        if (!(end > start) || (end-start) > 370*86400000) return json(400,{error:'Choose a valid calendar range.'});
        let url = new URL(google ? service.events : 'https://graph.microsoft.com/v1.0/me/calendarView');
        url.search = new URLSearchParams(google ? {timeMin:start.toISOString(),timeMax:end.toISOString(),singleEvents:'true',maxResults:'2500'} :
          {startDateTime:start.toISOString(),endDateTime:end.toISOString(),$top:'500',$select:'id,subject,start,end,isAllDay,location,attendees,showAs,webLink,onlineMeeting,isCancelled,isOrganizer,changeKey,sensitivity'});
        const events = [];
        for (let page=0; page<50; page++) {
          const response = await read(url); if (!response.ok) return failed(response.status);
          const data = await response.json();
          events.push(...(google ? data.items : data.value).filter(event => event.status !== 'cancelled' && !event.isCancelled).map(event => localEvent(provider,event)));
          if (google && data.nextPageToken) url.searchParams.set('pageToken',data.nextPageToken);
          else if (!google && data['@odata.nextLink']) {
            const next = new URL(data['@odata.nextLink']);
            if (next.origin !== 'https://graph.microsoft.com') throw Error();
            url = next;
          } else return json(200,{events});
        }
        return json(422,{error:'Too many events. Choose a shorter calendar view.'});
      }
      if (action !== 'events' || !['POST','PATCH','DELETE'].includes(req.method)) return json(405,{error:'Unknown calendar action.'});
      const chunks=[]; let bytes=0;
      for await (const chunk of req) {bytes+=chunk.length;if(bytes>64000)return json(413,{error:'Event is too large.'});chunks.push(chunk);}
      let data; try {data = JSON.parse(Buffer.concat(chunks).toString());} catch {return json(400,{error:'Invalid event.'});}
      const creating = req.method === 'POST';
      if (!data || (!creating && (typeof data.id !== 'string' || !data.id || !data.etag))) return json(400,{error:'Reopen this event before editing.'});
      const url = new URL(service.events + (creating ? '' : '/' + encodeURIComponent(data.id)));
      if (!creating) headers['If-Match'] = data.etag;
      let body;
      if (req.method !== 'DELETE') {
        if (typeof data.title !== 'string' || !data.title.trim() || !Array.isArray(data.guests) || typeof data.allDay !== 'boolean' ||
            !(new Date(data.end)>new Date(data.start)) || (creating && !/^[a-f0-9-]{36}$/.test(data.requestId)) ||
            (data.allDay && ![data.start,data.end].every(v => /^\d{4}-\d\d-\d\d$/.test(v))))
          return json(400,{error:'Enter a title, start, and later end.'});
        const dto = eventPayload(provider,data,creating);
        if (creating) body = JSON.stringify(dto);
        else {
          // Unedited provider fields may carry room identities, other availability modes or the original time zone.
          const keys = {title:google ? 'summary' : 'subject',location:'location',availability:google ? 'transparency' : 'showAs',start:'start',end:'end'};
          if (!Array.isArray(data.changed) || data.changed.some(key => !Object.hasOwn(keys,key) && key !== 'allDay'))
            return json(400,{error:'Choose fields to update.'});
          const patch = {};
          for (const key of data.changed) {
            if (key === 'allDay') {
              patch.start = dto.start;patch.end = dto.end;
              if (!google) patch.isAllDay = dto.isAllDay;
            } else patch[keys[key]] = dto[keys[key]];
          }
          if (!Object.keys(patch).length) return json(200,{ok:true});
          body = JSON.stringify(patch);
        }
      }
      if (google) {url.searchParams.set('sendUpdates','all');if (creating && data.video) url.searchParams.set('conferenceDataVersion','1');}
      const result = await read(url,{method:req.method,body}); if (!result.ok) return failed(result.status);
      return json(200,{ok:true});
      function failed(status) {
        if (status === 401 && load(provider)?.token===account.token) forget(provider);
        const errors = {401:'Reconnect your calendar account.',403:'Your calendar account does not allow this action.',
          404:'The event was removed. Refresh the calendar.',409:'This event may already exist. Refresh the calendar.',412:'The event changed. Refresh it before editing.',429:'Calendar rate limit reached. Try again shortly.'};
        return json(errors[status] ? status : 502,{error:errors[status] || 'Your calendar provider could not complete this request.'});
      }
    } catch {return json(502,{error:'The calendar provider could not be reached.'});}
  };
}
