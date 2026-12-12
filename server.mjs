import {createScoutHandler} from './scout-server.mjs';
import { createShareService } from './share-service.mjs';
import { createCalendarProviders } from './calendar-providers.mjs';
import { createMeetingService, meetingNetwork } from './meeting-service.mjs';
import { createServer, request as requestHttp } from 'node:http';
import { request as requestHttps } from 'node:https';
import { readFile, stat } from 'node:fs/promises';
import { createReadStream } from 'node:fs';
import { pipeline } from 'node:stream/promises';
import { pathToFileURL } from 'node:url';
import {createReportSources} from './report-data-sources.mjs';

const assets = new Set([
  'shared-edit-merge.js','file-access.js','scout-board.js','scout-finance.js','scout-file-edit.js','financial-planning.js',
  'messages.js', 'public-collab.js', 'whiteboards.js', 'office-connections.js', 'query-data.js', 'vendor/query/worker.js', 'slide-media.js', 'vendor/mail/postal-mime-4.2.1.js', 'vendor/mail/LICENSE.txt',
  'slide-templates.js', 'brand-kits.js', 'office/fonts.js',
  'vendor/briq-tab.svg', 'workspace-icons.js', 'office/runtime/workspace-icons.zip', 'office/vendor/images_sifr_dark.zip', 'office/vendor/SIFR-LICENSE.txt',
  'account-storage.js', 'assistant-actions.js', 'workspace-settings.js', 'office-package.js', 'vendor/math/load-renderer.js', 'vendor/math/tex-svg-3.2.2.js', 'vendor/math/LICENSE', 'vendor/plugin-icons.js', 'vendor/plugin-directory.js', 'vendor/plugin-directory-icons.js', 'vendor/PLUGIN-ICONS.txt', 'vendor/fonts/inter.woff2', 'vendor/fonts/inter.ttf', 'vendor/fonts/Inter-OFL.txt', 'vendor/fonts/instrument-sans.ttf', 'vendor/fonts/OFL.txt', 'vendor/calendar/fullcalendar-6.1.19.js', 'vendor/calendar/ical-2.2.1.js',
  'workspace-dialog.js', 'workspace-dialog.css', 'zip-store.js', 'call.html', 'call-recorder.js', 'call.js', 'call.css', 'index.html', 'privacy.html', 'terms.html', 'legal.css', 'style.css', 'csv.js', 'workspace.js', 'notes.js', 'meetings.js', 'forms.js', 'office-editors.js',
  'chart-visual-options.js', 'chart-data.js', 'charts.js', 'charts.css', 'vendor/charts/echarts-6.0.0.min.js', 'vendor/charts/xlsx-0.20.3.min.js',
  'chats.js', 'share-activity.js', 'recovery.js', 'projects.js', 'sharing.js', 'form-questions.js', 'office-export.js', 'document-merge.js', 'office-opening.js', 'native-office.js', 'office/frame.html', 'office/frame.js', 'office/player.js', 'office/animation-program.js', 'office/ribbon.js', 'office/validation.js', 'office/choice-dialog.js', 'office/choice-controls.js', 'office/editor-navigation.js', 'office/frame.css', 'office/runtime/ribbon.json', 'office/transfer.html', 'office/transfer.js', 'office/thread.js', 'office/editor-theme.js', 'office/vendor/zeta.js', 'plugins.js', 'connected-calendars.js', 'cloud-workspace.js', 'calendar.js', 'assistant.js', 'workspace-navigation.js', 'workspace-search.js', 'library-previews.js', 'app.js'
]);
const types = { svg:'image/svg+xml', zip:'application/zip', ttf:'font/ttf', woff2:'font/woff2', txt:'text/plain; charset=utf-8', json: 'application/json', html: 'text/html; charset=utf-8', css: 'text/css; charset=utf-8', js: 'text/javascript; charset=utf-8' };
export function createWorkspaceHandler({
  workspaceOrigin,
  meetingOrigin=workspaceOrigin ? null : process.env.SYNCHRONOUS_MEETING_ORIGIN,
  meetingProxySecret=process.env.SYNCHRONOUS_MEETING_PROXY_SECRET,
  apiKey = process.env.OPENAI_API_KEY,
  anthropicKey = process.env.ANTHROPIC_API_KEY,
  models = (process.env.SYNCHRONOUS_MODELS ?? '').split(',').map(value => value.trim()).filter(Boolean),
  calendarOptions, assistantGrants,
  shareService = createShareService(),
  queryModel = fetch, assistantUsage, reportSourceConfig=process.env.SYNCHRONOUS_REPORT_SOURCES,
  reportSources=createReportSources(reportSourceConfig), scheduledReportSource,
  meetingNetworkConfig=meetingNetwork(),
  meetingArchiveDirectory=process.env.SYNCHRONOUS_MEETING_ARCHIVE_DIR || '.synchronous-data/meeting-archives'
} = {}) {
  const assistant=createScoutHandler({apiKey,anthropicKey,models,assistantGrants,queryModel,assistantUsage,
    secure:workspaceOrigin?.startsWith('https:')});
  const calendars = createCalendarProviders({...calendarOptions,workspaceOrigin});
  const meetings = createMeetingService({...meetingNetworkConfig,archiveDirectory:meetingArchiveDirectory});
  const remoteMeetings=meetingOrigin ? new URL(meetingOrigin) : null;
  if(remoteMeetings && (remoteMeetings.origin!==meetingOrigin ||
    !(remoteMeetings.protocol==='https:' || remoteMeetings.protocol==='http:' && ['127.0.0.1','localhost'].includes(remoteMeetings.hostname)) ||
    !meetingProxySecret || meetingProxySecret.length<32)){
    throw Error('Configure a meeting service origin and a meeting proxy secret of at least 32 characters.');
  }
  return async function handle(request, response) {
    const reply = (status, value) => {
      response.writeHead(status, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
      response.end(JSON.stringify(value));
    };
    const host = request.headers.host ?? '';
    if (workspaceOrigin ? (host !== new URL(workspaceOrigin).host || request.headers.origin && request.headers.origin !== workspaceOrigin) : (!/^(?:127\.0\.0\.1|localhost)(?::\d+)?$/i.test(host) ||
        (request.headers.origin && request.headers.origin !== 'http://' + host))) {
      return reply(403, { error: 'Open Synchronous from its local server.' });
    }
    const pathname = (request.url ?? '/').split('?')[0];
    if(pathname==='/api/report-sources' || pathname.startsWith('/api/report-sources/'))return reportSources.handle(request,pathname,reply,scheduledReportSource);
    if (pathname.startsWith('/shared/') || pathname.startsWith('/api/shares/')) return shareService(request,response,pathname);
    if ((pathname.startsWith('/api/calendars/') || pathname.startsWith('/api/onenote/') || pathname.startsWith('/api/accounts/'))) return calendars(request,response,pathname);
    if (pathname === '/api/meeting-settings' && request.method === 'GET') {
      return reply(200,{origin:remoteMeetings?.origin || null});
    }
    if (pathname.startsWith('/api/meetings/')) {
      if(remoteMeetings && /^\/api\/meetings\/[a-f0-9-]{36}\/(reserve$|archive(?:\/|$))/i.test(pathname)){
        const address=new URL(remoteMeetings.origin+pathname);
        if(address.pathname!==pathname)return reply(400,{error:'Invalid meeting request.'});
        const connect=remoteMeetings.protocol==='https:'?requestHttps:requestHttp;
        const headers={'X-Synchronous-Meeting-Proxy':meetingProxySecret};
        for(const name of ['content-type','content-length','x-meeting-archive','range']){
          if(request.headers[name])headers[name]=request.headers[name];
        }
        const remote=connect(address,{method:request.method,headers,timeout:15000},upstream=>{
          for(const name of ['content-type','content-length','content-disposition','content-range','accept-ranges','cache-control','x-content-type-options']){
            if(upstream.headers[name])response.setHeader(name,upstream.headers[name]);
          }
          response.writeHead(upstream.statusCode);
          pipeline(upstream,response).catch(()=>response.destroy());
        });
        remote.on('timeout',()=>remote.destroy());
        remote.on('error',()=>{
          if(response.headersSent)response.destroy();
          else reply(502,{error:'Could not reach the meeting server. Try again.'});
        });
        response.once('close',()=>remote.destroy());
        request.pipe(remote);
        return;
      }
      return meetings(request,response,pathname);
    }
    if(pathname==='/api/assistant' || pathname.startsWith('/api/assistant/'))
      return assistant(request,response,pathname,reply);
    if (pathname === '/office/transfer.html') {
      response.setHeader('Cross-Origin-Opener-Policy', 'unsafe-none');
      response.setHeader('Content-Security-Policy', "default-src 'self'; frame-ancestors 'none'; object-src 'none'; base-uri 'none'");
    } else response.setHeader('Cross-Origin-Opener-Policy', 'same-origin');
    response.setHeader('Cross-Origin-Embedder-Policy', 'require-corp');
    if (/^\/office\/runtime\/soffice\.(?:dark\.wasm|wasm|data|js|data\.js\.metadata)$/.test(pathname) &&
        ['GET', 'HEAD'].includes(request.method)) {
      const path = new URL('.' + pathname, import.meta.url);
      try {
        const { size } = await stat(path);
        const extension = pathname.split('.').at(-1);
        const mime = { wasm: 'application/wasm', data: 'application/octet-stream', js: types.js, metadata: 'application/json' };
        response.writeHead(200, {
          'Content-Type': mime[extension], 'Content-Length': size,
          'Cache-Control': 'private, max-age=86400',
          ...(['wasm', 'data'].includes(extension) ? { 'Content-Encoding': 'br' } : {})
        });
        if (request.method === 'HEAD') response.end();
        else await pipeline(createReadStream(path), response);
      } catch {
        if (!response.headersSent) return reply(404, { error: 'Install the office engine with node office/install.mjs.' });
      }
      return;
    }
    const asset = pathname === '/' ? 'index.html' : pathname.slice(1);
    if (request.method !== 'GET' || !assets.has(asset)) return reply(404, { error: 'Page not found.' });
    try {
      const content = await readFile(new URL(asset, import.meta.url));
      response.writeHead(200, { 'Content-Type': types[asset.split('.').at(-1)], 'Cache-Control': asset === 'office/vendor/images_sifr_dark.zip' ? 'private, max-age=86400' : 'no-store', 'X-Content-Type-Options': 'nosniff' });
      response.end(content);
    } catch {
      reply(500, { error: 'The page could not be loaded.' });
    }
  };
}

export function publicShareHandler(origin, shareService) {
  return (req,res) => {
    const path = (req.url || '/').split('?')[0];
    if (!path.startsWith('/shared/') || (req.headers.origin && req.headers.origin !== origin)) {
      res.writeHead(404); res.end(); return;
    }
    return shareService(req,res,path,true);
  };
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) {
  const port = Number(process.env.SYNCHRONOUS_PORT ?? 8080);
  const origin = process.env.SYNCHRONOUS_SHARE_ORIGIN;
  if (origin && (new URL(origin).origin !== origin || new URL(origin).protocol !== 'https:')) throw Error('Set SYNCHRONOUS_SHARE_ORIGIN to an HTTPS origin.');
  const shareService = createShareService({origin});
  if (origin) {
    createServer(publicShareHandler(origin,shareService)).listen(Number(process.env.SYNCHRONOUS_SHARE_PORT || 8082),'127.0.0.1');
  }
  createServer(createWorkspaceHandler({shareService})).listen(port, '127.0.0.1', () => {
    console.log('Synchronous: http://127.0.0.1:' + port);
  });
}
