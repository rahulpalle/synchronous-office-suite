// Meeting-only service behind an HTTPS reverse proxy. Workspace files and the assistant are served separately.
import {createServer} from 'node:http';
import {readFile} from 'node:fs/promises';
import {createMeetingService,meetingNetwork} from './meeting-service.mjs';
const origin = new URL(process.env.SYNCHRONOUS_MEETING_ORIGIN || 'http://127.0.0.1:8081').origin;
const handle = createMeetingService({...meetingNetwork(),archiveDirectory:process.env.SYNCHRONOUS_MEETING_ARCHIVE_DIR || '.synchronous-data/meeting-archives'});
const assets = new Map([['/workspace-dialog.js','text/javascript'],['/workspace-dialog.css','text/css'],['/vendor/fonts/instrument-sans.ttf','font/ttf'],['/call.html','text/html'],['/call.css','text/css'],['/call.js','text/javascript'],['/call-recorder.js','text/javascript'],['/zip-store.js','text/javascript']]);
createServer(async (req,res) => {
  const pathname = req.url.split('?')[0];
  if (req.headers.origin && req.headers.origin !== origin) {res.writeHead(403);res.end();return;}
  if (pathname.startsWith('/api/meetings/')) return handle(req,res,pathname);
  if (req.method !== 'GET' || !assets.has(pathname)) {res.writeHead(404);res.end();return;}
  try {
    const content = await readFile(new URL('.' + pathname,import.meta.url));
    res.writeHead(200,{'Content-Type':assets.get(pathname) + '; charset=utf-8','X-Content-Type-Options':'nosniff',
      'Referrer-Policy':'no-referrer','Cache-Control':'no-store','Content-Security-Policy':"default-src 'self'; connect-src 'self'; media-src 'self' blob:; object-src 'none'; frame-ancestors 'none'; base-uri 'none'"});
    res.end(content);
  } catch {res.writeHead(500);res.end();}
}).listen(Number(process.env.SYNCHRONOUS_MEETING_PORT || 8081),'127.0.0.1',function () {
  console.log('Meeting service listening on 127.0.0.1:' + this.address().port);
});
