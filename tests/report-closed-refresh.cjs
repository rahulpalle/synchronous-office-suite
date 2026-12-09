// Exercise the production job and editor lifecycle with an isolated Blob store and controlled HTTPS feed.
const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {mkdtemp,rm}=require('node:fs/promises');
const {tmpdir}=require('node:os');
const {join}=require('node:path');
const {build}=require('esbuild');
const {chromium}=require('playwright');

(async()=>{
  const dir=await mkdtemp(join(tmpdir(),'closed-report-'));
  let server,browser;
  const sources={
    './collab.mjs':`
      export const session=async()=>'reportqa',meter=async()=>{};
      export const check=(ok,status,msg)=>{if(!ok)throw Object.assign(Error(msg),{status});};
      export async function body(req){const parts=[];for await(const b of req)parts.push(b);return JSON.parse(Buffer.concat(parts));}
      export const json=(res,data)=>{res.setHeader('Content-Type','application/json');res.end(JSON.stringify(data));};
      export const read=k=>global.reportFixture.store.get(k);
      export const write=(k,value,opts)=>{const prev=read(k);if(opts.ifMatch && prev.etag!==opts.ifMatch)throw Error('stale');global.reportFixture.store.set(k,{value,etag:String(Number(prev?.etag || 0)+1)});};
    `,
    '@vercel/blob':`
      export const list=async({prefix})=>({blobs:[...global.reportFixture.store.keys()].map(k=>'collab-v1/'+k).filter(k=>k.startsWith(prefix)).map(pathname=>({pathname})),hasMore:false});
      export const del=async k=>global.reportFixture.store.delete(k.slice('collab-v1/'.length));
    `,
    '@vercel/functions':'export const waitUntil=p=>p;',
    'node:dns/promises':'export const lookup=async()=>[{address:"93.184.216.34",family:4}];',
    'node:https':`
      import {Readable} from 'node:stream';import {EventEmitter} from 'node:events';
      export function get(url,options,cb){
        if(url.hostname!=='report-feed.example')throw Error('Unexpected fixture host');
        const res=Readable.from([Buffer.from(global.reportFixture.csv)]);res.statusCode=200;
        queueMicrotask(()=>cb(res));return new EventEmitter();
      }`
  };
  global.reportFixture={store:new Map(),csv:'Region,Value\nEast,5\nWest,7\nEast,8'};
  try{
    await build({entryPoints:['deploy/sheet-refresh.mjs'],outfile:join(dir,'handler.cjs'),platform:'node',format:'cjs',bundle:true,plugins:[{name:'fixture-io',setup(b){
      b.onResolve({filter:/.*/},args=>Object.hasOwn(sources,args.path)?{path:args.path,namespace:'fixture'}:undefined);
      b.onLoad({filter:/.*/,namespace:'fixture'},args=>({contents:sources[args.path],loader:'js'}));
    }}]});
    process.env.CRON_SECRET=require('node:crypto').randomUUID();
    const handler=require(join(dir,'handler.cjs')).default,{createWorkspaceHandler}=await import('../server.mjs');
    const workspace=createWorkspaceHandler({apiKey:'',models:[]});
    server=createServer((req,res)=>req.url.startsWith('/api/sheet-refresh')?handler(req,res):workspace(req,res));
    await new Promise(r=>server.listen(0,'127.0.0.1',r));
    const base='http://127.0.0.1:'+server.address().port;
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const ctx=await browser.newContext();await ctx.addInitScript(()=>{window.synchronousStaticPreview=true;});
    await ctx.route('https://report-feed.example/metrics.csv',route=>route.fulfill({contentType:'text/csv',headers:{'Access-Control-Allow-Origin':'*','Cross-Origin-Resource-Policy':'cross-origin'},body:global.reportFixture.csv}));
    let page=await ctx.newPage();page.setDefaultTimeout(12000);
    const button=name=>page.getByRole('button',{name,exact:true});
    await page.goto(base);await page.locator('#nav').getByRole('button',{name:'Charts',exact:true}).click();await button('New chart').click();await button('Choose data').click();
    await page.getByLabel('Live feed URL').fill('https://report-feed.example/metrics.csv');
    await page.getByText('Group CSV before import',{exact:true}).click();
    await page.getByLabel('Category column',{exact:true}).fill('Region');await page.getByLabel('Numeric column',{exact:true}).fill('Value');
    await button('Connect live feed').click();await page.getByRole('dialog',{name:'Data source'}).waitFor({state:'hidden'});
    await page.getByLabel('File name').fill('Closed report');await button('Automatic refresh').click();await button('Enable daily cloud refresh').click();
    await page.getByRole('dialog',{name:'Automatic refresh'}).waitFor({state:'hidden'});
    assert.equal(global.reportFixture.store.size,1);
    await page.close();assert.equal(ctx.pages().length,0);
    global.reportFixture.csv='Region,Value\n'+('East,3\nWest,4\n'.repeat(500000));
    const run=()=>ctx.request.get(base+'/api/sheet-refresh',{headers:{Authorization:'Bearer '+process.env.CRON_SECRET,'User-Agent':'vercel-cron/1.0'}});
    assert.equal((await (await run()).json()).updated,1);
    const [key]=global.reportFixture.store.keys();
    const saved=global.reportFixture.store.get(key).value;
    assert.deepEqual(saved.rows,[['Region','Sum of Value'],['East',1500000],['West',2000000]]);
    saved.scheduledDay='2000-01-01';global.reportFixture.csv='Other,Column\na,5';
    assert.equal((await (await run()).json()).failed,1);
    const failed=global.reportFixture.store.get(key).value;assert.ok(failed.error);assert.equal(failed.completedAt,saved.completedAt);assert.deepEqual(failed.rows,saved.rows);
    page=await ctx.newPage();await page.goto(base);await page.locator('#nav').getByRole('button',{name:'Charts',exact:true}).click();await button('Closed report').click();
    await page.waitForFunction(()=>activeEditor?.readFile().content.rows.some(r=>r.includes('2000000')));
    assert.match(await page.locator('.report-refresh-status').innerText(),/Latest attempt failed/);
    await button('Automatic refresh').click();await button('Stop daily cloud refresh').click();
    await page.getByRole('dialog',{name:'Automatic refresh'}).waitFor({state:'hidden'});assert.equal(global.reportFixture.store.size,0);
    console.log('PASS closed all tabs, invoked the production cron handler against a million-row changed fixture feed, reopened with fresh totals, preserved the last successful snapshot after failure, and stopped the job.');
  }finally{await browser?.close();server?.closeAllConnections();server?.close();await rm(dir,{recursive:true,force:true});delete global.reportFixture;}
})().catch(e=>{console.error(e);process.exitCode=1;});
