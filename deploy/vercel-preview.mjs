import {cp,mkdir,mkdtemp,readdir,readFile,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {dirname,join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {build} from 'esbuild';
import {createHash} from 'node:crypto';

const root=fileURLToPath(new URL('../',import.meta.url));
const directory=process.argv.includes('--vercel-build') ? root : await mkdtemp(join(tmpdir(),'synchronous-preview-'));
const output=join(directory,'.vercel','output');
const files=join(output,'static');
await mkdir(files,{recursive:true});
await build({entryPoints:[join(root,'deploy/upload-client.mjs')],outfile:join(files,'upload-client.js'),format:'esm',platform:'browser',bundle:true,minify:true});
const fn=join(output,'functions','api','collab.func');
await mkdir(fn,{recursive:true});
await build({entryPoints:[join(root,'deploy','collab.mjs')],outfile:join(fn,'handler.cjs'),platform:'node',target:'node22',format:'cjs',bundle:true});
await writeFile(join(fn,'index.cjs'),"module.exports=require('./handler.cjs').default;\n");
await writeFile(join(fn,'.vc-config.json'),JSON.stringify({runtime:'nodejs22.x',handler:'index.cjs',launcherType:'Nodejs',shouldAddHelpers:true,maxDuration:60}));

const refresh=join(output,'functions','api','sheet-refresh.func');
await mkdir(refresh,{recursive:true});
for(const [source,target] of [['sheet-refresh.mjs','handler.cjs'],['sheet-query-worker.cjs','query-worker.cjs']]){
  await build({entryPoints:[join(root,'deploy',source)],outfile:join(refresh,target),platform:'node',target:'node22',format:'cjs',bundle:true});
}
await writeFile(join(refresh,'index.cjs'),"module.exports=require('./handler.cjs').default;\n");
await writeFile(join(refresh,'.vc-config.json'),JSON.stringify({runtime:'nodejs22.x',handler:'index.cjs',launcherType:'Nodejs',shouldAddHelpers:true,maxDuration:120}));
const html=await readFile(join(root,'index.html'),'utf8');
const assets=new Set([...html.matchAll(/(?:src|href)="([\w/.-]+\.(?:js|css))"/g)].map(match=>match[1]));
for(const asset of assets){
  if(asset.startsWith('/') || asset.split('/').includes('..'))throw Error('Invalid preview asset path.');
  if(asset.startsWith('vendor/'))continue;
  const dest=join(files,asset);
  await mkdir(dirname(dest),{recursive:true});
  await cp(join(root,asset),dest);
}
await cp(join(root,'vendor'),join(files,'vendor'),{recursive:true});
await build({entryPoints:[join(root,'deploy/query-browser.cjs')],outfile:join(files,'vendor/query/worker.js'),platform:'browser',bundle:true,minify:true});
// Package the browser editors without publishing build scripts or the unused upstream WASM.
const office=join(root,'office');
const officeFiles=(await readdir(office)).filter(name=>/\.(?:js|html|css)$/.test(name));
officeFiles.push('vendor','runtime/workspace-icons.zip','runtime/ribbon.json','runtime/soffice.js','runtime/soffice.data',
  'runtime/soffice.data.js.metadata','runtime/soffice.dark.wasm');
await mkdir(join(files,'office','runtime'),{recursive:true});
for(const name of officeFiles)await cp(join(office,name),join(files,'office',name),{recursive:true});
// The runtime loads itself again as a dedicated pthread worker. A conditional
// response without the embedder policy can prevent that worker starting in WebKit.
const runtime=await readFile(join(office,'runtime','soffice.js'));
const runtimeHash=createHash('sha256').update(runtime).digest('hex').slice(0,16);
const runtimeName='soffice.'+runtimeHash+'.js';
await writeFile(join(files,'office','runtime',runtimeName),runtime);
// Stable, content-addressed URLs let repeat visits use the local 58 MB runtime cache.
const binaries=await Promise.all([['wasm','soffice.dark.wasm','application/wasm'],['data','soffice.data','application/octet-stream']].map(async ([key,name,mime])=>{
  const bytes=await readFile(join(office,'runtime',name));
  const hash=createHash('sha256').update(bytes).digest('hex').slice(0,16);
  return {key,name,mime,url:'soffice.'+hash+'.'+key};
}));
const binaryAttributes=binaries.map(b=>'data-'+b.key+'="'+b.url+'"').join(' ');
const frameHtml=await readFile(join(office,'frame.html'),'utf8');
const frameScript='<script src="frame.js"';
if(!frameHtml.includes(frameScript))throw Error('The editor bootstrap script is missing.');
await writeFile(join(files,'office','frame.html'),frameHtml.replace(frameScript,'<script data-runtime="runtime/'+runtimeName+'" '+binaryAttributes+' src="frame.js"'));
await writeFile(join(files,'preview-mode.js'),'window.synchronousStaticPreview = true;\n');
const storageScript='<script src="account-storage.js" defer>';
if(!html.includes(storageScript))throw Error('The workspace storage script is missing.');
const openingScript='<script src="office-opening.js"';
const workspaceHtml=html.replace(openingScript,'<script data-wasm="office/runtime/'+binaries.find(b=>b.key==='wasm').url+'" src="office-opening.js"');
await writeFile(join(files,'index.html'),workspaceHtml.replace(storageScript,'<script src="preview-mode.js" defer></script>\n'+storageScript));
for (const name of ['privacy.html','terms.html','legal.css']) await cp(join(root,name),join(files,name));
await writeFile(join(output,'config.json'),JSON.stringify({
  version:3,crons:[{path:'/api/sheet-refresh',schedule:'0 7 * * *'}],routes:[
    {src:'^/api/((?:accounts|calendars|onenote)/[a-z/]+)$',dest:'/api/collab?space=providers&route=$1'},
    {src:'/(.*)',headers:{'Cross-Origin-Opener-Policy':'same-origin','Cross-Origin-Embedder-Policy':'require-corp'},continue:true},
    {src:'^/office/runtime/soffice\\.'+runtimeHash+'\\.js$',headers:{'Cache-Control':'public, max-age=31536000, immutable','Cross-Origin-Resource-Policy':'same-origin'},continue:true},
    ...binaries.map(({name,mime,url})=>({src:'^/office/runtime/'+url.replaceAll('.','\\.')+'$',dest:'/office/runtime/'+name,
      headers:{'Cache-Control':'public, max-age=31536000, immutable','Content-Encoding':'br','Content-Type':mime,'Cross-Origin-Resource-Policy':'same-origin'}})),
    {src:'/office/transfer\\.html$',headers:{'Cross-Origin-Opener-Policy':'unsafe-none'},continue:true},
    {src:'/office/runtime/soffice\\.dark\\.wasm$',headers:{'Content-Encoding':'br','Content-Type':'application/wasm'},continue:true},
    {src:'/office/runtime/soffice\\.data$',headers:{'Content-Encoding':'br','Content-Type':'application/octet-stream'},continue:true},
    {src:'^/$',dest:'/index.html'},{handle:'filesystem'}
  ]
},null,2)+'\n');
console.log(directory);
