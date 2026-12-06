import {mkdtemp,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';

const upstream=new URL(process.argv[2]);
if(upstream.protocol!=='https:' || upstream.href!==upstream.origin+'/' || upstream.username || upstream.password){
  throw Error('Pass the HTTPS origin of the public workspace backend.');
}
const directory=await mkdtemp(join(tmpdir(),'synchronous-vercel-'));
const config={rewrites:[{source:'/:path*',destination:upstream.origin+'/:path*'}]};
await writeFile(join(directory,'vercel.json'),JSON.stringify(config,null,2)+'\n');
await writeFile(join(directory,'index.html'),'<!doctype html><title>Synchronous</title>\n');
console.log(directory);
