import {mkdir,mkdtemp,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';

const upstream=new URL(process.argv[2]);
if(upstream.protocol!=='https:' || upstream.href!==upstream.origin+'/' || upstream.username || upstream.password){
  throw Error('Pass the HTTPS origin of the public workspace backend.');
}
const directory=await mkdtemp(join(tmpdir(),'synchronous-vercel-'));
const output=join(directory,'.vercel','output');
await mkdir(output,{recursive:true});
const config={version:3,routes:[{src:'^/(.*)$',dest:upstream.origin+'/$1'}]};
await writeFile(join(output,'config.json'),JSON.stringify(config,null,2)+'\n');
console.log(directory);
