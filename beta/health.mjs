import {get} from 'node:http';
const req=get({
  host:'127.0.0.1', port:Number(process.env.PORT || 8090), path:'/healthz',
  headers:{Host:new URL(process.env.SYNCHRONOUS_ORIGIN).host}, timeout:4000
},res=>{res.resume();process.exitCode=res.statusCode===200?0:1;});
req.on('timeout',()=>req.destroy());
req.on('error',()=>{process.exitCode=1;});
