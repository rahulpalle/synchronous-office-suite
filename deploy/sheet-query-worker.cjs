const {parentPort,workerData}=require('node:worker_threads');
const {queryFeedMatrix,queryRows}=require('../query-data.js');
const {evaluatePowerQuery}=require('../power-query.js');

(async()=>{try{
  const {query,text}=workerData;
  const feed=query.connector==='web'?{url:query.url,text}:null;
  const matrix=feed?queryFeedMatrix(query,text):[[]];
  const rows=query.purpose==='report'?matrix:query.m?await evaluatePowerQuery(query.m,matrix,feed,query.member,false,true):queryRows(matrix,query);
  if(query.purpose==='report' && (rows.length>10001 || rows.some(r=>r.length>128) || Buffer.byteLength(JSON.stringify(rows))>2*1024*1024))throw Error('The feed exceeds the report snapshot limit.');
  if(!rows[0]?.length)throw Error('Return at least one column.');
  if(Buffer.byteLength(JSON.stringify(rows))>3*1024*1024)throw Error('The cloud result exceeds 3 MB.');
  parentPort.postMessage({rows});
}catch(error){parentPort.postMessage({error:error.message});}
})();
