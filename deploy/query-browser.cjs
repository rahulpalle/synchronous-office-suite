const {evaluatePowerQuery}=require('../power-query.js');
const {parseQuery,sharedMembers}=require('../query-language.cjs');
self.onmessage=async({data})=>{
  try{
    if(data.validate){const ast=await parseQuery(data.script);self.postMessage({valid:true,members:sharedMembers(ast)});}
    else self.postMessage({rows:await evaluatePowerQuery(data.script,data.matrix,data.feed,data.member,data.preview,true)});
  }catch(error){self.postMessage({error:error.message});}
};
