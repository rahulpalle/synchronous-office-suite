import {randomBytes} from 'node:crypto';

export function createAssistantProvider({grants,verifyModel,secure=false}) {
  const sessions=new Map(),pending=new Map(),ttl=12*3600000;
  const cookieName=secure?'__Secure-sync_ai':'sync_ai';
  const cookie=(id,seconds)=>cookieName+'='+id+'; Path=/api/assistant; HttpOnly; SameSite=Strict; Max-Age='+seconds+(secure?'; Secure':'');
  function forget(token) {
    const entry=sessions.get(token);
    if(entry){clearTimeout(entry.timer);sessions.delete(token);}
  }
  function session(req){
    const token=req.headers.cookie?.split(';').map(s=>s.trim()).find(s=>s.startsWith(cookieName+'='))?.slice(cookieName.length+1);
    const entry=sessions.get(token);
    if(entry && entry.until>Date.now() && entry.owner===(req.workspaceAccount || null))return token;
  }
  const stored=req=>Boolean(grants && req.workspaceAccount);
  function read(req){
    return stored(req)?grants.get(req.workspaceAccount,'assistant-openai'):sessions.get(session(req))?.credential;
  }
  async function configure(req,res,reply) {
    if(!req.headers['content-type']?.startsWith('application/json'))return reply(415,{error:'Expected JSON.'});
    const owner=stored(req)?'account:'+req.workspaceAccount:session(req);
    if(req.method==='DELETE'){
      if(stored(req))grants.remove(req.workspaceAccount,'assistant-openai');
      pending.delete(owner);forget(session(req));res.setHeader('Set-Cookie',cookie('',0));
      return reply(200,{ok:true});
    }
    if(req.method!=='POST')return reply(405,{error:'Unsupported method.'});
    let data;
    try{
      let bytes=0;const chunks=[];
      for await(const chunk of req){bytes+=chunk.length;if(bytes>8192)return reply(413,{error:'Connection details are too large.'});chunks.push(chunk);}
      data=JSON.parse(Buffer.concat(chunks).toString());
    }catch{return reply(400,{error:'Check the model and API key.'});}
    const model=typeof data?.model==='string'?data.model.trim():'',key=typeof data?.key==='string'?data.key.trim():'';
    if(!/^[a-zA-Z0-9][a-zA-Z0-9._:-]{0,159}$/.test(model) || !/^[\x21-\x7e]{10,2048}$/.test(key))return reply(400,{error:'Enter a model ID and an API key.'});
    const revision=Symbol();
    if(owner)pending.set(owner,revision);
    try{
      const probe='check_connection';
      const response=await verifyModel('https://api.openai.com/v1/responses',{
        method:'POST',headers:{Authorization:'Bearer '+key,'Content-Type':'application/json'},redirect:'error',
        signal:AbortSignal.timeout(25000),
        body:JSON.stringify({model,store:false,input:'Call check_connection.',max_output_tokens:256,
          tools:[{type:'function',name:probe,strict:true,parameters:{type:'object',properties:{},required:[],additionalProperties:false}}],
          tool_choice:{type:'function',name:probe},parallel_tool_calls:false})});
      if(!response.ok || !(await response.json()).output?.some(item=>item.type==='function_call' && item.name===probe))
        return reply(400,{error:'The provider could not verify tool calling. Check your API key, model ID, and Responses API access.'});
      if(owner && pending.get(owner)!==revision)return reply(409,{error:'The model connection changed during verification. Refresh models to see its current state.'});
    }catch{return reply(502,{error:'Could not reach the model provider. Try again.'});}
    finally{if(owner && pending.get(owner)===revision)pending.delete(owner);}
    if(stored(req))grants.set(req.workspaceAccount,'assistant-openai',{model,key});
    else{
      if(sessions.size>=1024 && !session(req))return reply(429,{error:'The server has reached its session limit.'});
      forget(session(req));
      const token=randomBytes(32).toString('hex');
      sessions.set(token,{owner:req.workspaceAccount || null,credential:{model,key},until:Date.now()+ttl,timer:setTimeout(()=>forget(token),ttl).unref()});
      res.setHeader('Set-Cookie',cookie(token,ttl/1000));
    }
    return reply(200,{model});
  }
  return {read,configure,stored};
}
