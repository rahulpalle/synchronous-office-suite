import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {test} from 'node:test';
import {createWorkspaceHandler} from '../server.mjs';

test('Scout routes OpenAI and Claude through the same selected-file and artifact tools',async()=>{
  const context=JSON.stringify({files:[{id:'budget',name:'Budget'}]});
  const handler=createWorkspaceHandler({
    apiKey:'test-openai',anthropicKey:'test-claude',models:['gpt-6.2-sol','claude-opus-5-5'],
    async queryModel(url,request){
      const payload=JSON.parse(request.body);
      if(payload.model==='gpt-6.2-sol'){
        assert.equal(url,'https://api.openai.com/v1/responses');
        assert(payload.input.at(-1).content.includes(context));
        return Response.json({output:[{type:'function_call',name:'read_workspace_files',arguments:'{"ids":["budget"]}'}]});
      }
      assert.equal(url,'https://api.anthropic.com/v1/messages');
      assert.equal(request.headers['x-api-key'],'test-claude');
      assert(payload.messages.at(-1).content[0].text.includes(context));
      assert(payload.tools.some(tool=>tool.name==='compose_workspace_file' && tool.input_schema));
      return Response.json({content:[{type:'tool_use',name:'compose_workspace_file',
        input:{title:'Budget summary',sections:[{heading:'Overview',body:'Quarterly planning'}]}}],
        usage:{input_tokens:18,output_tokens:5}});
    }
  });
  const server=createServer(handler);
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  try{
    const base='http://127.0.0.1:'+server.address().port;
    const models=await (await fetch(base+'/api/assistant/models')).json();
    assert.deepEqual(models.models,['gpt-6.2-sol','claude-opus-5-5']);
    async function ask(model){
      const response=await fetch(base+'/api/assistant',{method:'POST',headers:{'Content-Type':'application/json'},
        body:JSON.stringify({model,context,messages:[{role:'user',content:'Summarize the selected budget'}],allowRead:true,allowActions:true,artifactType:'Doc'})});
      const result=await response.json();
      assert.equal(response.status,200,JSON.stringify(result));
      return result;
    }
    assert.deepEqual(await ask('gpt-6.2-sol'),{readFiles:['budget']});
    assert.equal((await ask('claude-opus-5-5')).draft.title,'Budget summary');
    const usage=await (await fetch(base+'/api/assistant/usage?days=30')).json();
    assert.equal(usage.rows.find(row=>row.model==='claude-opus-5-5').input,18);
  }finally{
    server.closeAllConnections();
    await new Promise(resolve=>server.close(resolve));
  }
});
