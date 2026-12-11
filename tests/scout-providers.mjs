import assert from 'node:assert/strict';
import {createServer} from 'node:http';
import {EventEmitter} from 'node:events';
import {test} from 'node:test';
import {createWorkspaceHandler} from '../server.mjs';
import {createScoutHandler} from '../scout-server.mjs';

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
      assert.deepEqual(payload.output_config,{effort:'low'});
      assert(payload.messages.at(-1).content[0].text.includes(context));
      assert(payload.tools.some(tool=>tool.name==='compose_workspace_file' && tool.input_schema));
      if(payload.messages.at(-1).content[0].text.endsWith('Incomplete draft')){
        return Response.json({stop_reason:'max_tokens',content:[{type:'tool_use',name:'compose_workspace_file',
          input:{title:'Partial draft',sections:[{heading:'Overview',body:'Unfinished'}]}}]});
      }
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
    const truncated=await fetch(base+'/api/assistant',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({model:'claude-opus-5-5',context,messages:[{role:'user',content:'Incomplete draft'}],allowActions:true,artifactType:'Doc'})});
    assert.equal(truncated.status,502);
    assert.match((await truncated.json()).error,/ran out of room/);
    const usage=await (await fetch(base+'/api/assistant/usage?days=30')).json();
    assert.equal(usage.rows.find(row=>row.model==='claude-opus-5-5').input,18);
  }finally{
    server.closeAllConnections();
    await new Promise(resolve=>server.close(resolve));
  }
});

test('older guest clients receive the model’s final answer after a clock tool call',async()=>{
  const calls=[];
  const handler=createScoutHandler({anthropicKey:'fixture',models:['claude-opus-5-5'],queryModel:async(url,options)=>{
    const body=JSON.parse(options.body);
    calls.push(body);
    return Response.json({content:body.tools.some(tool=>tool.name==='get_current_time') ?
      [{type:'tool_use',name:'get_current_time',input:{zones:['Europe/Paris']}}] :
      [{type:'text',text:'A reply written by the provider using the clock reading.'}]});
  }});
  const body={model:'claude-opus-5-5',context:'',messages:[{role:'user',content:'what time is it?'}]};
  const response=await handler({method:'POST',headers:{'content-type':'application/json','x-vercel-ip-timezone':'Europe/Paris'},
    scoutGuest:true,body},new EventEmitter(),'/api/assistant',(status,value)=>({status,value}));
  assert.deepEqual(response,{status:200,value:{text:'A reply written by the provider using the clock reading.'}});
  assert.equal(calls.length,2);
  assert.match(calls[0].system,/user’s time zone is Europe\/Paris/);
  assert.doesNotMatch(calls[0].system,/Clock readings:|Current UTC time:/);
  assert.match(calls[1].system,/Clock readings: Europe\/Paris = .+\d:\d{2}/);
});

test('unanswered messages stay in history when the next question changes subject',async()=>{
  for(const model of ['claude-opus-5-5','gpt-6.2-sol']){
    let sent;
    const handler=createScoutHandler({anthropicKey:'fixture',apiKey:'fixture',models:[model],queryModel:async(url,options)=>{
      sent=JSON.parse(options.body);
      return Response.json({content:[{type:'text',text:'From the model'}],output:[{content:[{type:'output_text',text:'From the model'}]}]});
    }});
    const messages=[{role:'user',content:'Remember my favorite number.'},{role:'assistant',content:'Which number?'},
      {role:'user',content:'What time is it?'},{role:'user',content:'what 14 squared'}];
    const body={model,context:'',messages};
    const result=await handler({method:'POST',headers:{'content-type':'application/json'},body},new EventEmitter(),
      '/api/assistant',(status,value)=>({status,value}));
    assert.equal(result.value.text,'From the model');
    const turns=sent.messages || sent.input;
    assert.deepEqual(turns.map(turn=>turn.role),['user','assistant','user']);
    const final=turns.at(-1).content;
    const text=typeof final==='string'?final:final[0].text;
    assert.match(text,/Earlier unanswered messages.+What time is it\?/s);
    assert.ok(text.endsWith('User request:\nwhat 14 squared'));
  }
});

test('Scout supplies real zoned clocks and isolates cited searches from conversation data',async()=>{
  let sent,answer;
  const handler=createScoutHandler({apiKey:'fixture',anthropicKey:'fixture',models:['gpt-6.2-sol','claude-opus-5-5'],
    queryModel:async(url,req)=>{sent=JSON.parse(req.body);return Response.json(answer);}});
  const call=(model,extra={},guest=false)=>handler({method:'POST',headers:{'content-type':'application/json'},scoutGuest:guest,
    body:{model,context:'private workspace',messages:[{role:'user',content:'private conversation'}],timeZone:'America/New_York',clockFollowup:true,...extra}},
    new EventEmitter(),'/api/assistant',(status,value)=>({status,value}));
  answer={content:[{type:'tool_use',name:'get_current_time',input:{zones:['Asia/Kathmandu','Europe/London']}}]};
  const clock=await call('claude-opus-5-5',{},true);
  assert.deepEqual(clock.value.clockZones,['Asia/Kathmandu','Europe/London']);
  assert.equal(clock.value.text,undefined);
  answer={content:[{type:'text',text:'Clock result.'}]};
  await call('claude-opus-5-5',clock.value,true);
  assert.match(sent.system,/Asia\/Kathmandu = .+Europe\/London = /);
  assert.match(sent.system,/user’s time zone is America\/New_York/);
  assert.ok(!sent.tools.some(tool=>tool.name==='get_current_time'));

  const text='IANA publishes the database.',url='https://www.iana.org/time-zones',title='Time Zone Database';
  answer={output:[{type:'message',content:[{type:'output_text',text,annotations:[
    {type:'url_citation',url,title,start_index:0,end_index:text.length},
    {type:'url_citation',url:'javascript:void(0)',title:'Invalid'}
  ]}]}]};
  const web=await call('gpt-6.2-sol',{webQuery:'Find the public IANA page.'});
  assert.equal(sent.input,'Find the public IANA page.');
  assert.deepEqual(sent.tool_choice,{type:'web_search'});
  assert.deepEqual(web.value,{text,webCitations:[{url,title,after:text.length}]});
  answer={content:[{type:'text',text:'Unsupported guess.'}]};
  const uncited=await call('claude-opus-5-5',{webQuery:'Look it up'},true);
  assert.equal(uncited.status,502);
  assert.ok(!JSON.stringify(sent).includes('private'));
  assert.equal(sent.tools[0].max_uses,8);
});

test('guests can use the same model, context, file reads and selection edits as members',async()=>{
  let sent,answer;
  const model='claude-opus-5-5';
  const handler=createScoutHandler({anthropicKey:'fixture',apiKey:'fixture',models:[model,'gpt-6.2-sol'],
    queryModel:async(url,options)=>{sent=JSON.parse(options.body);return Response.json(answer);}});
  const request=(method,path,body)=>handler({method,url:path,headers:{'content-type':'application/json'},
    workspaceAccount:'guest-fixture',scoutGuest:true,body},new EventEmitter(),path,(status,value)=>({status,value}));
  const models=await request('GET','/api/assistant/models');
  assert.deepEqual(models.value.models,[model,'gpt-6.2-sol']);
  const messages=Array.from({length:15},(_,i)=>({role:i%2?'assistant':'user',content:i===0?'x'.repeat(2000):'Turn '+i}));
  const payload={model,context:'Selected file contents',messages,allowActions:true,allowRead:true,
    images:['data:image/jpeg;base64,YQ==']};
  answer={content:[{type:'tool_use',name:'read_workspace_files',input:{ids:['budget']}}]};
  const read=await request('POST','/api/assistant',payload);
  assert.deepEqual(read.value,{readFiles:['budget']});
  assert.equal(sent.messages.length,15);
  assert.ok(JSON.stringify(sent.messages[0]).includes(messages[0].content));
  assert.match(JSON.stringify(sent.messages.at(-1)),/Selected file contents/);
  assert.ok(sent.messages.at(-1).content.some(part=>part.type==='image'));
  assert.ok(sent.tools.some(tool=>tool.name==='run_workspace_actions'));
  answer={content:[{type:'tool_use',name:'search_connected_app',input:{app:'gmail',query:'launch'}}]};
  const app=await request('POST','/api/assistant',{...payload,connectedApps:['gmail']});
  assert.deepEqual(app.value,{appSearch:{app:'gmail',query:'launch'}});
  assert.equal((await request('POST','/api/assistant',payload)).status,502);
  answer={content:[{type:'tool_use',name:'edit_office_selection',input:{replacement:[['New value']]}}]};
  const edit=await request('POST','/api/assistant',{...payload,selectionKind:'cells'});
  assert.deepEqual(edit.value,{selectionEdit:{replacement:[['New value']]}});
});
