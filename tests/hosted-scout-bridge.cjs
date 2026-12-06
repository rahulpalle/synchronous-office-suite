const assert=require('node:assert/strict');
const {join}=require('node:path');
const {chromium}=require('playwright');

async function main(){
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
  try{
    const page=await browser.newPage();
    await page.evaluate(()=>{
      let selection,revision;
      const commands=[],replies=new Map();
      const layer={_onMessage(){}};
      const editor={
        _docLayer:layer,wopi:{PostMessageOrigin:'https://workspace.test'},
        getDocType:()=>selection.type,getCurrentPartNumber:()=>0,isEditMode:()=>selection.editable,
        fire(_name,event){replies.get(event.args.request)(event.args);}
      };
      window.app={map:editor,socket:{sendMessage(command){
        if(command instanceof Blob){
          command.text().then(payload=>{commands.push(payload);layer._onMessage('pasteresult: success');});
          return;
        }
        assertSelectionProtocol(command);
        queueMicrotask(()=>layer._onMessage('textselectioncontent: '+selection.content));
      }}};
      function assertSelectionProtocol(command){
        const mime=selection.type==='spreadsheet'?'text/html':'text/plain;charset=utf-8';
        if(command!=='gettextselection mimetype='+mime)throw Error('Unexpected request: '+command);
      }
      window.testBridge={
        reset(type,content,editable=true){selection={type,content,editable};commands.length=0;revision=0;},
        move(){layer._onMessage('textselection: '+(++revision));},
        inspect(){return {commands:[...commands]};},
        request(MessageId,id,replacement){
          const request=String(Math.random());
          return new Promise(resolve=>{
            replies.set(request,reply=>{replies.delete(request);resolve(reply);});
            window.dispatchEvent(new MessageEvent('message',{source:window,origin:editor.wopi.PostMessageOrigin,
              data:{MessageId,Values:{request,id,replacement}}}));
          });
        }
      };
    });
    await page.addScriptTag({path:join(__dirname,'../deploy/office-theme/scout-selection.js')});
    for(const type of ['text','presentation','drawing']){
      const result=await page.evaluate(async type=>{
        testBridge.reset(type,'Selected text');
        const read=await testBridge.request('Workspace_ScoutRead','selection');
        const apply=await testBridge.request('Workspace_ScoutApply','selection','Updated text');
        return {read,apply,...testBridge.inspect()};
      },type);
      assert.deepEqual(result.read.selection,{kind:'text',text:'Selected text'});
      assert.equal(result.apply.applied,true);
      assert.deepEqual(result.commands,['paste mimetype=text/plain\nUpdated text']);
    }
    const sheet=await page.evaluate(async()=>{
      testBridge.reset('spreadsheet','<html><body><table><tr><td>Old</td><td data-sheets-formula="=SUM(R1C1)">4</td></tr></table></body></html>');
      const read=await testBridge.request('Workspace_ScoutRead','selection');
      const invalid=await testBridge.request('Workspace_ScoutApply','selection',[['Too short']]);
      await testBridge.request('Workspace_ScoutRead','selection');
      const apply=await testBridge.request('Workspace_ScoutApply','selection',[['New & <text>','=SUM(R1C1)']]);
      return {read,invalid,apply,...testBridge.inspect()};
    });
    assert.deepEqual(sheet.read.selection.rows,[['Old','=SUM(R1C1)']]);
    assert.match(sheet.invalid.error,/match the selected rows and columns/);
    assert.equal(sheet.apply.applied,true);
    assert.equal(sheet.commands.length,1);
    assert.match(sheet.commands[0],/New &amp; &lt;text&gt;/);
    assert.match(sheet.commands[0],/data-sheets-formula="=SUM\(R1C1\)"/);
    const stale=await page.evaluate(async()=>{
      testBridge.reset('text','Identical text in two places');
      await testBridge.request('Workspace_ScoutRead','selection');
      testBridge.move();
      const changed=await testBridge.request('Workspace_ScoutApply','selection','No write');
      testBridge.reset('text','Read only',false);
      const readonly=await testBridge.request('Workspace_ScoutRead','selection');
      return {changed,readonly,...testBridge.inspect()};
    });
    assert.match(stale.changed.error,/changed/);
    assert.match(stale.readonly.error,/permissions/);
    assert.deepEqual(stale.commands,[]);
    console.log('Hosted Scout bridge passed Writer, Calc, Impress, and Draw selection protocol checks with a simulated editor.');
  }finally{await browser.close();}
}
main().catch(error=>{console.error(error);process.exitCode=1;});
