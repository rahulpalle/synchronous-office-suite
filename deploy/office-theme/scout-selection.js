// Runs inside the collaborative editor. Only the trusted workspace host can
// request a read or replace the current selection.
(() => {
  const layers=new WeakMap();
  const limit=12000;
  let target, busy=false;
  function observe(editor){
    const layer=editor._docLayer;
    if(!layer || typeof layer._onMessage!=='function')throw Error('The Office editor is still opening.');
    if(layers.has(layer))return layers.get(layer);
    const state={revision:0,positions:new Map(),read:null,paste:null};
    const receive=layer._onMessage;
    layer._onMessage=function(message,...rest){
      if(typeof message==='string'){
        const name=message.split(':',1)[0];
        if(/^(?:textselection(?:start|end)?|cellselectionarea|cellcursor|celladdress|graphicselection|setpart)$/.test(name) &&
            state.positions.get(name)!==message){
          state.positions.set(name,message);
          state.revision++;
        }
        if(name==='invalidatetiles' || /^statechanged: \.uno:ModifiedStatus=/.test(message))state.revision++;
        if(state.paste && (name==='pasteresult' || /^error: cmd=paste\b/.test(message))){
          state.paste(message.trim()==='pasteresult: success'?null:Error('The editor rejected the replacement.'));
          return;
        }
        if(state.read && (name==='textselectioncontent' || name==='complexselection' || /^error: cmd=gettextselection\b/.test(message))){
          const read=state.read;
          if(name==='textselectioncontent')read.finish(null,message.slice(message.indexOf(':')+1).replace(/^ /,''));
          else read.finish(Error('Select a smaller block of editable text or a single range of cells.'));
          return;
        }
      }
      return receive.call(this,message,...rest);
    };
    layers.set(layer,state);
    return state;
  }
  function readSelection(editor,state,mime){
    return new Promise((resolve,reject)=>{
      const finish=(error,content)=>{
        clearTimeout(timer);state.read=null;
        if(error)reject(error);else resolve(content);
      };
      const timer=setTimeout(()=>finish(Error('The editor did not return the selection.')),5000);
      state.read={finish};
      try{app.socket.sendMessage('gettextselection mimetype='+mime);}
      catch(error){finish(error);}
    });
  }
  function readCells(html){
    const doc=new DOMParser().parseFromString(html,'text/html');
    const tables=doc.querySelectorAll('table');
    const table=tables[0];
    if(tables.length!==1 || !table.rows.length || table.rows.length>200)throw Error('Select one rectangular range of cells.');
    const cells=[...table.rows].map(row=>[...row.cells]);
    const width=cells[0].length;
    if(!width || cells.length*width>200 || cells.some(row=>row.length!==width || row.some(cell=>cell.colSpan!==1 || cell.rowSpan!==1)))
      throw Error('Select one range of up to 200 unmerged cells.');
    return cells.map(row=>row.map(cell=>({
      text:cell.textContent,
      formula:cell.getAttribute('data-sheets-formula'),
      value:cell.getAttribute('data-sheets-value'),
      format:cell.getAttribute('data-sheets-numberformat')
    })));
  }
  async function capture(editor,id){
    const type=editor.getDocType();
    if(!['text','spreadsheet','presentation','drawing'].includes(type))throw Error('This hosted editor does not expose an editable selection.');
    const cells=type==='spreadsheet';
    const state=observe(editor),revision=state.revision,part=editor.getCurrentPartNumber();
    const mime=cells?'text/html':'text/plain;charset=utf-8';
    const data=await readSelection(editor,state,mime);
    if(state.revision!==revision || editor.getCurrentPartNumber()!==part)throw Error('The selection moved. Select it again and retry.');
    if(!data.trim() || data.length>(cells?500000:limit))throw Error('Select a smaller block of editable text or cells.');
    const metadata=cells?readCells(data):null;
    const value=cells?{kind:'cells',rows:metadata.map(row=>row.map(cell=>cell.formula || cell.text))}:{kind:'text',text:data};
    if(JSON.stringify(value).length>limit)throw Error('Select a smaller block of editable text or cells.');
    target={id,editor,layer:editor._docLayer,state,revision,part,mime,value,metadata};
    return value;
  }
  function pastePayload(value,replacement,metadata){
    let mime='text/plain',content=replacement;
    if(value.kind==='cells'){
      if(!Array.isArray(replacement) || replacement.length!==value.rows.length ||
          replacement.some((row,i)=>!Array.isArray(row) || row.length!==value.rows[i].length ||
            row.some(cell=>typeof cell!=='string' || cell.length>2000)))
        throw Error('The replacement must match the selected rows and columns.');
      mime='text/html';
      const doc=document.implementation.createHTMLDocument('');
      const table=doc.createElement('table');
      replacement.forEach((row,i)=>{
        const tr=table.insertRow();
        row.forEach((text,j)=>{
          const td=tr.insertCell(),original=metadata[i][j];
          if(text===value.rows[i][j]){
            td.textContent=original.text;
            for(const [key,entry] of [['formula',original.formula],['value',original.value],['numberformat',original.format]])
              if(entry!==null)td.setAttribute('data-sheets-'+key,entry);
          }else{
            if(text.startsWith('='))throw Error('Enter new formulas directly in the hosted spreadsheet. Scout can update cell values.');
            if(/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text) && Number.isFinite(Number(text)) && text.replace(/\D/g,'').length<=15)
              td.setAttribute('data-sheets-value',JSON.stringify({1:3,3:Number(text)}));
            td.textContent=text;
          }
        });
      });
      content='<html><body><google-sheets-html-origin></google-sheets-html-origin>'+table.outerHTML+'</body></html>';
    }else if(typeof replacement!=='string' || !replacement.length || replacement.length>limit){
      throw Error('Scout did not supply valid replacement text.');
    }
    return new Blob(['paste mimetype='+mime+'\n',content]);
  }
  function paste(state,payload){
    return new Promise((resolve,reject)=>{
      const finish=error=>{
        clearTimeout(timer);state.paste=null;
        if(error)reject(error);else resolve();
      };
      const timer=setTimeout(()=>finish(Error('The editor did not confirm the edit. Check the selection before retrying.')),8000);
      state.paste=finish;
      try{app.socket.sendMessage(payload);}catch(error){finish(error);}
    });
  }
  async function apply(editor,id,replacement){
    const selected=target;
    target=undefined;
    const stale=()=>!selected || selected.id!==id || selected.editor!==editor || !editor.isEditMode() ||
      editor.wopi.DisableCopy || editor._docLayer!==selected.layer ||
      selected.revision!==selected.state.revision || editor.getCurrentPartNumber()!==selected.part;
    if(stale())throw Error('The selection or file changed. Select it again and retry.');
    const payload=pastePayload(selected.value,replacement,selected.metadata);
    const current=await readSelection(editor,selected.state,selected.mime);
    const expected=selected.metadata?JSON.stringify(selected.metadata):selected.value.text;
    const actual=selected.metadata?JSON.stringify(readCells(current)):current;
    if(stale() || actual!==expected)throw Error('The selection changed. Select it again and retry.');
    await paste(selected.state,payload);
  }
  for(const event of ['pointerdown','keydown','beforeinput'])document.addEventListener(event,()=>{
    const state=layers.get(window.app?.map?._docLayer);
    if(state)state.revision++;
  },true);
  window.addEventListener('message',async event=>{
    const editor=window.app?.map;
    if(!editor || event.source!==window.parent || event.origin!==editor.wopi?.PostMessageOrigin)return;
    let message;
    try{message=typeof event.data==='string'?JSON.parse(event.data):event.data;}catch{return;}
    if(!['Workspace_ScoutRead','Workspace_ScoutApply'].includes(message?.MessageId))return;
    const id=message.Values?.id,replyId=message.Values?.request;
    if(typeof id!=='string' || typeof replyId!=='string')return;
    const reply=values=>editor.fire('postMessage',{msgId:'UI_WorkspaceScoutResult',args:{request:replyId,...values}});
    if(busy){reply({error:'Finish the current selection operation first.'});return;}
    if(!editor.isEditMode() || editor.wopi.DisableCopy){reply({error:'Selection editing is unavailable with this file’s permissions.'});return;}
    busy=true;
    try{
      if(message.MessageId==='Workspace_ScoutRead'){target=undefined;reply({selection:await capture(editor,id)});}
      else{await apply(editor,id,message.Values.replacement);reply({applied:true});}
    }catch(error){reply({error:error.message || 'The selection could not be edited.'});}
    finally{busy=false;}
  });
})();
