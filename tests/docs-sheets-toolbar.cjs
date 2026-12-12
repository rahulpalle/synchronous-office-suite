// Check the effect of ribbon clicks through the editor's read-only model API and saved files.
const assert=require('node:assert/strict');
const {readFileSync}=require('node:fs');
const {createServer}=require('node:http');
const {chromium,webkit}=require('playwright');

function inspectRibbonResult(data) {
  const controller=model.getCurrentController();
  const writer=!!model.getText;
  const sheet=controller.getActiveSheet?.();
  const selection=writer ? controller.getViewCursor() : controller.getSelection();
  if(data.read==='text')return writer ? model.getText().getString() : sheet.getCellRangeByName(data.address).getString();
  if(data.read==='selection')return selection.getString();
  if(data.read==='range'){
    const a=selection.getRangeAddress();
    return [a.StartColumn,a.StartRow,a.EndColumn,a.EndRow];
  }
  if(data.read==='formula')return sheet.getCellRangeByName(data.address).getFormula();
  if(data.read==='number')return sheet.getCellRangeByName(data.address).getValue();
  if(data.read==='objects')return writer ? model.getGraphicObjects().getCount() : sheet.getDrawPage().getCount();
  if(data.read==='cellProperty')return sheet.getCellRangeByName(data.address).getPropertyValue(data.property);
  if(data.read==='merged')return sheet.getCellRangeByName(data.address).getIsMerged();
  if(data.read==='view')return (writer ? controller.getViewSettings() : controller).getPropertyValue(data.property);
  if(data.read==='cursor'){
    const cursor=model.getText().createTextCursorByRange(controller.getViewCursor().getStart());
    cursor.gotoStart(true);return cursor.getString().length;
  }
  if(data.read==='fields'){
    const fields=model.getTextFields().createEnumeration();
    let count=0;
    while(fields.hasMoreElements()){fields.nextElement();count++;}
    return count;
  }
  if(data.read==='footnotes')return model.getFootnotes().getCount();
  if(data.read==='endnotes')return model.getEndnotes().getCount();
  return selection.getPropertyValue(data.property);
}
const hook="if (data.kind === 'open') {";
const inspect=`if(data.kind==='toolbar-result-probe'){
  try{
    if(data.marker){
      const descriptor=model.createSearchDescriptor();descriptor.setSearchString(data.marker);
      const match=model.findFirst(descriptor);
      port.postMessage({kind:data.kind,value:!!match && model.getCurrentController().select(match)});
    }else port.postMessage({kind:data.kind,value:(${inspectRibbonResult})(data)});
  }
  catch(e){port.postMessage({kind:data.kind,error:e.Message||e.message||String(e)});}
  return;
}`;

async function check(browser,origin,section,shortcutsOnly=false){
  const permissions=browser.browserType()===webkit ? ['clipboard-read'] : ['clipboard-read','clipboard-write'];
  const page=await browser.newPage({viewport:{width:1440,height:900},permissions});
  page.setDefaultTimeout(10000);
  await page.route('https://**/*',route=>route.abort());
  const errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  try {
    await page.goto(origin+'/office/frame.html');
    await page.waitForURL('**/index.html');
    const writer=section==='Docs',file=writer?'Operating plan':'Weekly metrics';
    await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
    await page.getByRole('button',{name:file,exact:true}).click();
    const frame=page.frameLocator('.office-frame'),canvas=frame.locator('#qtcanvas');
    const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
    await ready();
    const engine=await (await page.locator('.office-frame').elementHandle()).contentFrame();
    const read=(query)=>engine.evaluate(query=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>{officeThread.removeEventListener('message',receive);reject(Error('The editor did not return a result.'));},5000);
      function receive(event){
        if(event.data.kind!=='toolbar-result-probe')return;
        clearTimeout(timer);officeThread.removeEventListener('message',receive);
        if(event.data.error)reject(Error(event.data.error));else resolve(event.data.value);
      }
      officeThread.addEventListener('message',receive);
      officeThread.postMessage({kind:'toolbar-result-probe',...query});
    }),query);
    const control=id=>frame.locator('#commands [data-command=".uno:'+id+'"]');
    async function group(name){await frame.getByRole('tab',{name,exact:true}).click();await ready();}
    async function cell(address){
      const field=frame.getByLabel('Cell address',{exact:true});
      await field.fill(address);await field.press('Enter');
      await engine.waitForFunction(value=>!document.querySelector('#cell-expression').disabled &&
        document.querySelector('#cell-address').dataset.selection===value,address.split(':')[0]);
    }
    async function until(get,predicate,label){
      let result;
      const start=Date.now();
      do{
        result=await get();if(predicate(result))return result;
        await new Promise(resolve=>setTimeout(resolve,70));
      }while(Date.now()-start<3500);
      assert.fail(label+' (last value '+JSON.stringify(result)+')');
    }
    const property=key=>read({property:key});
    async function expectProperty(label,key,before,expected){
      return until(()=>property(key),expected || (value=>value!==before),label+' should update '+key);
    }
    let verified=0;
    async function apply(id,key,predicate){
      const before=await property(key);
      await control(id).click();
      await expectProperty(id,key,before,predicate);
      verified++;
    }

    if(shortcutsOnly){
      await group('View');
      for(const [i,mod] of ['Control','Meta'].entries()){
        const address='P'+(i+1),destination='Q'+(i+1);
        const content='Keyboard '+mod+' '+section;
        const press=async chord=>{await canvas.focus();await page.keyboard.press(mod+'+'+chord);};
        if(writer)await press('a');else await cell(address);
        await page.evaluate(text=>navigator.clipboard.writeText(text),content);
        await press('v');
        await until(()=>read({read:'text',address}),text=>text===content,mod+' paste');
        if(writer)await press('a');else await cell(address);
        for(const [key,field] of [['b','CharWeight'],['i','CharPosture'],['u','CharUnderline']]){
          const before=await property(field);
          await press(key);
          await expectProperty(mod+'+'+key,field,before);
        }
        await page.evaluate(()=>navigator.clipboard.writeText('unrelated clipboard'));
        await press('c');
        await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text.trimEnd()===content,mod+' copy');
        await press('x');
        if(writer)await until(()=>read({read:'text'}),text=>!text,mod+' cut');
        else await cell(destination);
        await press('v');
        await until(()=>read({read:'text',address:destination}),text=>text===content,mod+' paste after cut');
        if(!writer)assert.equal(await read({read:'text',address}),'');
        await press('z');
        await until(()=>read({read:'text',address:destination}),text=>!text,mod+' undo');
        await press(mod==='Meta'?'Shift+z':'y');
        await until(()=>read({read:'text',address:destination}),text=>text===content,mod+' redo');
      }
      if(writer){
        await canvas.focus();await page.keyboard.press('Meta+ArrowUp');
        await until(()=>read({read:'cursor'}),n=>n===0,'Jump to the document start');
        await page.keyboard.press('Control+End');
        await until(()=>read({read:'cursor'}),n=>n==='Keyboard Meta Docs'.length,'Jump to the document end');
        await until(()=>read({read:'selection'}),text=>text==='','Collapse the selection at the document end');
        await page.keyboard.press('Meta+Shift+ArrowLeft');
        await until(()=>read({read:'selection'}),text=>text==='Keyboard Meta Docs','Select to the start of the line');
        await page.keyboard.press('Meta+ArrowRight');
        await until(()=>read({read:'selection'}),text=>text==='','Collapse at the end of the line');
        for(let i=0;i<4;i++)await page.keyboard.press('Shift+ArrowLeft');
        await until(()=>read({read:'selection'}),text=>text==='Docs','Extend the text selection with the keyboard');
        await page.keyboard.press('Meta+c');
        await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text==='Docs','Copy only the selected word');
        await page.keyboard.press('Backspace');
        await until(()=>read({read:'text'}),text=>text==='Keyboard Meta ','Delete the selection');
        await page.keyboard.press('Control+z');
        await until(()=>read({read:'text'}),text=>text==='Keyboard Meta Docs','Undo the deletion');
      }else{
        await cell('S1');
        const expression=frame.getByLabel('Cell value or formula');
        await expression.fill('ABCD');await expression.press('Enter');
        await until(()=>read({read:'text',address:'S1'}),text=>text==='ABCD','Commit text before editing it');
        await canvas.focus();await page.keyboard.press('F2');
        await engine.waitForFunction(()=>document.activeElement===document.getElementById('cell-expression'));
        await page.keyboard.press('Shift+ArrowLeft');await page.keyboard.press('Shift+ArrowLeft');
        await page.keyboard.press('ControlOrMeta+c');
        await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text==='CD','Copy only selected characters inside a cell');
        await page.keyboard.press('ControlOrMeta+x');
        await page.evaluate(()=>navigator.clipboard.writeText('ef'));
        await page.keyboard.press('ControlOrMeta+v');
        await page.keyboard.press('Enter');
        await until(()=>read({read:'text',address:'S1'}),text=>text==='ABef','Paste at the insertion point inside a cell');
        await engine.waitForFunction(()=>document.querySelector('#cell-address').dataset.selection==='S2');
        await page.keyboard.press('F2');
        await engine.waitForFunction(()=>document.activeElement===document.getElementById('cell-expression'));
        await page.keyboard.press('Shift+Tab');
        await engine.waitForFunction(()=>document.querySelector('#cell-address').dataset.selection==='R2');
        await canvas.focus();await page.keyboard.press('Meta+a');
        await until(()=>read({read:'range'}),range=>range[2]>range[0] && range[3]>range[1],'Select the worksheet range');
        await cell('T1');
        await page.keyboard.type('Inline',{delay:20});
        await page.keyboard.press('Enter');
        await until(()=>read({read:'text',address:'T1'}),text=>text==='Inline','Commit keyboard entry from the grid');
        await cell('T1');await page.keyboard.press('ControlOrMeta+c');
        await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text.trimEnd()==='Inline','Copy the committed cell');
      }
      await canvas.focus();await page.keyboard.press('Meta+s');
      await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
      await page.keyboard.press('Control+p');
      const preview=page.getByRole('dialog',{name:'Print preview'});
      await preview.waitFor();
      assert.match(await preview.locator('iframe').getAttribute('src'),/^blob:/);
      await preview.getByRole('button',{name:'Close',exact:true}).click();
      await canvas.focus();await page.keyboard.press('Control+f');
      await frame.locator('#qtcanvas[aria-label*="Find"][aria-label$=" dialog"]').waitFor();
      console.log(section+' verified keyboard cut, copy, paste, formatting, undo, redo, save, print preview and find.');
      assert.deepEqual(errors,[]);
      return;
    }

    if(writer){await canvas.focus();await page.keyboard.press('Control+a');}
    else await cell('B2');
    const textControls=[['Bold','CharWeight'],['Italic','CharPosture'],['Underline','CharUnderline'],['Strikeout','CharStrikeout'],
      ['Grow','CharHeight'],['Shrink','CharHeight']];
    for(const [id,key] of textControls)await apply(id,key);
    if(writer){
      for(const [id,key] of [['Shadowed','CharShadowed'],['SuperScript','CharEscapement'],['SubScript','CharEscapement'],
        ['CenterPara','ParaAdjust'],['RightPara','ParaAdjust'],['JustifyPara','ParaAdjust'],['LeftPara','ParaAdjust'],
        ['IncrementIndent','ParaLeftMargin'],['DecrementIndent','ParaLeftMargin'],['ParaspaceIncrease','ParaBottomMargin'],
        ['ParaspaceDecrease','ParaBottomMargin'],['ParaRightToLeft','WritingMode'],['ParaLeftToRight','WritingMode']])await apply(id,key);
    }else{
      for(const [id,key] of [['AlignHorizontalCenter','HoriJustify'],['AlignRight','HoriJustify'],['AlignBlock','HoriJustify'],['AlignLeft','HoriJustify'],
        ['AlignTop','VertJustify'],['AlignVCenter','VertJustify'],['AlignBottom','VertJustify'],['WrapText','IsTextWrapped'],
        ['IncrementIndent','ParaIndent'],['DecrementIndent','ParaIndent'],['NumberFormatPercent','NumberFormat'],['NumberFormatDecimal','NumberFormat'],
        ['NumberFormatIncDecimals','NumberFormat'],['NumberFormatDecDecimals','NumberFormat']])await apply(id,key);
    }
    if(writer)await apply('ResetAttributes','CharWeight');
    await frame.getByLabel('Font family',{exact:true}).selectOption('Rubik');
    await expectProperty('Font family','CharFontName',null,value=>value==='Rubik');
    await frame.getByLabel('Font size',{exact:true}).selectOption('18');
    await expectProperty('Font size','CharHeight',null,value=>value===18);
    for(const [label,key,color] of [['Text color','CharColor','#336677'],writer?['Highlight color','CharBackColor','#775533']:['Cell fill','CellBackColor','#775533']]){
      await frame.getByLabel(label,{exact:true}).fill(color);
      await expectProperty(label,key,null,value=>value===parseInt(color.slice(1),16));
    }
    console.log(section+' verified '+(verified+4)+' formatting commands on the selected '+(writer?'text.':'cell.'));
    if(writer){await canvas.focus();await page.keyboard.press('Control+a');}
    else await cell('B2');
    const original=await read({read:'text',address:'B2'});
    if(writer)await until(()=>read({read:'selection'}),value=>value===original && value.length>0,'Select all for copy');
    await control('Copy').click();
    await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text.trimEnd()===original,'Copy to the system clipboard');
    if(writer){
      await canvas.focus();await page.keyboard.press('ArrowRight');
      await until(()=>read({read:'selection'}),value=>value==='','Collapse the Writer selection before pasting');
    }
    else await cell('F2');
    await control('Paste').click();
    await until(()=>read({read:'text',address:'F2'}),value=>writer?value===original+original:value===original, section+' copy and paste');
    await control('Undo').click();
    await until(()=>read({read:'text',address:'F2'}),value=>writer?value===original:value==='',section+' undo paste');
    await control('Redo').click();
    await until(()=>read({read:'text',address:'F2'}),value=>writer?value===original+original:value===original,section+' redo paste');
    if(writer){
      await canvas.focus();await page.keyboard.press('Control+a');
      await until(()=>read({read:'selection'}),text=>text===original+original,'Select text for cut');
      await control('Cut').click();
      await until(()=>read({read:'text'}),text=>!text,'Cut the selected text');
    }else await cell('H4');
    await page.evaluate(()=>navigator.clipboard.writeText('Copied outside the editor'));
    await control('Paste').click();
    await until(()=>read({read:'text',address:'H4'}),text=>text==='Copied outside the editor','Paste the latest external clipboard');
    if(!writer){
      await cell('H4');await control('Cut').click();
      await cell('J4');await control('Paste').click();
      await until(()=>read({read:'text',address:'J4'}),text=>text==='Copied outside the editor','Paste cut cell at its destination');
      await until(()=>read({read:'text',address:'H4'}),text=>text==='','Cut should move the cell');
      await cell('H6');
      const formula=frame.getByLabel('Cell value or formula');
      await formula.fill('=B2+1');await formula.press('Enter');
      await until(()=>read({read:'formula',address:'H6'}),text=>text==='=B2+1','Copy source contains the formula');
      await control('Copy').click();
      const displayed=await read({read:'text',address:'H6'});
      await until(()=>page.evaluate(()=>navigator.clipboard.readText()),text=>text.trimEnd()===displayed,'Copy the calculated value');
      await cell('I6');await control('Paste').click();
      await until(()=>read({read:'formula',address:'I6'}),text=>text==='=C2+1','Internal paste should preserve relative formulas');
      await page.evaluate(text=>navigator.clipboard.writeText(text),displayed);
      await cell('J6');await control('Paste').click();
      await until(()=>read({read:'text',address:'J6'}),text=>text===displayed,'Paste a matching value copied outside Sheets');
      assert.ok(!(await read({read:'formula',address:'J6'})).startsWith('='),'External values must not inherit an earlier formula');
    }
    if(writer){
      await canvas.focus();await page.keyboard.press('Control+a');
      await until(()=>read({read:'selection'}),text=>text==='Copied outside the editor','Select the text to replace');
    }else await cell('K5');
    await page.evaluate(html=>navigator.clipboard.write([new ClipboardItem({
      'text/html':new Blob([html],{type:'text/html'}),
      'text/plain':new Blob(['Plain fallback'],{type:'text/plain'})
    })]),writer?'<b>Rich clipboard</b>':'<table><tr><td colspan="2" style="font-weight:bold">Rich clipboard</td></tr><tr><td>7</td><td>12</td></tr></table>');
    await control('Paste').click();
    await until(()=>read({read:'text',address:'K5'}),text=>text.includes('Rich clipboard'),'Paste the HTML representation from the system clipboard');
    if(!writer){
      assert.equal(await read({read:'text',address:'L6'}),'12');
      assert.ok(await read({read:'merged',address:'K5:L5'}));
      assert.ok(await read({read:'cellProperty',address:'K5',property:'CharWeight'})>=150);
      await control('Undo').click();
      await until(()=>read({read:'text',address:'L6'}),text=>text==='','Undo the whole table paste');
      await control('Redo').click();
      await until(()=>read({read:'text',address:'L6'}),text=>text==='12','Redo the whole table paste');
      await cell('N5');
    }
    const countObjects=()=>read({read:'objects'}),before=await countObjects();
    await page.evaluate(async()=>{
      const image=document.createElement('canvas');image.width=4;image.height=4;
      const png=await new Promise(resolve=>image.toBlob(resolve,'image/png'));
      await navigator.clipboard.write([new ClipboardItem({'image/png':png})]);
    });
    await control('Paste').click();
    await until(countObjects,count=>count===before+1,'Paste the PNG as an image object');
    await control('Undo').click();
    await until(countObjects,count=>count===before,'Undo the pasted image');
    const modifier=process.platform==='darwin'?'Meta':'Control';
    for(const plainOnly of [false,true]){
      const expected=plainOnly?'Shortcut plain text':'Shortcut rich text';
      if(writer){
        await canvas.focus();await page.keyboard.press('Control+a');
        await until(()=>read({read:'selection'}),text=>text.length>0,'Select the document for keyboard paste');
      }else await cell(plainOnly?'N7':'N6');
      await page.evaluate(()=>navigator.clipboard.write([new ClipboardItem({
        'text/plain':new Blob(['Shortcut plain text'],{type:'text/plain'}),
        'text/html':new Blob(['<b>Shortcut rich text</b>'],{type:'text/html'})
      })]));
      await canvas.focus();await page.keyboard.press(modifier+(plainOnly?'+Shift':'')+'+v');
      await until(()=>read({read:'text',address:plainOnly?'N7':'N6'}),text=>text.trimEnd()===expected,'Paste once using the keyboard shortcut');
    }
    console.log(section+' verified cut, copy, internal, external, HTML and image paste, undo and redo.');
    if(writer){
      await group('References');
      for(const [id,kind] of [['InsertPageNumberField','fields'],['InsertPageCountField','fields'],['InsertTitleField','fields'],
        ['InsertDateField','fields'],['InsertFootnote','footnotes'],['InsertEndnote','endnotes']]){
        const count=await read({read:kind});
        await control(id).click();
        await until(()=>read({read:kind}),value=>value===count+1,id+' should add a document reference');
        if(kind==='footnotes'){
          await group('Home');await control('Undo').click();
          await until(()=>read({read:kind}),value=>value===count,'Undo footnote before inserting an endnote');
          await group('References');
        }
      }
      console.log('Docs verified page, title and date fields, footnotes and endnotes.');
    }else{
      const cellText=address=>read({read:'text',address});
      const entry=frame.getByLabel('Cell value or formula');
      async function enter(address,value){
        await cell(address);await entry.fill(value);await entry.press('Enter');
        await until(()=>cellText(address),text=>text===value,'Enter '+address);
      }
      await enter('K8','13');
      await control('Undo').click();
      await until(()=>cellText('K8'),text=>text==='','Undo a formula-bar edit');
      await control('Redo').click();
      await until(()=>cellText('K8'),text=>text==='13','Redo a formula-bar edit');
      for(const [id,address,value] of [['InsertRowsBefore','K9','13'],['DeleteRows','K8','13'],
        ['InsertColumnsBefore','L8','13'],['DeleteColumns','K8','13']]){
        await cell('K8');await control(id).click();
        await until(()=>cellText(address),text=>text===value,id+' should move the selected data');
      }
      await enter('K9','6');await enter('K10','27');
      await cell('K8:K10');await control('SortAscending').click();
      await until(()=>cellText('K8'),text=>text==='6','Sort ascending');
      await group('Data');await cell('K8:K10');await control('SortDescending').click();
      await until(()=>cellText('K8'),text=>text==='27','Sort descending');
      await enter('K7','Order total');
      await cell('K7:K10');
      await control('DataFilterAutoFilter').click();
      await page.getByRole('button',{name:'Save',exact:true}).click();
      await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
      const filterRange=await page.evaluate(async file=>{
        const zip=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name===file)));
        const xml=await (await zip.read('xl/worksheets/sheet1.xml',4000000)).text();
        return new DOMParser().parseFromString(xml,'application/xml').getElementsByTagNameNS('*','autoFilter')[0]?.getAttribute('ref');
      },file);
      assert.equal(filterRange,'K7:K10','AutoFilter must save the selected range with its header');
      await cell('P8');await entry.fill('=RAND()');await entry.press('Enter');
      const random=()=>read({read:'number',address:'P8'});
      const previous=await until(random,value=>value>0 && value<1,'Set a volatile formula');
      await group('Formulas');await control('Calculate').click();
      await until(random,value=>value>0 && value<1 && value!==previous,'Recalculate must refresh volatile formulas');
      console.log('Sheets saved the selected AutoFilter range and recalculated a volatile formula.');
      await group('Home');
      for(const expected of [true,false]){
        await cell('M8:N9');await control('ToggleMergeCells').click();
        await until(()=>read({read:'merged',address:'M8:N9'}),merged=>merged===expected,'Merge and unmerge cells');
      }
      console.log('Sheets verified row and column insertion and deletion, sorting and cell merging.');
      await group('View');
      // Calc has both an application-wide grid setting and a per-sheet switch.
      // Measure the actual grid in an empty region of the selected worksheet.
      async function gridInk(){
        const bounds=await canvas.boundingBox();
        const clip={x:Math.floor(bounds.x+bounds.width*.7),y:Math.floor(bounds.y+bounds.height*.55),width:100,height:80};
        const png=await page.screenshot({clip});
        return page.evaluate(async data=>{
          const img=new Image();img.src='data:image/png;base64,'+data;await img.decode();
          const sample=document.createElement('canvas');sample.width=img.width;sample.height=img.height;
          const ctx=sample.getContext('2d');ctx.drawImage(img,0,0);
          const pixels=ctx.getImageData(0,0,img.width,img.height).data;
          let ink=0;
          for(let i=0;i<pixels.length;i+=4){
            if(pixels[i]>12)ink++;
          }
          return ink;
        },png.toString('base64'));
      }
      const gridBefore=await gridInk();
      await control('ToggleSheetGrid').click();
      await until(gridInk,ink=>Math.abs(ink-gridBefore)>50,'Grid lines should visibly toggle');
      await control('ToggleSheetGrid').click();
      await until(gridInk,ink=>ink===gridBefore,'Grid lines should be restored');
      const headers=()=>read({read:'view',property:'HasColumnRowHeaders'});
      const initial=await headers();
      for(const expected of [!initial,initial]){
        await control('ViewRowColumnHeaders').click();
        await until(headers,value=>value===expected,'Show and hide worksheet headers');
      }
      const highlighting=()=>read({read:'view',property:'IsValueHighlightingEnabled'});
      const highlighted=await highlighting();
      for(const expected of [!highlighted,highlighted]){
        await control('ViewValueHighlighting').click();
        await until(highlighting,value=>value===expected,'Toggle value highlighting');
      }
      for(const visible of [false,true]){
        await control('InputLineVisible').click();
        assert.equal(await frame.locator('#formula-strip').isVisible(),visible);
        assert.equal(await control('InputLineVisible').getAttribute('aria-pressed'),String(visible));
      }
    }
    await group('View');
    const zoom=frame.getByRole('combobox',{name:'Zoom',exact:true});
    const view=property=>read({read:'view',property});
    for(const value of ['75','125',...(writer?['width','page']:[]),'100']){
      await zoom.selectOption(value);
      if(value==='width' || value==='page')await until(()=>view('ZoomType'),type=>type===(value==='width'?1:2),'Fit document '+value);
      else await until(()=>view('ZoomValue'),percent=>percent===Number(value),'Apply '+value+'% zoom');
    }
    for(const [id,expected] of [['ZoomPageWidth',1],['ZoomPage',2]]){
      await control(id).click();
      await until(()=>view('ZoomType'),type=>type===expected,id+' should apply the requested page fit');
    }
    await zoom.selectOption('100');await until(()=>view('ZoomValue'),percent=>percent===100,'Return to 100% zoom');
    await frame.getByLabel('More tool groups',{exact:true}).selectOption('Print');await ready();
    for(const [id,direction] of [['ZoomPlus',1],['ZoomMinus',-1]]){
      const before=await view('ZoomValue');await control(id).click();
      await until(()=>view('ZoomValue'),percent=>(percent-before)*direction>0,id+' should change magnification');
    }
    if(writer){
      for(const [id,atStart] of [['GoToEndOfDoc',false],['GoToStartOfDoc',true]]){
        await control(id).click();
        await until(()=>read({read:'cursor'}),offset=>atStart?offset===0:offset>0,id+' should move the insertion point');
      }
    }
    await group('View');
    await control('PrintPreview').click();
    const preview=page.getByRole('dialog',{name:'Print preview'});
    await preview.waitFor();
    assert.match(await preview.locator('iframe').getAttribute('src'),/^blob:/);
    await preview.getByRole('button',{name:'Close',exact:true}).click();
    await group('Home');
    if(!writer)await cell('B2');
    await apply('Bold','CharWeight');
    console.log(section+' resumed editing after print preview.');
    if(!writer){
      await frame.getByLabel('More tool groups',{exact:true}).selectOption('Form');await ready();
      await control('Validation').click();
      const rule=frame.getByRole('dialog',{name:'Data validation'});
      await rule.getByLabel('Allow',{exact:true}).selectOption('LIST');
      await rule.getByLabel('List or cell range',{exact:true}).fill('"Open";"Closed"');
      await rule.getByRole('button',{name:'Apply rule'}).click();await rule.waitFor({state:'hidden'});
      await control('Validation').click();await rule.waitFor();
      assert.equal(await rule.getByLabel('Allow',{exact:true}).inputValue(),'LIST');
      await rule.getByRole('button',{name:'Cancel'}).click();
    }
    await checkReviewFiles(page,section);
    if(writer)await checkDocumentFields(page);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
}

async function checkDocumentFields(page){
  const fields={
    InsertContentControl:'richText',InsertPlainTextContentControl:'text',InsertCheckboxContentControl:'checkbox',
    InsertDropdownContentControl:'dropDownList',InsertComboBoxContentControl:'comboBox',InsertDateContentControl:'date',
    InsertPictureContentControl:'picture'
  };
  const button=name=>page.getByRole('button',{name,exact:true});
  const frame=page.frameLocator('.office-frame');
  const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
  await button('Save').click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  await button('Back to files').click();
  const bytes=await page.evaluate(async ids=>{
    const body=ids.map(id=>'<p>'+id+'</p>').join('');
    return Array.from(new Uint8Array(await wordPackage({content:{html:body}}).arrayBuffer()));
  },Object.keys(fields));
  const chooser=page.waitForEvent('filechooser');await button('Import DOCX').click();
  await(await chooser).setFiles({name:'Interactive fields.docx',mimeType:'application/octet-stream',buffer:Buffer.from(bytes)});
  await ready();await frame.getByLabel('More tool groups',{exact:true}).selectOption('Form');await ready();
  const engine=await (await page.locator('.office-frame').elementHandle()).contentFrame();
  for(const id of Object.keys(fields)){
    // Select a distinct fixture paragraph for each native content-control type.
    const selected=await engine.evaluate(marker=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>reject(Error('Writer did not select the field marker')),5000);
      function receive(e){if(e.data.kind!=='toolbar-result-probe')return;
        clearTimeout(timer);officeThread.removeEventListener('message',receive);resolve(e.data.value);}
      officeThread.addEventListener('message',receive);officeThread.postMessage({kind:'toolbar-result-probe',marker});
    }),id);
    assert.ok(selected,'Select '+id);
    await frame.locator('#commands [data-command=".uno:'+id+'"]').click();
    if(id==='InsertCheckboxContentControl'){
      await frame.locator('#commands [data-command=".uno:ContentControlProperties"]').click();
      const dialog=frame.locator('#qtcanvas[aria-label="Content Control Properties dialog"]');
      await dialog.waitFor();
      // Native dialogs announce their title before their content has finished painting.
      await dialog.focus();
      for(let attempt=0;attempt<4 && await dialog.count();attempt++){
        await page.keyboard.press('Escape');
        await dialog.waitFor({state:'hidden',timeout:750}).catch(()=>{});
      }
      assert.equal(await dialog.count(),0,'Escape should close the field properties dialog');
    }
  }
  await button('Save').click();
  await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  const types=await page.evaluate(async()=>{
    const pkg=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name==='Interactive fields')));
    const xml=new DOMParser().parseFromString(await(await pkg.read('word/document.xml',4000000)).text(),'application/xml');
    return Array.from(xml.getElementsByTagNameNS('*','sdtPr'),el=>{
      const tags=Array.from(el.children,child=>child.localName);
      return tags.find(tag=>['text','checkbox','dropDownList','comboBox','date','picture'].includes(tag)) || 'richText';
    });
  });
  assert.deepEqual(types,Object.values(fields),'Every inserted control should retain its type in the saved DOCX');
  console.log('Docs saved seven editable Office content-control types.');
}

async function checkReviewFiles(page,section) {
  const writer=section==='Docs';
  const button=(root,name)=>root.getByRole('button',{name,exact:true});
  const frame=page.frameLocator('.office-frame');
  const ready=()=>frame.locator('#commands[aria-busy=false]').waitFor({timeout:90000});
  const command=id=>frame.locator('#commands [data-command=".uno:'+id+'"]');
  const save=async()=>{
    await button(page,'Save').click();
    await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved');
  };
  async function choose(trigger,name,buffer){
    const pending=page.waitForEvent('filechooser');
    await trigger.click();await(await pending).setFiles({name,mimeType:'application/octet-stream',buffer});
  }
  const base=Buffer.from(await page.evaluate(async writer=>{
    const pkg=writer?wordPackage({content:'Original text'}):excelPackage({content:[['Original text']]});
    return Array.from(new Uint8Array(await pkg.arrayBuffer()));
  },writer));
  const ext=writer?'docx':'xlsx';
  await save();await button(page,'Back to files').click();
  async function open(name){
    await choose(button(page,writer?'Import DOCX':'Import XLSX'),name+'.'+ext,base);await ready();
    await frame.getByRole('tab',{name:'Review',exact:true}).click();await ready();
  }
  async function changeText(text){
    if(writer){
      await frame.locator('#qtcanvas').focus();await page.keyboard.press('Control+End');await page.keyboard.type(text);
    }else{
      const input=frame.getByLabel('Cell address');await input.fill('B1');await input.press('Enter');
      const formula=frame.getByLabel('Cell value or formula');await formula.fill(text);await formula.press('Enter');
    }
  }
  async function dismissReviewPanel(){
    const panel=frame.locator('canvas[aria-label="Manage Changes dialog"]');
    if(await panel.count()){
      await panel.focus();await page.keyboard.press('Escape');await panel.waitFor({state:'hidden'});
    }
  }
  async function exportRevision(){
    await page.getByLabel('Export format',{exact:true}).selectOption(writer?'odt':'ods');
    const pending=page.waitForEvent('download');await button(page,'Export').click();
    const stream=await(await pending).createReadStream(),parts=[];for await(const part of stream)parts.push(part);
    return Buffer.concat(parts);
  }
  async function readRevision(buffer){
    return page.evaluate(async bytes=>{
      const zip=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
      const doc=new DOMParser().parseFromString(await(await zip.read('content.xml',2000000)).text(),'application/xml');
      const track=doc.getElementsByTagNameNS('*','tracked-changes')[0];
      return {count:track?.children.length || 0,text:doc.getElementsByTagNameNS('*','body')[0]?.textContent || ''};
    },Array.from(buffer));
  }
  await open('Review source');
  const recordChanges=command(writer?'TrackChanges':'TraceChangeMode');
  await recordChanges.click();
  await recordChanges.and(frame.locator('[aria-pressed="true"]')).waitFor();
  await changeText('Tracked insertion');
  const tracked=await exportRevision();
  assert.ok((await readRevision(tracked)).count>0,'Record Changes should create a revision');
  await save();await button(page,'Back to files').click();
  await open('Merge target');
  await choose(command('MergeDocuments'),'Revisions.'+(writer?'odt':'ods'),tracked);
  await frame.locator('#editor-feedback').filter({hasText:'Merge finished.'}).waitFor();
  // Native review panels can open as a result of processing the chosen file.
  await frame.getByRole('tab',{name:'Home',exact:true}).click();await ready();
  const merged=await readRevision(await exportRevision());
  assert.ok(merged.count>0 && merged.text.includes('Tracked insertion'),'Merge should import the source revisions');
  if(writer){
    await dismissReviewPanel();
    await frame.getByRole('tab',{name:'Review',exact:true}).click();await ready();
    await command('RejectAllTrackedChanges').click();
    const result=await readRevision(await exportRevision());
    assert.equal(result.count,0,'Reject all should clear the revision list');
    assert.ok(result.text.includes('Original text') && !result.text.includes('Tracked insertion'),'Reject all should restore the original text');
  }
  await save();await button(page,'Back to files').click();
  await open('Compare target');
  await changeText('Comparison insertion');
  await choose(command('CompareDocuments'),'Original.'+ext,base);
  await frame.locator('#editor-feedback').filter({hasText:'Comparison finished.'}).waitFor();
  await frame.getByRole('tab',{name:'Home',exact:true}).click();await ready();
  const compared=await readRevision(await exportRevision());
  assert.ok(compared.count>0 && compared.text.includes('Comparison insertion'),'Compare should record differences');
  if(writer){
    await frame.getByRole('tab',{name:'Review',exact:true}).click();await ready();
    await command('AcceptAllTrackedChanges').click();
    const result=await readRevision(await exportRevision());
    assert.equal(result.count,0,'Accept all should clear the revision list');
    assert.ok(result.text.includes('Comparison insertion'),'Accept all should retain the compared edit');
  }
  console.log(section+' recorded, merged and compared document revisions in exported files.');
}

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const handler=createWorkspaceHandler({apiKey:'',models:[]});
  const source=readFileSync('office/thread.js','utf8');
  assert.ok(source.includes(hook));
  const server=createServer((req,res)=>{
    if(req.url!=='/office/thread.js')return handler(req,res);
    res.setHeader('Content-Type','text/javascript');res.end(source.replace(hook,()=>inspect+'\n'+hook));
  });
  await new Promise((resolve,reject)=>server.once('error',reject).listen(0,'127.0.0.1',resolve));
  let browser;
  try{
    browser=process.argv.includes('--webkit') ? await webkit.launch() :
      await chromium.launch({executablePath:process.env.CHROME_PATH||undefined});
    const sectionName=process.argv.slice(2).find(arg=>!arg.startsWith('--'));
    const sections=sectionName?[sectionName]:['Docs','Sheets'];
    const failures=[];
    for(const section of sections){
      try{
        const origin='http://127.0.0.1:'+server.address().port;
        await check(browser,origin,section,true);
        if(!process.argv.includes('--shortcuts-only'))await check(browser,origin,section);
      }
      catch(error){console.error(section,error);failures.push(section);}
    }
    assert.equal(failures.length,0,failures.join(', ')+' ribbon checks failed');
  }finally{await browser?.close();server.closeAllConnections();server.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
