const assert=require('node:assert/strict');
const {createServer}=require('node:http');
const {chromium}=require('playwright');

(async()=>{
  let server,browser;
  try{
    let url=process.env.WORKSPACE_TEST_URL;
    if(!url){
      const {createWorkspaceHandler}=await import('../server.mjs');
      server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
      await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));url='http://127.0.0.1:'+server.address().port;
    }
    browser=await chromium.launch({executablePath:process.env.CHROME_PATH});
    const page=await browser.newPage({viewport:{width:1500,height:980}});page.setDefaultTimeout(18000);
    await page.goto(url);
    const button=(name,scope=page)=>scope.getByRole('button',{name,exact:true});
    const block=Array.from({length:1000},(_,i)=>'Group '+i%10+','+i+'\n').join('');
    await button('Charts',page.locator('#nav')).click();await button('New chart').click();await button('Choose data').click();
    await page.getByLabel('CSV file').setInputFiles({name:'Million records.csv',mimeType:'text/csv',buffer:Buffer.from('Team,Amount\n'+block.repeat(1000))});
    await page.getByLabel('Group by',{exact:true}).selectOption('Team');await page.getByLabel('Value field',{exact:true}).selectOption('Amount');
    await button('Import summary').click();
    await page.getByRole('dialog',{name:'Data source'}).waitFor({state:'hidden'});
    const totals=await page.evaluate(()=>activeEditor.readFile().content.rows.map(r=>Number(r[1])));
    assert.deepEqual(totals,Array.from({length:10},(_,i)=>49500000+i*100000));
    console.log('PASS a million CSV records imported through the Charts dialog; each of ten group totals reconciled.');
    const packages=await page.evaluate(async()=>{
      const results=[];
      for(const kind of ['radar','bubble','combo','waterfall']){
        const visual={kind,title:'Export '+kind,x:'Period',y:'Volume',secondary:'Size',palette:'Studio',format:'Number'};
        const points=[{x:'1',value:10,secondary:4,series:'Actual'},{x:'2',value:-14,secondary:2,series:'Actual'},{x:'3',value:8,secondary:3,series:'Actual'}];
        const item=reportOfficeVisual(visual,points);
        for(const [type,prefix] of [['Slide','ppt'],['Doc','word']]){
          const file=create(type,'Round trip'),zip=await readOfficeArchive(await insertOfficeVisuals(file,[item],nativeExport[type][3](file)));
          const chart=zip.names.find(p=>p.startsWith(prefix+'/charts/') && p.endsWith('.xml'));
          const xml=new DOMParser().parseFromString(await (await zip.read(chart,1e6)).text(),'application/xml');
          const nodes=name=>[...xml.getElementsByTagNameNS('*',name)];
          const embed=zip.names.find(p=>p.endsWith('.xlsx')),lib=await chartLibrary('workbook');
          const wb=lib.read(await (await zip.read(embed,1e6)).arrayBuffer(),{type:'array'});
          const matrix=lib.utils.sheet_to_json(wb.Sheets.Data,{header:1,defval:null});
          const dataOK=item.matrix.every((r,i)=>r.every((v,j)=>v===matrix[i][j]));
          const semantic=kind==='radar'?nodes('radarChart').length===1:kind==='bubble'?nodes('bubbleSize').length===1 && nodes('xVal').length===1:
            kind==='combo'?nodes('lineChart').length===1 && nodes('barChart').length===1 && nodes('valAx').length===2:
            nodes('barChart').length===1 && nodes('grouping')[0].getAttribute('val')==='stacked' && nodes('noFill').length>=2;
          results.push({kind,type,valid:dataOK && semantic && !nodes('parsererror').length});
        }
      }
      return results;
    });
    for(const entry of packages)assert.ok(entry.valid,JSON.stringify(entry));
    console.log('PASS all eight Word and PowerPoint chart packages have the intended chart structure and editable workbook values.');
    const merges=await page.evaluate(async()=>{
      const merged=async(type,contents)=>{
        const work=await Promise.all(contents.map(async content=>portableFile(create(type,'Merge',content))));
        return readOfficeArchive(sharedOfficeBytes(await mergeSharedCopies(...work)));
      };
      const sheets=await merged('Sheet',[
        {worksheets:[{name:'Data',rows:[['Team','Count']]}]},
        {worksheets:[{name:'Data',rows:[['Team','Count'],['W']]}]},
        {worksheets:[{name:'Data',rows:[['Team','Count'],['',9]]}]}
      ]);
      const doc=await merged('Doc',['<p>Alpha</p><p>Beta</p>','<p>Alpha first</p><p>Beta</p>','<p>Alpha</p><p>Beta last</p>'].map(html=>({html})));
      let conflict=false;
      try{await merged('Sheet',[[['A'],[1]],[['A'],[2]],[['A'],[3]]]);}catch(e){conflict=!!e.mergeConflict;}
      return [(await (await sheets.read('xl/worksheets/sheet1.xml',1e6)).text()),await (await doc.read('word/document.xml',1e6)).text(),conflict];
    });
    assert.match(merges[0],/r="A2"[^]*?>W</);assert.match(merges[0],/r="B2"[^]*?><v>9</);
    assert.match(merges[1],/Alpha first/);assert.match(merges[1],/Beta last/);assert.ok(merges[2]);
    console.log('PASS workbook cells and document paragraphs merge inside their Office packages; overlapping cells raise a conflict.');
    await page.goto(url);
    await button('Scout').click();
    async function scout(title,group,measure,csv){
      await page.locator('#assistant-file').setInputFiles({name:title+'.csv',mimeType:'text/csv',buffer:Buffer.from(csv)});
      await page.waitForFunction(()=>assistantAttachments.size===1);
      await page.locator('#assistant-prompt').fill('Build a project named “'+title+'” from the attached CSV. Total '+measure+' by '+group+' with a dashboard, workbook, deck and document.');
      await page.locator('#assistant-send').click();await page.waitForFunction(()=>!assistantRequests.size);
      const result=await page.evaluate(title=>{
        const p=files.find(f=>f.type==='Project' && f.name===title);
        if(!p)return {error:document.getElementById('assistant-status').textContent+' '+document.getElementById('assistant-thread').innerText};
        const children=files.filter(f=>f.parent===p.id),sheet=children.find(f=>f.type==='Sheet');
        return {id:p.id,ids:children.map(f=>f.id).sort(),types:children.map(f=>f.type).sort(),
          summary:sheet.content.worksheets[1].rows,exceptions:sheet.content.worksheets[2].rows.length-1,
          deckChart:children.find(f=>f.type==='Slide').content[1][4].composition[0].chart.matrix,
          reportRows:children.find(f=>f.type==='Chart').content.rows.length,doc:children.find(f=>f.type==='Doc').content.html};
      },title);
      assert.ok(!result.error,result.error);return result;
    }
    for(const [title,g,m] of [['Transit operations','Depot','Boardings'],['Collection survey','Habitat','Specimens']]){
      const csv=g+','+m+'\nNorth,10\n North ,5\nSouth,9\n,7\nSouth,unknown';
      const a=await scout(title,g,m,csv);
      assert.deepEqual(a.types,['Chart','Doc','Sheet','Slide']);assert.equal(a.reportRows,3);assert.equal(a.exceptions,2);
      assert.deepEqual(a.summary.slice(1),[['North',15,2],['South',9,1]]);assert.match(a.doc,/24 total/);
      const b=await scout(title,g,m,csv.replace('North,10','North,14'));
      assert.equal(a.id,b.id);assert.deepEqual(a.ids,b.ids);assert.equal(b.summary[1][1],19);
      assert.deepEqual(b.deckChart[1],['North',19]);assert.match(b.doc,/28 total/);
    }
    console.log('PASS two unrelated Scout projects reconciled dirty CSV inputs and regenerated the same workbook, dashboard, document and deck after a source change.');
  }finally{await browser?.close();if(server){server.closeAllConnections();server.close();}}
})().catch(e=>{console.error(e);process.exitCode=1;});
