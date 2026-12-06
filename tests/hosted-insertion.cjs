const assert = require('node:assert/strict');
const {ready,dismissIntro} = require('./office-session.cjs');

async function verifyHostedInsertion(page) {
  const original = page.viewportSize();
  await page.setViewportSize({width:1800,height:950});
  try {
    for (const [section,name] of [['Docs','Operating plan'],['Sheets','Weekly metrics'],['Slides','Weekly review'],['Drawings','Workflow map']]) {
      await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
      await page.getByRole('button',{name,exact:true}).click();
      const frame=await ready(page);
      await dismissIntro(frame);
      await frame.locator('#Insert-tab-label').click();
      if (section==='Sheets') {
        await frame.locator('button[id^=workspace-equation]:visible').first().click();
        const dialog=page.getByRole('dialog',{name:'Insert equation'});
        await dialog.getByRole('button',{name:'Fraction',exact:true}).click();
        await dialog.locator('output svg').waitFor();
        await dialog.getByRole('button',{name:'Insert',exact:true}).click();
        await dialog.waitFor({state:'hidden'});
        await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Editing…');
        await page.getByRole('button',{name:'Save',exact:true}).click();
        await page.waitForFunction(()=>document.querySelector('.office-status')?.textContent==='Saved to workspace');
        const figure=await page.evaluate(async()=>{
          const file=activeEditor.readFile();
          const id=(await (await betaRequest('/beta/office/open',{method:'POST',body:JSON.stringify({local:file.id})})).json()).id;
          const zip=await readOfficeArchive(await (await betaRequest('/beta/office/'+id+'/file')).blob());
          const picture=zip.names.find(n=>/^xl\/media\/.*\.png$/.test(n));
          if (!picture) return;
          const data=await zip.read(picture,8000000);
          const bitmap=await createImageBitmap(data);
          const c=document.createElement('canvas');c.width=bitmap.width;c.height=bitmap.height;
          const ctx=c.getContext('2d');ctx.drawImage(bitmap,0,0);
          const pixels=ctx.getImageData(0,0,c.width,c.height).data;
          let dark=0,light=0;
          for(let i=0;i<pixels.length;i+=4){if(pixels[i]<65)dark++;if(pixels[i]>180)light++;}
          bitmap.close();
          return {dark,light};
        });
        assert.ok(figure?.dark>50 && figure.light>10,'Expected a readable fraction embedded in the saved XLSX');
      } else {
        if (section==='Docs') {
          await frame.evaluate(()=>app.map.sendUnoCommand('.uno:InsertAnnotation',{Text:{type:'string',value:'Review this equation'}}));
          const card=frame.locator('.cool-annotation-content-wrapper:visible').filter({hasText:'Review this equation'}).first();
          await card.waitFor();
          assert.deepEqual(await card.evaluate(el=>[getComputedStyle(el).backgroundColor,getComputedStyle(el).color]),
            ['rgb(41, 41, 41)','rgb(243, 243, 243)']);
          await page.keyboard.press('Escape');
          if(!await frame.locator('button[id^=insert-insert-objects-star-math]:visible').count()) await frame.locator('#Insert-tab-label').click();
        }
        const equation=frame.locator(section==='Docs'?'button[id^=insert-insert-objects-star-math]:visible':'button[id^=workspace-equation]:visible').first();
        await equation.click();
        if(section!=='Docs') await frame.getByText('Edit Object',{exact:true}).first().click();
        await frame.getByText('Element categories',{exact:true}).first().waitFor();
        await page.keyboard.press('Escape');
      }
      await page.getByRole('button',{name:'Back to files',exact:true}).click();
    }
    for (const [section,name,part,tableName,rowName,cellName] of [
      ['Docs','Operating plan','word/document.xml','tbl','tr','tc'],
      ['Slides','Weekly review','ppt/slides/slide1.xml','tbl','tr','tc'],
      ['Drawings','Workflow map','content.xml','table','table-row','table-cell']
    ]) {
      await page.locator('#nav').getByRole('button',{name:section,exact:true}).click();
      await page.getByRole('button',{name,exact:true}).click();
      const frame=await ready(page);
      await dismissIntro(frame);
      await frame.locator('#Insert-tab-label').click();
      await frame.locator('button[id^="insert-insert-table"]:visible').first().click();
      await frame.getByRole('gridcell',{name:'3x2',exact:true}).click();
      await page.getByText('Editing…',{exact:true}).waitFor();
      await page.getByRole('button',{name:'Save',exact:true}).click();
      await page.getByText('Saved to workspace',{exact:true}).waitFor();
      const tables=await page.evaluate(async ({part,tableName,rowName,cellName})=>{
        const file=activeEditor.readFile();
        const id=(await (await betaRequest('/beta/office/open',{method:'POST',body:JSON.stringify({local:file.id})})).json()).id;
        const zip=await readOfficeArchive(await (await betaRequest('/beta/office/'+id+'/file')).blob());
        const xml=new DOMParser().parseFromString(await (await zip.read(part,4000000)).text(),'application/xml');
        if(part==='word/document.xml' && !xml.documentElement.textContent.includes('List objectives'))
          throw Error('Inserting the table removed the original paragraph.');
        return [...xml.getElementsByTagNameNS('*',tableName)].map(table=>
          [...table.getElementsByTagNameNS('*',rowName)].map(row=>row.getElementsByTagNameNS('*',cellName).length));
      },{part,tableName,rowName,cellName});
      assert.ok(tables.some(rows=>rows.join(',')==='2,2,2'),section+' collaborative table dimensions');
      await page.getByRole('button',{name:'Back to files',exact:true}).click();
    }
  } finally {if(original)await page.setViewportSize(original);}
}
module.exports={verifyHostedInsertion};
