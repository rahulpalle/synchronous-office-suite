const assert = require('node:assert/strict');
const {createServer} = require('node:http');
const {chromium,webkit} = require('playwright');

(async()=>{
  const {createWorkspaceHandler}=await import('../server.mjs');
  const server=createServer(createWorkspaceHandler({apiKey:'',models:[]}));
  await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
  let browser;
  try {
    browser=process.argv.includes('--webkit')?await webkit.launch():await chromium.launch({executablePath:process.env.CHROME_PATH || undefined});
    const page=await browser.newPage();
    await page.goto(process.env.WORKSPACE_TEST_URL || 'http://127.0.0.1:'+server.address().port);
    await page.evaluate(async()=>{
      const file=create('Doc','Invitations');
      const archive=await readOfficeArchive(wordPackage(file));
      const parts={};
      for(const name of archive.names) parts[name]=new Uint8Array(await (await archive.read(name,1000000)).arrayBuffer());
      const enc=new TextEncoder();
      const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      parts['word/document.xml']=enc.encode('<w:document xmlns:w="'+ns+'"><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hello {{Na</w:t></w:r><w:r><w:t>me}}! {{Name}}</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{Address}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>');
      parts['word/header1.xml']=enc.encode('<w:hdr xmlns:w="'+ns+'"><w:p><w:r><w:t>{{Name}} / </w:t></w:r>'+
        '<w:fldSimple w:instr=" MERGEFIELD &quot;Name&quot; "><w:r><w:rPr><w:i/></w:rPr><w:t>cached</w:t></w:r></w:fldSimple>'+
        '<w:r><w:t> / </w:t><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> MERGE</w:instrText></w:r>'+
        '<w:r><w:instrText>FIELD Address \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'+
        '<w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r><w:r><w:t> address</w:t><w:fldChar w:fldCharType="end"/><w:t>!</w:t></w:r>'+
        '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>IF </w:instrText></w:r>'+
        '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> MERGEFIELD Name </w:instrText><w:fldChar w:fldCharType="end"/></w:r>'+
        '<w:r><w:instrText> = "A &amp; B" "First" "Other" </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>stale</w:t><w:fldChar w:fldCharType="end"/></w:r>'+
        '<w:fldSimple w:instr="MERGEFIELD Name \\* Upper"><w:r><w:t>cached</w:t></w:r></w:fldSimple>'+
        '<w:fldSimple w:instr="MERGEFIELD Cost \\# &quot;#,##0.00;(#,##0.00)&quot;"><w:r><w:t>0</w:t></w:r></w:fldSimple>'+
        '<w:fldSimple w:instr="MERGEFIELD Date \\@ &quot;dddd, MMMM d, yyyy HH:mm&quot;"><w:r><w:t>date</w:t></w:r></w:fldSimple>'+
        '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:hdr>');
      await commitOfficeBlob(file,undefined,writeStoredZip(parts));
      navigate('Sheets');
    });
    const button=name=>page.getByRole('button',{name,exact:true});
    await page.locator('#nav').getByRole('button',{name:'Docs',exact:true}).click();
    await button('Actions for Invitations').click();await button('Mail merge').click();
    const dialog=page.locator('#file-action-dialog');
    const csv=dialog.getByLabel('CSV file');
    const upload=text=>csv.setInputFiles({name:'addresses.csv',mimeType:'text/csv',buffer:Buffer.from(text)});
    const submit=button('Download merged documents');
    await upload('name\nAda');
    await dialog.getByText('Missing CSV column: Address').waitFor();
    assert.equal(await submit.isDisabled(),true);
    await upload('NAME,Address,Cost,Date\n"A & B","Floor 1\nRoom 2",1234.5,2026-12-07T15:03\n"Lee, Jo","{{Name}}",-25,2024-02-29');
    const [download]=await Promise.all([page.waitForEvent('download'),submit.click()]);
    const stream=await download.createReadStream(),chunks=[];
    for await(const chunk of stream)chunks.push(chunk);
    const result=await page.evaluate(async bytes=>{
      const zip=await readOfficeArchive(new Blob([new Uint8Array(bytes)]));
      const contents=[];
      for(const name of zip.names) {
        const doc=await readOfficeArchive(await zip.read(name,1000000));
        const xml=new DOMParser().parseFromString(await (await doc.read('word/document.xml',1000000)).text(),'application/xml');
        const header=new DOMParser().parseFromString(await (await doc.read('word/header1.xml',1000000)).text(),'application/xml');
        if(header.getElementsByTagNameNS('*','fldChar').length || header.getElementsByTagNameNS('*','instrText').length ||
          header.getElementsByTagNameNS('*','fldSimple').length!==1 || header.getElementsByTagNameNS('*','b').length!==1 ||
          header.getElementsByTagNameNS('*','i').length!==1)throw Error('Unexpected field codes or lost result formatting.');
        contents.push([name,xml.documentElement.textContent,header.documentElement.textContent,
          xml.getElementsByTagNameNS('*','br').length,xml.getElementsByTagNameNS('*','b').length]);
      }
      const source=await readOfficeArchive(await savedOfficeBlob(files.find(f=>f.name==='Invitations')));
      return {contents,source:await (await source.read('word/header1.xml',1000000)).text()};
    },Array.from(Buffer.concat(chunks)));
    assert.deepEqual(result.contents,[
      ['Invitations 1.docx','Hello A & B! A & BFloor 1Room 2','A & B / A & B / Floor 1Room 2!FirstA & B1,234.50Monday, December 7, 2026 15:031',1,1],
      ['Invitations 2.docx','Hello Lee, Jo! Lee, Jo{{Name}}','Lee, Jo / Lee, Jo / {{Name}}!OtherLEE, JO(25.00)Thursday, February 29, 2024 00:001',0,1]
    ]);
    assert.match(result.source,/\{\{Name\}\}/);
    console.log('Verified two merged DOCX files with native Word fields, split instructions, typed placeholders, original formatting and retained page fields.');
  } finally { await browser?.close();server.closeAllConnections();server.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
