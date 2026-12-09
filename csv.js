function importCsvDialog(title, instructions, sample, prepare, {action='Import',preserveWhitespace=false}={}) {
  const dialog = $('file-action-dialog'), body = $('file-action-body');
  $('file-action-title').textContent = title;
  const form = element('form');
  const picker = field('CSV file', 'input', '', form);
  picker.type = 'file'; picker.accept = '.csv,text/csv'; picker.required = true;
  const status = element('p'); status.setAttribute('role','status');
  const submit = element('button',action,'primary'); submit.disabled = true;
  const template = button('Download example CSV', () => chartExportCsv(title+' example',sample));
  template.type = 'button';
  form.append(element('p',instructions),template,status,submit);
  body.replaceChildren(form); dialog.showModal();
  let commit;
  picker.onchange = async () => {
    const file = picker.files[0];
    commit = null; submit.disabled = true; status.textContent = '';
    if (!file) return;
    try {
      if (file.size > 2*1024*1024) throw Error('Choose a CSV under 2 MB.');
      const [header,...rows] = parseCSV(await file.text());
      if (file !== picker.files[0]) return;
      const keys = header.map(h=>h.trim().toLowerCase());
      if (new Set(keys).size !== keys.length) throw Error('Each column needs a unique heading.');
      const records = rows.filter(row=>row.some(cell=>cell.trim())).map(row=>{
        if (row.length > keys.length) throw Error('A row has more values than column headings.');
        return Object.fromEntries(keys.map((key,i)=>{
          const value=row[i] ?? '';
          return [key,preserveWhitespace ? value : value.trim()];
        }));
      });
      if (!records.length) throw Error('Add at least one row below the headings.');
      commit = prepare(records);
      status.textContent = records.length+' row'+(records.length===1?'':'s')+' ready.';
      submit.disabled = false;
    } catch(error) { if (file === picker.files[0]) status.textContent=error.message; }
  };
  form.onsubmit = async event => {
    event.preventDefault();
    if (!commit || submit.disabled) return;
    picker.disabled = submit.disabled = true;
    try { await commit(); if(form.isConnected && dialog.open)dialog.close(); }
    catch(error) {status.textContent=error.message;}
    finally {picker.disabled = submit.disabled = false;}
  };
}

async function saveImportedWorksheet(name,matrix) {
  const library=await chartLibrary('workbook'),book=library.utils.book_new();
  library.utils.book_append_sheet(book,library.utils.aoa_to_sheet(matrix),'Data');
  const blob=new Blob([library.write(book,{type:'array',bookType:'xlsx'})]);
  const file=create('Sheet',name);
  file.officeExtension='xlsx';
  const saved=await commitOfficeBlob(file,undefined,blob);
  if(window.betaAccount)await betaFlush();
  return saved;
}

function combineCsvWorksheets() {
  const dialog=$('file-action-dialog'),form=element('form');
  $('file-action-title').textContent='Combine CSV files';
  const picker=field('CSV files','input','',form);
  picker.type='file';picker.accept='.csv,text/csv';picker.multiple=true;picker.required=true;
  const name=field('Workbook name','input','Combined data',form);
  name.required=true;
  const numbers=field('Convert plain numbers','input','',form);
  numbers.type='checkbox';numbers.checked=true;
  const status=element('p');status.setAttribute('role','status');
  const submit=element('button','Create workbook','primary');
  form.append(element('p','Rows are matched by column heading. Missing values stay blank and leading zeros are preserved.'),status,submit);
  $('file-action-body').replaceChildren(form);dialog.showModal();
  form.onsubmit=async event=>{
    event.preventDefault();
    if(submit.disabled)return;
    const sources=Array.from(picker.files),title=name.value.trim(),convert=numbers.checked;
    if(!title){name.focus();return;}
    if(sources.length<2){status.textContent='Choose at least two CSV files.';return;}
    submit.disabled=picker.disabled=name.disabled=numbers.disabled=true;
    try {
      const columns=new Map(),rows=[];
      if(sources.reduce((total,source)=>total+source.size,0)>8*1024*1024)throw Error('Choose files totaling up to 8 MB.');
      for(const source of sources){
        try {
          const [header,...data]=parseCSV(await source.text());
          const keys=header.map(cell=>cell.trim().toLowerCase());
          if(keys.includes('') || new Set(keys).size!==keys.length)throw Error('Each column needs a unique, nonempty heading.');
          const positions=keys.map((key,i)=>{
            if(!columns.has(key))columns.set(key,{index:columns.size,label:header[i].trim()});
            return columns.get(key).index;
          });
          if(columns.size>16384 || (1+rows.length+data.length)*columns.size>2000000)
            throw Error('The combined worksheet exceeds the import size limit.');
          for(const values of data){
            if(values.length>header.length)throw Error('A row has more values than headings.');
            if(values.every(value=>value===''))continue;
            const row=[];
            values.forEach((value,i)=>{
              // Keep identifiers, formulas, and numbers beyond Excel precision as text.
              const plain=convert && /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value) && value.replace(/\D/g,'').length<=15;
              if(value!=='')row[positions[i]]=plain?Number(value):value;
            });
            rows.push(row);
          }
        } catch(error){throw Error(source.name+' — '+error.message);}
      }
      if(!rows.length)throw Error('The files contain headings only.');
      if(rows.length>=1048576)throw Error('The data exceeds the Excel worksheet row limit.');
      if(!dialog.open || !form.isConnected)return;
      const saved=await saveImportedWorksheet(title,[[...columns.values()].map(column=>column.label),...rows]);
      if(dialog.open && form.isConnected){dialog.close();openWorkspaceFile(saved);}
    } catch(error){status.textContent=error.message;}
    finally {submit.disabled=picker.disabled=name.disabled=numbers.disabled=false;}
  };
}

function importJsonWorksheet() {
  const picker=element('input');
  picker.type='file';picker.accept='.json,.jsonl,.ndjson,application/json';
  picker.onchange=async()=>{
    const source=picker.files[0];
    if (!source) return;
    try {
      if (source.size>4*1024*1024) throw Error('Choose a JSON file up to 4 MB.');
      const text=(await source.text()).replace(/^\uFEFF/,'');
      const records=/\.(jsonl|ndjson)$/i.test(source.name)
        ? text.split(/\r?\n/).filter(line=>line.trim()).map(line=>JSON.parse(line))
        : JSON.parse(text);
      const matrix=jsonRecordMatrix(records);
      if (!matrix[0].length) throw Error('The records need at least one field.');
      const saved=await saveImportedWorksheet(source.name.replace(/\.[^.]+$/,'') || 'Imported data',matrix);
      openWorkspaceFile(saved);
    } catch(error){workspaceAlert(error instanceof SyntaxError?'The file contains invalid JSON.':error.message);}
  };
  picker.click();
}

async function exportWorksheetCsv(file) {
  try {
    if (file.responseSourceForm) return chartExportCsv(file.name,await linkedFormRows(file));
    const lib=await chartLibrary('workbook');
    const blob=file.officeBlob ? await savedOfficeBlob(file) : excelPackage(file);
    if(blob.size>24*1024*1024)throw Error('Choose a workbook under 24 MB.');
    const book=lib.read(await blob.arrayBuffer(),{type:'array',dense:true});
    const names=book.SheetNames.filter((name,i)=>!book.Workbook?.Sheets?.[i]?.Hidden && book.Sheets[name] && !book.Sheets[name]['!type']);
    if (!names.length) throw Error('This workbook has no visible worksheets to export.');
    function download(name) {
      const sheet=book.Sheets[name],range=lib.utils.decode_range(sheet['!ref'] || 'A1');
      if ((range.e.r+1)*(range.e.c+1)>2000000) throw Error('Open the workbook and export the active sheet for this large range.');
      const rows=lib.utils.sheet_to_json(sheet,{header:1,range:{s:{r:0,c:0},e:range.e},raw:false,blankrows:true,defval:''});
      // SheetJS returns [] for a completely empty row. Preserve the column count
      // so downstream importers retain the row and every column stays aligned.
      for (const row of rows) while (row.length<=range.e.c) row.push('');
      chartExportCsv(names.length===1?file.name:file.name+' - '+name,rows);
    }
    if (names.length===1) return download(names[0]);
    const dialog=$('file-action-dialog'),form=element('form');
    $('file-action-title').textContent='Export worksheet as CSV';
    const choose=field('Worksheet','select','',form);
    for(const name of names)choose.add(new Option(name,name));
    const status=element('p');status.setAttribute('role','status');
    form.append(status,element('button','Export CSV','primary'));
    $('file-action-body').replaceChildren(form);
    form.onsubmit=event=>{
      event.preventDefault();
      try {download(choose.value);dialog.close();}
      catch(error){status.textContent=error.message;}
    };
    dialog.showModal();
  } catch(error){workspaceAlert(error.message);}
}
