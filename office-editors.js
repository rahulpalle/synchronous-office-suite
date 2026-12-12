function columnName(index) {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + (n - 1) % 26) + name;
  }
  return name;
}

const cellPattern = /(?:(?:'((?:[^']|'')+)'|([A-Z_][\w.]*))!)?(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)/i;
const wholeReference = new RegExp('^' + cellPattern.source + '$', 'i');
const formulaString = /"(?:[^"]|"")*"/;
const aggregateFunctions = {
  SUM:'Add the numbers in a range.', AVERAGE:'Return the arithmetic mean of a set of numbers.',
  COUNT:'Count the numeric values in a range.', MIN:'Return the smallest number.', MAX:'Return the largest number.'
};
const referencesOrText = new RegExp(formulaString.source + '|' + cellPattern.source,'gi');
const formulaTokens = new RegExp(formulaString.source + '|' + cellPattern.source + '|#REF!|#N/A|[A-Z]+|\\d+(?:\\.\\d*)?|\\.\\d+|[()+*/,:-]|\\s+|.', 'gi');
function spreadsheetError(value) { return typeof value==='string' && (/^#.*[!?]$/.test(value) || value==='#N/A'); }
function lookupMatch(needle,values,mode,direction) {
  if(![0,1,-1,2].includes(mode) || ![1,-1,2,-2].includes(direction))throw '#VALUE!';
  const fold=value=>typeof value==='string'?value.toUpperCase():value;
  const key=fold(needle);
  const compare=value=>{
    const item=fold(value);
    if(typeof item!==typeof key)return typeof item==='number'?-1:1;
    return item<key?-1:item>key?1:0;
  };
  if(Math.abs(direction)===2){
    if(mode===2)throw '#VALUE!';
    let lo=0,hi=values.length-1,best=-1;
    while(lo<=hi){
      const mid=Math.floor((lo+hi)/2),order=compare(values.at(mid));
      if(!order)return mid;
      if(order===mode)best=mid;
      if(order*Math.sign(direction)<0)lo=mid+1;else hi=mid-1;
    }
    return best;
  }
  let best=-1;
  // Evaluate wildcards as tokens so a long pattern cannot cause regex backtracking.
  const pattern=mode===2 && typeof key==='string' ? key.match(/~[~*?]|[\s\S]/g) || [] : undefined;
  function wildcard(value){
    let i=0,j=0,star=-1,retry=0;
    while(i<value.length){
      const token=pattern[j];
      if(token==='*'){star=j++;retry=i;}
      else if(token==='?' || (token?.length===2?token[1]:token)===value[i]){i++;j++;}
      else if(star>=0){j=star+1;i=++retry;}
      else return false;
    }
    while(pattern[j]==='*')j++;
    return j===pattern.length;
  }
  for(let n=0;n<values.length;n++){
    const i=direction===-1?values.length-1-n:n,value=values.at(i),order=compare(value);
    if(pattern ? typeof value==='string' && wildcard(fold(value)) : !order)return i;
    if(mode!==0 && mode!==2 && order===mode && typeof value===typeof key &&
       (best<0 || (mode<0?fold(value)>fold(values.at(best)):fold(value)<fold(values.at(best)))))best=i;
  }
  return best;
}
function referenceSheet(match) {
  return (match[1]?.replace(/''/g,"'") ?? match[2])?.toUpperCase();
}
function evaluateSheet(rows, workbook = [], currentSheet = '') {
  const current = currentSheet.toUpperCase();
  const sources = new Map(workbook.map(sheet => [sheet.name.toUpperCase(),sheet.rows]));
  sources.set(current,rows);
  const results = new Map();
  const active = new Set();
  function coordinates(reference, defaultSheet) {
    const match = wholeReference.exec(reference);
    if (!match) throw '#ERROR!';
    const column = [...match[4].toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0) - 1;
    const row = Number(match[6]) - 1;
    const sheet = referenceSheet(match) ?? defaultSheet;
    if (!sources.has(sheet) || row >= 500 || column >= 50) throw '#REF!';
    return [row,column,sheet];
  }
  // Resolve spill destinations even when another formula references them first.
  const spillChildren=new Map(),spillAnchors=new Map();
  const cellKey=(sheet,r,c)=>sheet+'!'+r+','+c;
  for(const [sheet,grid] of sources){
    grid.forEach((line,r)=>line.forEach((raw,c)=>{
      if(typeof raw!=='string' || raw[0]!=='=')return;
      const shape=lookupSpillShape(raw);
      if(!shape)return;
      const anchor={sheet,r,c,blocked:r+shape.rows>500 || c+shape.cols>50,values:null};
      spillAnchors.set(cellKey(sheet,r,c),anchor);
      if(anchor.blocked)return;
      for(let y=0;y<shape.rows;y++)for(let x=0;x<shape.cols;x++){
        if(!x && !y)continue;
        const key=cellKey(sheet,r+y,c+x),other=spillChildren.get(key);
        if(other){other.anchor.blocked=true;anchor.blocked=true;}
        if(String(grid[r+y]?.[c+x] ?? '')!=='')anchor.blocked=true;
        spillChildren.set(key,{anchor,index:x+y});
      }
    }));
  }
  function cell(row, column, sheet = current) {
    const raw = String(sources.get(sheet)[row]?.[column] ?? '');
    const key=cellKey(sheet,row,column);
    if(!raw){
      const child=spillChildren.get(key);
      if(!child || child.anchor.blocked)return '';
      const {anchor}=child;
      cell(anchor.r,anchor.c,anchor.sheet);
      return anchor.values?.[child.index] ?? '';
    }
    if (!raw.startsWith('=')) return raw;
    if (active.has(key) || active.size >= 256) throw '#CYCLE!';
    if (results.has(key)) return results.get(key);
    active.add(key);
    try {
      const tokens = (raw.slice(1).match(formulaTokens) ?? []).filter(token => token.trim()).map(token => token[0]==='"'?token:token.toUpperCase());
      if (tokens.length > 512) throw '#ERROR!';
      if (tokens.length === 1 && wholeReference.test(tokens[0])) {
        const referenced = cell(...coordinates(tokens[0],sheet));
        results.set(key,referenced || '0');
        return results.get(key);
      }
      let index = 0;
      const peek = () => tokens[index];
      function expect(token) {
        if (tokens[index++] !== token) throw '#ERROR!';
      }
      function argumentEnd(start) {
        let depth=0,pos=start;
        while(pos<tokens.length){
          const token=tokens[pos];
          if(!depth && (token===',' || token===')'))break;
          if(token==='(')depth++;
          if(token===')')depth--;
          pos++;
        }
        return pos;
      }
      function ifError(){
        expect('(');
        const end=argumentEnd(index);
        let result,failed=false;
        try{result=expression();if(index!==end)throw '#ERROR!';}
        catch(error){
          if(!spreadsheetError(error) || error==='#ERROR!' || error==='#CYCLE!')throw error;
          failed=true;index=end;
        }
        expect(',');
        if(failed)result=expression();else index=argumentEnd(index);
        expect(')');return result;
      }
      function number(value) {
        if (spreadsheetError(value)) throw value;
        const parsed = Number(value);
        if (!Number.isFinite(parsed)) throw '#VALUE!';
        return parsed;
      }
      function aggregate(name) {
        const values = [];
        expect('(');
        do {
          if (wholeReference.test(peek() ?? '') && tokens[index + 1] === ':') {
            const [r1, c1, firstSheet] = coordinates(tokens[index++],sheet);
            expect(':');
            const [r2, c2, lastSheet] = coordinates(tokens[index++],firstSheet);
            if (firstSheet !== lastSheet) throw '#REF!';
            for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
              for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
                const value = cell(r, c, firstSheet);
                if (spreadsheetError(value)) throw value;
                if (value.trim() && Number.isFinite(Number(value))) values.push(Number(value));
              }
            }
          } else if (wholeReference.test(peek() ?? '') && [',',')'].includes(tokens[index + 1])) {
            const value = cell(...coordinates(tokens[index++],sheet));
            if (spreadsheetError(value)) throw value;
            if (value.trim() && Number.isFinite(Number(value))) values.push(Number(value));
          } else values.push(number(expression()));
          if (peek() !== ',') break;
          index++;
        } while (true);
        expect(')');
        if (name === 'COUNT') return values.length;
        if (!values.length) {
          if (name === 'AVERAGE') throw '#DIV/0!';
          return 0;
        }
        if (name === 'MIN') return values.reduce((min, value) => Math.min(min, value));
        if (name === 'MAX') return values.reduce((max, value) => Math.max(max, value));
        const sum = values.reduce((total, value) => total + value, 0);
        return name === 'AVERAGE' ? sum / values.length : sum;
      }
      function scalar(value) {
        if(spreadsheetError(value))throw value;
        return /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)?Number(value):value;
      }
      function vector(matrix=false) {
        const first=tokens[index++];
        let last=first;
        if(peek()===':'){index++;last=tokens[index++];}
        const [r,c,source]=coordinates(first,sheet);
        const [rr,cc,endSheet]=coordinates(last,source);
        if(source!==endSheet || !matrix && r!==rr && c!==cc)throw '#VALUE!';
        const horizontal=c!==cc;
        const length=1+Math.abs(horizontal?cc-c:rr-r);
        const read=(y,x)=>cell(Math.min(r,rr)+y,Math.min(c,cc)+x,source);
        return {length,horizontal,rows:1+Math.abs(r-rr),cols:1+Math.abs(c-cc),read,at:i=>read(horizontal?0:i,horizontal?i:0)};
      }
      function xlookup(){
        expect('(');
        const needle=peek()===','?'':expression();expect(',');
        const search=vector();expect(',');const result=vector(true);
        // The missing-value expression can itself be an error or an expensive
        // formula. Only evaluate it when the search actually misses.
        let missingStart=index,missingEnd=index;
        if(peek()===','){
          missingStart=++index;
          index=argumentEnd(index);
          missingEnd=index;
        }
        const modes=[];
        while(peek()===','){
          index++;
          modes.push([',',')'].includes(peek())?undefined:expression());
        }
        expect(')');
        if(modes.length>2 || search.length!==(search.horizontal?result.cols:result.rows))throw '#VALUE!';
        const values={length:search.length,at:i=>scalar(search.at(i))};
        const found=lookupMatch(needle,values,Number(modes[0]??0),Number(modes[1]??1));
        if(found>=0){
          const width=search.horizontal?result.rows:result.cols;
          const read=i=>result.read(search.horizontal?i:found,search.horizontal?found:i) || '0';
          if(width===1)return scalar(read(0));
          const anchor=spillAnchors.get(key);
          if(!anchor)throw '#VALUE!';
          if(anchor.blocked)throw '#SPILL!';
          anchor.values=Array.from({length:width},(_,i)=>read(i));
          return scalar(anchor.values[0]);
        }
        if(missingStart===missingEnd)throw '#N/A';
        const resume=index;
        index=missingStart;
        const fallback=expression();
        if(index!==missingEnd)throw '#ERROR!';
        index=resume;
        return fallback;
      }
      function factor() {
        const token = tokens[index++];
        if (token === '-' || token === '+') return (token === '-' ? -1 : 1) * factor();
        if (token === '(') {
          const value = expression();
          expect(')');
          return value;
        }
        if (Object.hasOwn(aggregateFunctions,token)) return aggregate(token);
        if (token === 'XLOOKUP') return xlookup();
        if (token === 'IFERROR') return ifError();
        if (token === 'NA'){expect('(');expect(')');throw '#N/A';}
        if (spreadsheetError(token)) throw token;
        if (token?.startsWith('"') && token.length>=2 && token.endsWith('"'))return token.slice(1,-1).replaceAll('""','"');
        if (wholeReference.test(token ?? '')) return scalar(cell(...coordinates(token,sheet)) || '0');
        if (/^(\d|\.)/.test(token ?? '')) return number(token);
        throw '#ERROR!';
      }
      function term() {
        let value = factor();
        while (peek() === '*' || peek() === '/') {
          const operator = tokens[index++];
          const right = number(factor());
          value=number(value);
          if (operator === '/' && !right) throw '#DIV/0!';
          value = operator === '*' ? value * right : value / right;
        }
        return value;
      }
      function expression() {
        let value = term();
        while (peek() === '+' || peek() === '-') {
          const operator = tokens[index++];
          const right = number(term());
          value=number(value);
          value += operator === '+' ? right : -right;
        }
        return value;
      }
      const value = expression();
      if (index !== tokens.length || typeof value==='number' && !Number.isFinite(value)) throw '#ERROR!';
      results.set(key, typeof value==='number'?String(Number(value.toPrecision(15))):value);
    } catch (error) {
      results.set(key, typeof error === 'string' ? error : '#ERROR!');
    } finally {
      active.delete(key);
    }
    return results.get(key);
  }
  const output=rows.map((row,r)=>Array.from(row,(_,c)=>cell(r,c)));
  for(const anchor of spillAnchors.values()){
    if(anchor.sheet!==current || !anchor.values)continue;
    const shape=lookupSpillShape(rows[anchor.r][anchor.c]);
    anchor.values.forEach((value,i)=>{
      if(!i)return;
      const r=anchor.r+(shape.rows>1?i:0),c=anchor.c+(shape.cols>1?i:0);
      (output[r] ||= [])[c]=value;
    });
  }
  return output;
}

function workbookSheets(content) {
  return Array.isArray(content) ? [{ name: 'Sheet 1', rows: content }] : content.worksheets;
}

function sheetEditor(file, host, fileActions) {
  const sheets = workbookSheets(file.content).map(sheet => {
    const width = Math.max(1, ...sheet.rows.map(row => row.length));
    const rows = sheet.rows.length ? sheet.rows : [[]];
    return { ...sheet, styles: structuredClone(sheet.styles ?? {}), rows: rows.map(row => Array.from({ length: width }, (_, index) => row[index] ?? '')) };
  });
  const visibleSheets=()=>sheets.filter(sheet=>!sheet.hidden);
  if(!visibleSheets().length)sheets[0].hidden=false;
  let selected=sheets.indexOf(visibleSheets()[0]);
  let readRows;
  const area = element('div', '', 'worksheet-area');
  const tabs = element('div', '', 'worksheet-tabs');
  const names = element('div', '', 'worksheet-names');
  tabs.setAttribute('role', 'group');
  tabs.setAttribute('aria-label', 'Worksheets');
  function refresh() {
    const visible=visibleSheets();
    const tabButtons = visible.map((sheet, position) => {
      const index=sheets.indexOf(sheet);
      const tab = button(sheet.name, () => {
        if (index === selected) return;
        sheets[selected].rows = readRows();
        selected = index;
        refresh();
        names.children[position].focus();
      });
      tab.setAttribute('aria-pressed', String(index === selected));
      paintWorksheetTab(tab,sheet.tabColor);
      tab.dataset.worksheet=sheet.name;
      tab.toggleAttribute('data-worksheet-movable',visible.length>1);
      tab.ondblclick=()=>renameWorksheet(sheet);
      bindWorksheetMenu(tab,()=>worksheetActions(sheet));
      return tab;
    });
    names.replaceChildren(...tabButtons);
    tabButtons[visible.indexOf(sheets[selected])].scrollIntoView({block:'nearest',inline:'nearest'});
    remove.disabled = visible.length === 1;
    area.replaceChildren();
    readRows = worksheetGrid(sheets[selected].rows, area, sheets[selected].styles ??= {}, fileActions, sheets, sheets[selected].name);
    for(const part of area.children)if(!fileActions || !part.contains(fileActions))part.inert=Boolean(sheets[selected].protected);
    protection.hidden=!sheets[selected].protected;
  }
  const add = ribbonTool('Add worksheet','plus',() => {
    sheets[selected].rows = readRows();
    let number = sheets.length + 1;
    while (sheets.some(sheet => sheet.name.toLowerCase() === ('Sheet ' + number).toLowerCase())) number++;
    sheets.push({ name: 'Sheet ' + number, rows: Array.from({ length: 12 }, () => Array(8).fill('')) });
    selected = sheets.length - 1;
    refresh();
    host.dispatchEvent(new Event('input',{bubbles:true}));
    area.querySelector('.sheet-grid input').focus({preventScroll:true});
  });
  function structureChanged(active) {
    selected=sheets.indexOf(active);
    refresh();
    host.dispatchEvent(new Event('input',{bubbles:true}));
  }
  function worksheetActions(sheet){
    const visible=visibleSheets(),index=visible.indexOf(sheet);
    return [
      {label:'Rename worksheet',action:()=>renameWorksheet(sheet)},
      {label:'Duplicate worksheet',action:()=>duplicateWorksheet(sheet)},
      {label:'Move to workbook…',disabled:visible.length<2,action:()=>transferWorksheet(sheet,'Move')},
      {label:'Copy to workbook…',action:()=>transferWorksheet(sheet,'Copy')},
      {label:'Tab color…',action:()=>colorWorksheet(sheet,false)},
      {label:'Clear tab color',disabled:!sheet.tabColor,action:()=>colorWorksheet(sheet,true)},
      {label:sheet.protected?'Unprotect worksheet':'Protect worksheet',action:()=>toggleProtection(sheet)},
      {label:'Move left',disabled:index===0,action:()=>reorderWorksheet(sheet,visible[index-1],false)},
      {label:'Move right',disabled:index===visible.length-1,action:()=>reorderWorksheet(sheet,visible[index+1],true)},
      {label:'Hide worksheet',disabled:visible.length===1,action:()=>hideWorksheet(sheet)},
      {label:'Unhide worksheets',disabled:visible.length===sheets.length,action:unhideWorksheets},
      {label:'Delete worksheet',disabled:visible.length===1,action:()=>removeWorksheet(sheet)}
    ];
  }
  async function colorWorksheet(sheet,clear){
    const color=clear?null:await chooseWorksheetColor(sheet.tabColor);
    if(!clear && color===null)return;
    sheets[selected].rows=readRows();
    if(clear)delete sheet.tabColor;else sheet.tabColor=color;
    structureChanged(sheets[selected]);
  }
  function toggleProtection(sheet){
    sheets[selected].rows=readRows();
    if(sheet.protected)delete sheet.protected;else sheet.protected=true;
    structureChanged(sheets[selected]);
  }
  async function transferWorksheet(sheet,operation){
    try{
      const plan=await chooseWorksheetTransfer(sheet.name,operation,true);
      if(!plan || !visibleSheets().includes(sheet) || (plan.move && visibleSheets().length<2))return;
      sheets[selected].rows=readRows();
      let dependent=false;
      for(const row of sheet.rows)for(const value of row){
        if(!value.startsWith('='))continue;
        transformReferences(value,match=>{
          const reference=referenceSheet(match);
          dependent ||= Boolean(reference && reference!==sheet.name.toUpperCase());
          return match[0];
        });
      }
      if(dependent)throw Error('Choose a worksheet with self-contained formulas.');
      const worksheets=plan.previous?structuredClone(workbookSheets(plan.previous.content)):[];
      const copy=structuredClone(sheet);
      if(worksheets.some(item=>item.name.toUpperCase()===copy.name.toUpperCase())){
        copy.name=worksheetCopyName(sheet.name,worksheets);
        rewriteSheetReferences([copy],sheet.name,copy.name);
      }
      worksheets.push(copy);
      const target={...plan.record,content:{worksheets},updated:Date.now()};
      if(!save(plan.previous?files.map(file=>file.id===target.id?target:file):[...files,target]))
        throw Error('The destination workbook could not be saved.');
      if(plan.move){
        const active=remainingWorksheet(sheet);rewriteSheetReferences(sheets,sheet.name,null);
        sheets.splice(sheets.indexOf(sheet),1);structureChanged(active);activeEditor.form.requestSubmit();
      }else workspaceAlert('Worksheet copied to '+target.name+'.');
    }catch(error){workspaceAlert(error.message);}
  }
  function remainingWorksheet(sheet){
    const active=sheets[selected],visible=visibleSheets(),index=visible.indexOf(sheet);
    return active===sheet?visible[index+1] || visible[index-1]:active;
  }
  function hideWorksheet(sheet){
    if(visibleSheets().length<2 || sheet.hidden)return;
    const remaining=remainingWorksheet(sheet);
    sheets[selected].rows=readRows();
    sheet.hidden=true;
    structureChanged(remaining);
  }
  async function unhideWorksheets(){
    const names=await chooseHiddenWorksheets(sheets.filter(sheet=>sheet.hidden).map(sheet=>sheet.name));
    if(!names.length)return;
    const active=sheets[selected];active.rows=readRows();
    for(const sheet of sheets)if(names.includes(sheet.name))delete sheet.hidden;
    structureChanged(active);
  }
  async function renameWorksheet(sheet) {
    const name = (await workspacePrompt('Worksheet name', sheet.name))?.trim();
    if (!name || name === sheet.name || !sheets.includes(sheet)) return;
    if (name.length > 31 || /[\[\]:*?/\\]/.test(name) || /^'|'$/.test(name) ||
        sheets.some(other => other !== sheet && other.name.toLowerCase() === name.toLowerCase())) {
      workspaceAlert('Choose a unique Excel-compatible name with up to 31 characters.');
      return;
    }
    sheets[selected].rows = readRows();
    rewriteSheetReferences(sheets,sheet.name,name);
    sheet.name = name;
    structureChanged(sheets[selected]);
  }
  async function removeWorksheet(sheet) {
    if (visibleSheets().length<2 || !await workspaceConfirm('Delete worksheet “'+sheet.name+'”?', 'Delete worksheet')) return;
    const index=sheets.indexOf(sheet);
    if(index<0 || sheet.hidden || visibleSheets().length<2)return;
    sheets[selected].rows=readRows();
    const active=remainingWorksheet(sheet);
    rewriteSheetReferences(sheets,sheet.name,null);
    sheets.splice(index,1);
    structureChanged(active);
  }
  function worksheetCopyName(source,collection){
    const used=new Set(collection.map(item=>item.name.toLowerCase()));
    let name,number=1;
    do{
      const suffix=number===1?' (copy)':' (copy '+number+')';
      name=source.slice(0,31-suffix.length).replace(/[\uD800-\uDBFF]$/,'')+suffix;
      number++;
    }while(used.has(name.toLowerCase()));
    return name;
  }
  function duplicateWorksheet(sheet){
    sheets[selected].rows=readRows();
    const copy={...structuredClone(sheet),name:worksheetCopyName(sheet.name,sheets)};
    sheets.splice(sheets.indexOf(sheet)+1,0,copy);
    structureChanged(copy);
  }
  function reorderWorksheet(sheet,target,after){
    const from=sheets.indexOf(sheet),targetIndex=sheets.indexOf(target);
    if(from<0 || targetIndex<0 || sheet===target || sheet.hidden || target.hidden)return;
    const to=targetIndex+Number(after);
    if(to===from || to===from+1)return;
    const active=sheets[selected];active.rows=readRows();
    sheets.splice(from,1);sheets.splice(to-Number(to>from),0,sheet);
    structureChanged(active);
  }
  bindWorksheetDrag(names,(source,target,after)=>
    reorderWorksheet(sheets.find(sheet=>sheet.name===source),sheets.find(sheet=>sheet.name===target),after));
  const rename=button('Rename sheet',()=>renameWorksheet(sheets[selected]));
  const remove=button('Remove sheet',()=>removeWorksheet(sheets[selected]));
  const options=button('⋯',null);options.title='Worksheet options';options.setAttribute('aria-label','Worksheet options');
  const protection=element('p','Worksheet protected','sheet-status');
  bindWorksheetMenu(options,()=>worksheetActions(sheets[selected]),true);
  host.classList.add('sheet-surface');
  tabs.append(names, add, options, rename, remove);
  host.append(area,protection,tabs);
  refresh();
  const read=()=>({worksheets:sheets.map((sheet,index)=>({...sheet,rows:index===selected?readRows():sheet.rows}))});
  read.scoutSelection=()=>({...readRows.scoutSelection(),worksheet:sheets[selected].name});
  read.applyScout=(target,replacement)=>{
    if(target.worksheet!==sheets[selected].name)throw Error('Return to the worksheet you selected and retry.');
    if(sheets[selected].protected)throw Error('Unprotect the worksheet before editing.');
    readRows.applyScout(target,replacement);
  };
  return read;
}

function rangeAddress(first, last) {
  const coordinates = /^([A-Z]{1,3})([1-9]\d*)$/;
  function parse(value) {
    const match = coordinates.exec(value);
    if (!match) return null;
    const column = [...match[1]].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
    const row = Number(match[2]) - 1;
    return row < 500 && column < 50 ? [row, column] : null;
  }
  const start = parse(first);
  const end = parse(last ?? first);
  return start && end ? [start, end] : null;
}

const defaultCellStyle = Object.freeze({});
const sheetNumberFormats = {
  Number: {minimumFractionDigits: 2, maximumFractionDigits: 2},
  Currency: {style: 'currency', currency: 'USD'},
  Percentage: {style: 'percent', maximumFractionDigits: 2}
};
const sheetNumberPrinters = Object.fromEntries(Object.entries(sheetNumberFormats)
  .map(([name, options]) => [name, new Intl.NumberFormat(undefined, options)]));

function transformReferences(formula, transform) {
  return formula.replace(referencesOrText, (...args) => args[0][0]==='"'?args[0]:transform(args));
}

function moveFormula(formula, rowOffset, columnOffset = 0, movedRange) {
  return transformReferences(formula, match => {
    const [,quoted,plain,lockColumn,letters,lockRow,digits] = match;
    let column = [...letters.toUpperCase()].reduce((n,ch) => n*26 + ch.charCodeAt(0)-64,0) - 1;
    let row = Number(digits);
    if (movedRange) {
      const sheet=referenceSheet(match);
      if ((sheet && sheet!==movedRange.sheet) || column<movedRange.left || column>movedRange.right ||
          row-1<movedRange.top || row-1>movedRange.bottom) return match[0];
    }
    if (movedRange || !lockColumn) column += columnOffset;
    if (movedRange || !lockRow) row += rowOffset;
    if (row < 1 || column < 0 || row > 500 || column >= 50) return '#REF!';
    const prefix = quoted ? "'" + quoted + "'!" : plain ? plain + '!' : '';
    return prefix + lockColumn + columnName(column) + lockRow + row;
  });
}

function rewriteSheetReferences(sheets, previous, next) {
  for (const sheet of sheets) for (const row of sheet.rows) row.forEach((value,index) => {
    if (!value.startsWith('=')) return;
    row[index] = transformReferences(value, match => {
      if (referenceSheet(match) !== previous.toUpperCase()) return match[0];
      return next ? "'" + next.replace(/'/g,"''") + "'!" + match.slice(3,7).join('') : '#REF!';
    });
  });
}

function formattedCell(value, format) {
  return value.trim() && Number.isFinite(Number(value)) && sheetNumberPrinters[format]
    ? sheetNumberPrinters[format].format(Number(value)) : value;
}

function worksheetGrid(source, host, styles = {}, fileActions, workbook = [], sheetName = '') {
  const maxRows = 500;
  const maxColumns = 50;
  let storedRows = Math.max(1, source.length);
  let storedColumns = Math.max(1, ...source.map(row => row.length));
  let width = Math.max(18, storedColumns);
  const rows = Array.from({ length: Math.max(42, storedRows) }, (_, r) =>
    Array.from({ length: width }, (_, c) => source[r]?.[c] ?? ''));
  const toolbar = element('div', '', 'sheet-toolbar');
  toolbar.setAttribute('role', 'group');
  toolbar.setAttribute('aria-label', 'Worksheet actions');
  const formulaRow = element('div', '', 'sheet-formula-row');
  const address = field('Cell or range', 'input', 'A1', formulaRow);
  const formula = field('Formula bar', 'input', '', formulaRow);
  formula.placeholder = 'Value or formula';
  const browseFunctions=button('ƒx',openFunctions,'formula-symbol');
  browseFunctions.title='Browse functions';
  browseFunctions.setAttribute('aria-label',browseFunctions.title);
  browseFunctions.setAttribute('aria-haspopup','dialog');
  formulaRow.insertBefore(browseFunctions,formula.parentElement);
  const grid = element('div', '', 'editor-grid sheet-grid');
  const table = element('table');
  table.setAttribute('aria-label', 'Worksheet cells');
  const head = element('thead');
  const body = element('tbody');
  table.append(head, body);
  grid.append(table);
  const status = element('div', '', 'sheet-status');
  status.setAttribute('role', 'status');
  let anchor = [0, 0];
  let selected = anchor;
  let inputs = [];
  let computed;
  let editing = false;
  let pendingCut;
  const cellName = ([r, c]) => columnName(c) + (r + 1);
  function bounds() {
    return [Math.min(anchor[0], selected[0]), Math.min(anchor[1], selected[1]),
      Math.max(anchor[0], selected[0]), Math.max(anchor[1], selected[1])];
  }
  function ensureSize(height, columns) {
    if (height <= rows.length && columns <= width) return false;
    width = Math.max(width, columns);
    while (rows.length < height) rows.push([]);
    for (const row of rows) while (row.length < width) row.push('');
    return true;
  }
  const undoStack = [], redoStack = [];
  let previousValues, previousStyles = {}, replaying = false;
  function recordChanges() {
    const delta = [];
    if (previousValues) {
      rows.forEach((row,r) => row.forEach((value,c) => {
        const before = previousValues[r]?.[c] ?? '';
        if (value !== before) delta.push({r,c,before,after:value});
      }));
      for (const key of new Set([...Object.keys(styles),...Object.keys(previousStyles)])) {
        if (styles[key] !== previousStyles[key]) delta.push({key,before:previousStyles[key],after:styles[key]});
      }
    }
    if (delta.length && !replaying) {
      undoStack.push(delta);
      if (undoStack.length > 100) undoStack.shift();
      redoStack.length = 0;
    }
    if (delta.length || !previousValues) {
      previousValues = rows.map(row => [...row]);
      previousStyles = {...styles};
    }
  }
  function history(from,to,field) {
    const delta = from.pop();
    if (!delta) return;
    for (const change of delta) {
      if (!change.key) rows[change.r][change.c] = change[field];
      else if (change[field]) styles[change.key] = change[field];
      else delete styles[change.key];
    }
    to.push(delta);
    replaying = true;
    refresh();
    replaying = false;
    notifyChange();
  }
  function refresh(recalculate = true) {
    if (recalculate) {
      recordChanges();
      computed=evaluateSheet(rows,workbook,sheetName);
      if(ensureSize(computed.length,Math.max(width,...computed.map(row=>row.length)))){build();return;}
    }
    const [top, left, bottom, right] = bounds();
    for (const [r, row] of inputs.entries()) {
      for (const [c, input] of row.entries()) {
        const style = styles[cellName([r, c])] ?? defaultCellStyle;
        const display = editing && document.activeElement === input ? rows[r][c] : formattedCell(computed[r][c], style.format);
        if (input.appliedStyle !== style) {
          input.appliedStyle = style;
          Object.assign(input.style, {
            fontWeight: style.bold ? 'bold' : '', fontStyle: style.italic ? 'italic' : '',
            textDecoration: style.underline ? 'underline' : '', textAlign: style.align ?? '',
            fontFamily: style.font ?? '', fontSize: style.size ? style.size + 'pt' : '',
            color: style.color ?? '', backgroundColor: style.fill ?? '',
            border: style.border ? '1px solid #888' : ''
          });
        }
        if (input.value !== display) input.value = display;
        input.tabIndex = selected[0] === r && selected[1] === c ? 0 : -1;
        input.classList.toggle('selected-cell', input.tabIndex === 0);
        input.classList.toggle('selected-range', r >= top && r <= bottom && c >= left && c <= right);
      }
    }
    if (document.activeElement !== address) address.value = cellName([top,left]) +
      (top === bottom && left === right ? '' : ':' + cellName([bottom,right]));
    if (document.activeElement !== formula) formula.value = rows[selected[0]][selected[1]];
    syncControls();
    const values = computed.slice(top, bottom + 1).flatMap(row => row.slice(left, right + 1))
      .filter(value => value.trim() && Number.isFinite(Number(value))).map(Number);
    status.textContent = values.length ? 'Count ' + values.length + '  ·  Sum ' +
      new Intl.NumberFormat(undefined, { maximumFractionDigits: 8 }).format(values.reduce((total, value) => total + value, 0)) : '';
  }
  function selectCell(r, c, extend = false) {
    r = Math.max(0, Math.min(r, maxRows - 1));
    c = Math.max(0, Math.min(c, maxColumns - 1));
    editing = false;
    selected = [r, c];
    if (!extend) anchor = selected;
    if (ensureSize(r + 1, c + 1)) build();
    else refresh(false);
    inputs[r][c].focus();
  }
  function notifyChange() {
    host.dispatchEvent(new Event('input', { bubbles: true }));
  }
  function clearCells(clearStyles = false) {
    const [top, left, bottom, right] = bounds();
    for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) {
      rows[r][c] = '';
      if (clearStyles) delete styles[cellName([r,c])];
    }
    refresh();
    notifyChange();
  }
  function writeSelectedCells(event) {
    if (editing || !event.clipboardData) return;
    const [top, left, bottom, right] = bounds();
    const cut = event.type === 'cut';
    pendingCut = cut ? crypto.randomUUID() : undefined;
    const values = rows.slice(top,bottom+1).map(line => line.slice(left,right+1));
    event.clipboardData.setData('application/x-synchronous-cells', JSON.stringify({
      top,left,cut,cutId:pendingCut,sheet:sheetName,values,
      formats:values.map((line,y) => line.map((_,x) => styles[cellName([top+y,left+x])] ?? null))
    }));
    event.clipboardData.setData('text/plain', computed.slice(top, bottom + 1)
      .map(row => row.slice(left, right + 1).join('\t')).join('\n'));
    event.preventDefault();
    if (cut) clearCells(true);
  }
  function pasteCells(event) {
    if (editing || !event.clipboardData?.types.includes('text/plain')) return;
    const text = event.clipboardData.getData('text/plain');
    event.preventDefault();
    let pasted = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(line => line.split('\t'));
    const internal = event.clipboardData.getData('application/x-synchronous-cells');
    const [targetRow,targetCol] = bounds();
    let formats;
    let relocateDependentFormula;
    if (internal) {
      try {
        const {top,left,values,cut,cutId,sheet,formats:sourceFormats} = JSON.parse(internal);
        if (Number.isInteger(top) && Number.isInteger(left) && Array.isArray(values) && values.length &&
            values.length <= maxRows && values.every(line => Array.isArray(line) && line.length <= maxColumns &&
            line.every(value => typeof value === 'string'))) {
          const moved = cut ? {top,left,bottom:top+values.length-1,right:left+values[0].length-1,sheet:String(sheet ?? '').toUpperCase()} : null;
          const relocate=value=>value.startsWith('=') ? moveFormula(value,targetRow-top,targetCol-left,moved) : value;
          pasted = values.map(line => line.map(relocate));
          if (cut && cutId && cutId===pendingCut &&
              values.every((line,y)=>line.every((_,x)=>rows[top+y]?.[left+x]===''))) {
            relocateDependentFormula=relocate;
          }
          if (Array.isArray(sourceFormats)) formats=sourceFormats;
        }
      } catch { /* Other applications may only provide usable plain text. */ }
    }
    if (targetRow + pasted.length > maxRows || pasted.some(row => targetCol + row.length > maxColumns)) {
      workspaceAlert('This workbook supports 500 rows and 50 columns.');
      return;
    }
    const lastColumn = Math.max(...pasted.map(row => targetCol + row.length));
    const resized = ensureSize(targetRow + pasted.length, lastColumn);
    if (relocateDependentFormula) {
      for (const row of rows) {
        row.forEach((value,index)=>{if(value.startsWith('='))row[index]=relocateDependentFormula(value);});
      }
      pendingCut=undefined;
    }
    pasted.forEach((row, dy) => row.forEach((value, dx) => {
      rows[targetRow + dy][targetCol + dx] = value;
      const style = formats?.[dy]?.[dx];
      const key = cellName([targetRow + dy,targetCol + dx]);
      if (style === null) delete styles[key];
      else if (style && typeof style === 'object' && !Array.isArray(style) &&
          Object.values(style).every(value => ['boolean','string','number'].includes(typeof value))) styles[key] = style;
    }));
    if (resized) build();
    else refresh();
    selectCell(targetRow, targetCol);
    notifyChange();
  }
  async function autoSum(name = 'SUM') {
    const [top, left, bottom, right] = bounds();
    const single = top === bottom && left === right;
    const empty = single && !rows[top][left].trim();
    const resultRow = empty ? top : bottom + 1;
    if (!resultRow || resultRow >= maxRows) return;
    let startRow = empty ? top - 1 : top;
    while (empty && startRow > 0 && rows[startRow - 1][left].trim()) startRow--;
    if (ensureSize(resultRow + 1, right + 1)) build();
    if (rows[resultRow][left].trim() && !await workspaceConfirm('Replace the existing value with the sum?', 'Replace')) return;
    const start = [startRow, left];
    const end = [empty ? top - 1 : bottom, right];
    rows[resultRow][left] = '=' + name + '(' + cellName(start) + ':' + cellName(end) + ')';
    refresh();
    selectCell(resultRow, left);
    notifyChange();
  }
  let referencePick;
  function pickReference(event, r, c) {
    if (event.button !== 0) return false;
    const editor = document.activeElement;
    if (editor !== formula && (!editing || editor !== inputs[selected[0]][selected[1]])) return false;
    const start = editor.selectionStart;
    if (!editor.value.startsWith('=') || !/[=(,+*/:\-]\s*$/.test(editor.value.slice(0,start))) return false;
    event.preventDefault();
    referencePick = {editor,start,original:editor.value,end:editor.selectionEnd,first:[r,c]};
    extendReference(r,c);
    window.addEventListener('mouseup',() => { referencePick = null; },{once:true});
    return true;
  }
  function extendReference(r,c) {
    const {editor,start,original,end,first} = referencePick;
    const ref = cellName(first) + (first[0] === r && first[1] === c ? '' : ':' + cellName([r,c]));
    editor.value = original.slice(0,start) + ref + original.slice(end);
    editor.setSelectionRange(start+ref.length,start+ref.length);
    editor.dispatchEvent(new Event('input',{bubbles:true}));
  }
  function toggleReferenceLock(event, editor) {
    if (event.key !== 'F4' || !editor.value.startsWith('=')) return false;
    event.preventDefault();
    const caret = editor.selectionEnd;
    const matches = editor.value.matchAll(referencesOrText);
    for (const match of matches) {
      if(match[0][0]==='"')continue;
      const end = match.index + match[0].length;
      if (caret < match.index || caret > end) continue;
      const [, , ,colLock,col,rowLock,row] = match;
      const locks = !colLock && !rowLock ? ['$','$'] : colLock && rowLock ? ['','$'] : rowLock ? ['$',''] : ['',''];
      const address = locks[0] + col + locks[1] + row;
      editor.setRangeText(address,end-colLock.length-col.length-rowLock.length-row.length,end,'end');
      editor.dispatchEvent(new Event('input',{bubbles:true}));
      break;
    }
    return true;
  }
  function build() {
    const labels = element('tr');
    labels.append(element('th'));
    for (let c = 0; c < width; c++) {
      const label = element('th', columnName(c));
      label.scope = 'col';
      labels.append(label);
    }
    head.replaceChildren(labels);
    const lines = [];
    inputs = rows.map((row, r) => {
      const line = element('tr');
      const label = element('th', String(r + 1));
      label.scope = 'row';
      line.append(label);
      lines.push(line);
      return row.map((_, c) => {
        const cell = element('td');
        const input = element('input');
        input.setAttribute('aria-label', cellName([r, c]));
        input.autocomplete = 'off';
        input.spellcheck = false;
        input.onmouseenter = event => { if (referencePick && event.buttons === 1) extendReference(r,c); };
        input.onmousedown = event => {
          if (pickReference(event,r,c)) return;
          if (!event.shiftKey) {
            anchor = selected = [r, c];
            refresh(false);
            return;
          }
          event.preventDefault();
          selectCell(r, c, true);
        };
        input.onfocus = () => {
          if (selected[0] !== r || selected[1] !== c) {
            editing = false;
            anchor = selected = [r, c];
          }
          refresh(false);
        };
        input.onblur = () => { editing = false; queueMicrotask(() => refresh(false)); };
        input.ondblclick = () => { editing = true; refresh(false); };
        input.oninput = () => { editing = true; rows[r][c] = input.value; refresh(); };
        input.onkeydown = event => {
          if (editing && toggleReferenceLock(event,input)) return;
          const movement = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[event.key];
          if (event.key === 'F2') {
            event.preventDefault();
            editing = true;
            refresh(false);
            input.setSelectionRange(input.value.length, input.value.length);
          } else if (event.key === 'Enter' || (event.key === 'Tab' &&
              (event.shiftKey ? c > 0 : c + 1 < maxColumns)) || (!editing && movement)) {
            event.preventDefault();
            const [dy, dx] = movement ?? (event.key === 'Enter' ? [event.shiftKey ? -1 : 1, 0] : [0, event.shiftKey ? -1 : 1]);
            selectCell(r + dy, c + dx, Boolean(movement && event.shiftKey));
          } else if (!editing && (event.key === 'Delete' || event.key === 'Backspace')) {
            event.preventDefault();
            clearCells();
          } else if (!editing && event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
            event.preventDefault();
            editing = true;
            rows[r][c] = event.key;
            refresh();
            input.setSelectionRange(input.value.length, input.value.length);
            notifyChange();
          }
        };
        input.oncopy = input.oncut = writeSelectedCells;
        input.onpaste = pasteCells;
        cell.append(input);
        line.append(cell);
        return input;
      });
    });
    body.replaceChildren(...lines);
    refresh();
  }
  address.onkeydown = event => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    const parts = address.value.trim().toUpperCase().split(':');
    const range = parts.length <= 2 && rangeAddress(...parts);
    if (!range) return;
    const [start, end] = range;
    selectCell(...start);
    if (end[0] !== start[0] || end[1] !== start[1]) selectCell(...end, true);
  };
  formula.oninput = () => { rows[selected[0]][selected[1]] = formula.value; refresh(); };
  formula.onkeydown = event => {
    if (toggleReferenceLock(event,formula)) return;
    if (event.key !== 'Enter') return;
    event.preventDefault();
    selectCell(...selected);
  };
  function applyStyle(changes) {
    const [top, left, bottom, right] = bounds();
    storedRows = Math.max(storedRows, bottom + 1);
    storedColumns = Math.max(storedColumns, right + 1);
    for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) {
      const key = cellName([r, c]);
      if (changes) styles[key] = { ...styles[key], ...changes };
      else delete styles[key];
    }
    refresh();
    notifyChange();
  }
  const activeStyle = () => styles[cellName(selected)] ?? defaultCellStyle;
  const states = [];
  function toggle(label, key, glyph = key) {
    const control = ribbonTool(label, glyph, () => applyStyle({ [key]: !activeStyle()[key] }));
    states.push(() => control.setAttribute('aria-pressed', String(Boolean(activeStyle()[key]))));
    return control;
  }
  function choice(label, key, options) {
    const control = ribbonSelect(label, options, value => applyStyle({ [key]: value }));
    states.push(() => { control.value = activeStyle()[key] ?? options[0]; });
    return control;
  }
  function color(label, key, fallback) {
    const control = element('input');
    control.type = 'color';
    control.title = label;
    control.setAttribute('aria-label', label);
    control.onchange = () => applyStyle({ [key]: control.value });
    states.push(() => { control.value = activeStyle()[key] ?? fallback; });
    return control;
  }
  function syncControls() { states.forEach(update => update()); }
  function extendSheet(dimension) {
    if (dimension === 'row') {
      storedRows = Math.min(maxRows, Math.max(storedRows, selected[0] + 1) + 1);
      selectCell(storedRows - 1, selected[1]);
    } else {
      storedColumns = Math.min(maxColumns, Math.max(storedColumns, selected[1] + 1) + 1);
      selectCell(selected[0], storedColumns - 1);
    }
    notifyChange();
  }
  function fillDown() {
    const [top, left, bottom, right] = bounds();
    const sourceRow = top===bottom ? top-1 : top;
    if(sourceRow<0)return;
    for (let r = sourceRow + 1; r <= bottom; r++) for (let c = left; c <= right; c++) {
      const value = rows[sourceRow][c];
      rows[r][c] = value.startsWith('=') ? moveFormula(value,r-sourceRow) : value;
      const style = styles[cellName([sourceRow, c])];
      if (style) styles[cellName([r,c])] = {...style};
      else delete styles[cellName([r,c])];
    }
    refresh();
    notifyChange();
  }
  const fill = ribbonTool('Fill down', 'down', fillDown);
  states.push(() => { fill.disabled = bounds()[2] === 0; });
  const alignment = ['left','center','right'].map(align => {
    const control = ribbonTool('Align ' + align, align, () => applyStyle({align}));
    states.push(() => control.setAttribute('aria-pressed', String(activeStyle().align === align)));
    return control;
  });
  const undo = ribbonTool('Undo cell edit','undo',() => history(undoStack,redoStack,'before'));
  const redo = ribbonTool('Redo cell edit','redo',() => history(redoStack,undoStack,'after'));
  states.push(() => { undo.disabled = !undoStack.length; redo.disabled = !redoStack.length; });
  host.onkeydown = event => {
    if (event.metaKey === event.ctrlKey || event.altKey || event.isComposing || !grid.contains(event.target)) return;
    const key=event.key.toLowerCase();
    if (key === 'z' || (!event.shiftKey && key === 'y')) {
      (event.shiftKey || key === 'y' ? redo : undo).click();
    } else if (editing || event.shiftKey) return;
    else if (key === 'a') {
      anchor = [rows.length-1,width-1];
      selectCell(0,0,true);
    } else if (['b','i','u'].includes(key)) {
      const style = {b:'bold',i:'italic',u:'underline'}[key];
      applyStyle({[style]:!activeStyle()[style]});
    } else if (key === 'd') fillDown();
    else if (key === 'f') {
      dataTab.click();
      search.focus();
      search.select();
    }
    else return;
    event.preventDefault();
  };
  toolbar.classList.add('app-ribbon');
  toolbar.append(
    ribbonGroup('History',undo,redo),
    ribbonGroup('Font', choice('Font family','font',['Arial','Georgia','Verdana','Courier New']),
      choice('Font size','size',['9','10','11','12','14','16','18','24']),
      toggle('Bold','bold'), toggle('Italic','italic'), toggle('Underline','underline'),
      color('Text color','color','#ffffff'), color('Cell fill','fill','#000000')),
    ribbonGroup('Alignment', ...alignment, toggle('Cell borders','border','grid')),
    ribbonGroup('Number', choice('Number format','format',['General', ...Object.keys(sheetNumberFormats)]),
      ribbonTool('Percent style','percent',() => applyStyle({format:'Percentage'}))),
    ribbonGroup('Cells', ribbonTool('Append row','row',() => extendSheet('row')),
      ribbonTool('Append column','column',() => extendSheet('column'))),
    ribbonGroup('Editing', ribbonTool('AutoSum','sum',() => autoSum(),true), fill,
      ribbonTool('Clear contents','trash',() => clearCells()), ribbonTool('Clear formatting','clear',() => applyStyle(null)))
  );
  function sortSelection(direction) {
    const [top,left,bottom,right] = bounds();
    if (top === bottom) {
      status.textContent = 'Select at least two data rows to sort.';
      return;
    }
    const order = Array.from({length:bottom-top+1},(_,i) => top+i);
    const collator = new Intl.Collator(undefined,{numeric:true,sensitivity:'base'});
    order.sort((a,b) => {
      const first = computed[a][left], second = computed[b][left];
      if (!first.trim() || !second.trim()) return Number(!first.trim()) - Number(!second.trim());
      return direction * collator.compare(first,second);
    });
    const sorted = order.map(r => rows[r].slice(left,right+1).map((value,i) => ({
      value,style:styles[cellName([r,left+i])]
    })));
    sorted.forEach((row,i) => row.forEach(({value,style},j) => {
      const r = top+i, c = left+j;
      rows[r][c] = value.startsWith('=') ? moveFormula(value,r-order[i]) : value;
      if (style) styles[cellName([r,c])] = style;
      else delete styles[cellName([r,c])];
    }));
    refresh();
    notifyChange();
  }
  async function copyRange(cut) {
    const [top,left,bottom,right] = bounds();
    const text = computed.slice(top,bottom+1).map(row => row.slice(left,right+1).join('\t')).join('\n');
    try {
      await navigator.clipboard.writeText(text);
      if (cut && host.isConnected && bounds().join() === [top,left,bottom,right].join()) clearCells();
    } catch { status.textContent = 'Use the keyboard copy or cut command in the grid.'; }
  }
  async function pasteRange() {
    const [r,c] = selected;
    try {
      const text = await navigator.clipboard.readText();
      if (!host.isConnected || !text) return;
      const pasted = text.replace(/\r\n?/g,'\n').replace(/\n$/,'').split('\n').map(line => line.split('\t'));
      const cols = Math.max(...pasted.map(row => row.length));
      if (r+pasted.length > maxRows || c+cols > maxColumns) {
        status.textContent = 'Paste exceeds the worksheet limits.';
        return;
      }
      const grew = ensureSize(r+pasted.length,c+cols);
      pasted.forEach((row,y) => row.forEach((v,x) => { rows[r+y][c+x] = v; }));
      if (grew) build(); else refresh();
      notifyChange();
    } catch { status.textContent = 'Use the keyboard paste command in the grid.'; }
  }
  toolbar.prepend(ribbonGroup('Clipboard',ribbonTool('Paste values','paste',pasteRange),
    ribbonTool('Cut values','cut',() => copyRange(true)),ribbonTool('Copy values','copy',() => copyRange(false))));
  const home = [...toolbar.children];
  async function openFunctions(){
    const [r,c]=selected;
    const names=Object.keys(aggregateFunctions).concat('NA');
    const name=await chooseSheetFunction(names,async key=>aggregateFunctions[key] || 'Return the #N/A error.');
    if(!name || !host.isConnected)return;
    if(name==='XLOOKUP'){
      const value=await chooseLookupFormula();
      if(value===null || !host.isConnected)return;
      rows[r][c]=value;
      refresh();notifyChange();inputs[r][c].focus();
      return;
    }
    formula.focus();
    formula.value='='+name+'()';
    formula.setSelectionRange(formula.value.length-1,formula.value.length-1);
    formula.dispatchEvent(new Event('input',{bubbles:true}));
  }
  const library=ribbonTool('Function library','find',openFunctions,true);
  library.setAttribute('aria-haspopup','dialog');
  const functions = ribbonGroup('Insert below selection',...Object.keys(aggregateFunctions).map(name =>
    ribbonTool(name,'sum',() => autoSum(name),true)));
  const toggleGrid = ribbonTool('Gridlines','grid',() => {
    const hidden = grid.classList.toggle('hide-gridlines');
    toggleGrid.setAttribute('aria-pressed',String(!hidden));
  },true);
  toggleGrid.setAttribute('aria-pressed','true');
  const zoom = ribbonSelect('Worksheet zoom',['75%','90%','100%','125%','150%'],value => {
    table.style.zoom = parseInt(value)/100;
  });
  zoom.value = '100%';
  const search = element('input');
  search.type = 'search';
  search.placeholder = 'Find in worksheet';
  search.setAttribute('aria-label',search.placeholder);
  function findNext() {
    const term = search.value.toLowerCase().trim();
    if (!term) return search.focus();
    const size = rows.length * width;
    const offset = selected[0] * width + selected[1];
    for (let i = 1; i <= size; i++) {
      const index = (offset+i)%size;
      const r = Math.floor(index/width), c = index%width;
      if (computed[r][c].toLowerCase().includes(term)) return selectCell(r,c);
    }
    status.textContent = 'No matching cells';
  }
  search.onkeydown = event => { if (event.key === 'Enter') { event.preventDefault(); findNext(); } };
  const tabs = element('div','','ribbon-tabs');
  if (fileActions) tabs.append(fileActions);
  const sections = {
    Home:home,
    Formulas:[ribbonGroup('Functions',library),functions],
    Data:[ribbonGroup('Sort range by first column',ribbonTool('Ascending','down',() => sortSelection(1),true),
      ribbonTool('Descending','send',() => sortSelection(-1),true)),ribbonGroup('Find values',search,ribbonTool('Find next','find',findNext,true))],
    View:[ribbonGroup('Display',toggleGrid),ribbonGroup('Zoom',zoom)]
  };
  let dataTab;
  for (const [label,groups] of Object.entries(sections)) {
    const tab = button(label,() => {
      toolbar.replaceChildren(...groups);
      for (const other of tabs.querySelectorAll(':scope > button')) other.setAttribute('aria-pressed',String(other === tab));
    });
    tab.setAttribute('aria-pressed',String(label === 'Home'));
    tabs.append(tab);
    if(label==='Data')dataTab=tab;
  }
  host.append(tabs, toolbar, formulaRow, grid, status);
  build();
  const read=() => {
    let height = storedRows;
    let columns = storedColumns;
    rows.forEach((row, r) => row.forEach((value, c) => {
      if (!value) return;
      height = Math.max(height, r + 1);
      columns = Math.max(columns, c + 1);
    }));
    return rows.slice(0, height).map(row => row.slice(0, columns));
  };
  read.scoutSelection=()=>{
    const [top,left,bottom,right]=bounds();
    if((bottom-top+1)*(right-left+1)>200)throw Error('Select one range of up to 200 cells.');
    return {kind:'cells',top,left,rows:rows.slice(top,bottom+1).map(row=>row.slice(left,right+1))};
  };
  read.applyScout=({top,left},replacement)=>{
    replacement.forEach((row,i)=>row.forEach((value,j)=>{rows[top+i][left+j]=value;}));
    refresh();notifyChange();
  };
  return read;
}

const slideLayouts = {
  standard: 'Title and body',
  cover: 'Cover',
  columns: 'Two columns'
};

let lightweightSlideClipboard;
function slideEditor(file, host) {
  const slides = file.content.map(([title, body, layout = 'standard', right = '', style = {}]) => [title, body, layout, right, {...style}]);
  let selected = 0;
  const toolbar = element('div', '', 'slide-toolbar');
  const filmstrip = element('nav', '', 'slide-filmstrip');
  filmstrip.setAttribute('aria-label', 'Slides');
  filmstrip.addEventListener('keydown',event=>{
    const thumbnail=event.target.closest('button[data-slide]');
    if(!thumbnail || event.isComposing || event.ctrlKey===event.metaKey || event.altKey || event.shiftKey)return;
    const key=event.key.toLowerCase(), index=Number(thumbnail.dataset.slide);
    if(key==='c'){
      event.preventDefault();
      lightweightSlideClipboard=structuredClone(slides[index]);
    }else if(key==='v' && lightweightSlideClipboard){
      event.preventDefault();
      changeSlides(()=>{
        slides.splice(index+1,0,structuredClone(lightweightSlideClipboard));
        select(index+1);
        filmstrip.children[index+1].focus();
      });
    }
  });
  const stage = element('div', '', 'slide-stage');
  const workspace = element('div', '', 'slides-workspace');
  const title = field('Slide title', 'textarea', '', stage);
  const bodyFields = element('div', '', 'slide-body-fields');
  const body = field('Slide body', 'textarea', '', bodyFields);
  const right = field('Right column', 'textarea', '', bodyFields);
  let selectedField;
  for(const control of [title,body,right])control.addEventListener('focus',()=>{selectedField={control,index:selected};});
  stage.append(bodyFields);
  const logo=slideBrandLogo(file.slideBrand?.logo);
  if(logo)stage.append(makeSlideLogo(logo));
  const layout = field('Layout', 'select', '', toolbar);
  for (const [value, label] of Object.entries(slideLayouts)) {
    const option = element('option', label);
    option.value = value;
    layout.append(option);
  }
  const typography = ribbonSelect('Slide font',['Arial','Georgia','Verdana','Courier New'],value => updateTypography('font',value));
  const emphasis = ribbonTool('Bold slide text','bold',() => updateTypography('bold',!slides[selected][4]?.bold));
  const align = ribbonSelect('Slide text alignment',['Layout default','Left','Center','Right'],value => updateTypography('align',value));
  function updateTypography(key,value) {
    slides[selected][4] = { ...slides[selected][4], [key]: value };
    select(selected);
    host.dispatchEvent(new Event('input',{bubbles:true}));
  }
  title.rows = 2;
  body.rows = 6;
  workspace.append(filmstrip, stage);
  function thumbnails() {
    filmstrip.replaceChildren(...slides.map(([heading, text, layout, rightText, style], index) => {
      const item = button('', () => {
        select(index);
        filmstrip.children[index].focus();
      }, 'slide-thumbnail');
      item.dataset.slide=index;
      item.setAttribute('aria-label', 'Slide ' + (index + 1) + ', ' + (heading || 'Untitled'));
      item.setAttribute('aria-keyshortcuts','Meta+C Control+C Meta+V Control+V');
      const preview = slideMiniature([heading,text,layout,rightText,style],logo);
      item.append(element('small', String(index + 1)),preview);
      if (index === selected) item.setAttribute('aria-current', 'true');
      return item;
    }));
  }
  function select(index) {
    earlier.disabled = index === 0;
    later.disabled = index === slides.length - 1;
    remove.disabled = slides.length === 1;
    selected = index;
    [title.value, body.value, layout.value, right.value] = slides[index];
    stage.dataset.layout = layout.value;
    right.parentElement.hidden = layout.value !== 'columns';
    const style = slides[index][4] ?? {};
    stage.style.backgroundColor=slideColor(style.background)?'#'+style.background:'';
    typography.value = style.font || 'Arial';
    align.value = style.align || 'Layout default';
    emphasis.setAttribute('aria-pressed',String(Boolean(style.bold)));
    for (const field of [title,body,right]) applySlideStyle(field,style);
    thumbnails();
  }
  title.oninput = () => { slides[selected][0] = title.value; thumbnails(); };
  body.oninput = () => { slides[selected][1] = body.value; thumbnails(); };
  right.oninput = () => { slides[selected][3] = right.value; thumbnails(); };
  layout.onchange = () => {
    slides[selected][2] = layout.value; thumbnails();
    stage.dataset.layout = layout.value;
    right.parentElement.hidden = layout.value !== 'columns';
  };
  function changeSlides(edit) {
    edit();
    host.dispatchEvent(new Event('input', {bubbles:true}));
  }
  const slideAction = (label, glyph, edit, visible) => ribbonTool(label, glyph, () => changeSlides(edit), visible);
  const earlier = slideAction('Move earlier','previous',() => {
    [slides[selected - 1], slides[selected]] = [slides[selected], slides[selected - 1]];
    select(selected - 1);
  });
  const later = slideAction('Move later','next',() => {
    [slides[selected + 1], slides[selected]] = [slides[selected], slides[selected + 1]];
    select(selected + 1);
  });
  const remove = slideAction('Delete slide','trash',() => {
    slides.splice(selected, 1);
    select(Math.min(selected, slides.length - 1));
  });
  toolbar.classList.add('app-ribbon');
  toolbar.append(
    ribbonGroup('Slides', slideAction('New slide','plus',() => {
      slides.splice(selected + 1, 0, ['', '', 'standard', '',{...slides[selected][4]}]);
      select(selected + 1);
      title.focus();
    },true), slideAction('Duplicate slide','copy',() => {
      slides.splice(selected + 1, 0, [...slides[selected]]);
      select(selected + 1);
    }), remove),
    ribbonGroup('Layout',layout.parentElement),
    ribbonGroup('Text',typography,emphasis,align),
    ribbonGroup('Arrange',earlier,later),
    ribbonGroup('Slide show',ribbonTool('From beginning','play',() => presentSlides(slides,0,logo),true),
      ribbonTool('From current slide','slide',() => presentSlides(slides,selected,logo),true))
  );
  if (file.source) {
    const source = files.find(item => item.id === file.source.id);
    if (source) toolbar.append(element('span', 'Source · ' + source.name + (source.updated === file.source.updated ? '' : ' · Updated')));
  }
  host.classList.add('slides-surface');
  host.append(toolbar, workspace);
  select(0);
  const read=()=>slides.map(slide=>[...slide]);
  read.scoutSelection=()=>{
    if(!selectedField || selectedField.index!==selected || selectedField.control.parentElement.hidden)
      throw Error('Select a text box on the current slide.');
    const {control}=selectedField;
    const highlighted=control.selectionStart!==control.selectionEnd;
    const start=highlighted?control.selectionStart:0,end=highlighted?control.selectionEnd:control.value.length;
    return {kind:'text',text:control.value.slice(start,end),control,start,end,index:selected};
  };
  read.applyScout=(target,replacement)=>{
    if(target.index!==selected)throw Error('Return to the slide you selected and retry.');
    target.control.setRangeText(replacement,target.start,target.end,'select');
    target.control.dispatchEvent(new Event('input',{bubbles:true}));
  };
  return read;
}

function slideMiniature([heading,text,layout,rightText,style],logo) {
  const preview = element('span', '', 'mini-slide');
  preview.dataset.layout = layout || 'standard';
  applySlideStyle(preview,style);
  const title = element('strong',heading);
  if (style?.headingFont) title.style.fontFamily = style.headingFont;
  if (slideColor(style?.accent)) preview.style.setProperty('--slide-accent','#'+style.accent);
  preview.append(title,element('small',text));
  if (layout === 'columns') preview.append(element('small', rightText));
  if(logo)preview.append(makeSlideLogo(logo));
  return preview;
}

function applySlideStyle(node,style = {}) {
  node.style.fontFamily = style.font || 'Arial';
  node.style.fontWeight = style.bold ? 'bold' : '';
  node.style.textAlign = style.align && style.align !== 'Layout default' ? style.align.toLowerCase() : '';
  node.style.backgroundColor=slideColor(style.background)?'#'+style.background:'';
  node.style.color=slideColor(style.color)?'#'+style.color:'';
}

function makeSlideLogo(logo){
  const image=element('img','','slide-logo');
  image.alt='';image.src=logo;
  return image;
}

function presentSlides(slides, selected, logo) {
  const dialog = $('presentation');
  const canvas = $('presentation-slide');
  const controls = $('presentation-controls');
  const previous = button('Previous', () => { selected--; renderSlide(); });
  const next = button('Next', () => { selected++; renderSlide(); });
  const count = element('span');
  function renderSlide() {
    const [title, body, layout, right, style] = slides[selected];
    canvas.dataset.layout = layout;
    const columns = element('div', '', 'presentation-body');
    columns.append(element('p', body));
    if (layout === 'columns') columns.append(element('p', right));
    canvas.replaceChildren(element('h2', title), columns);
    if(logo)canvas.append(makeSlideLogo(logo));
    applySlideStyle(canvas,style);
    count.textContent = (selected + 1) + ' / ' + slides.length;
    previous.disabled = selected === 0;
    next.disabled = selected === slides.length - 1;
  }
  controls.replaceChildren(previous, count, next, button('Close', () => dialog.close()));
  dialog.onkeydown = event => {
    if (event.key === 'ArrowLeft' && !previous.disabled) previous.click();
    if (event.key === 'ArrowRight' && !next.disabled) next.click();
  };
  renderSlide();
  dialog.showModal();
}
