// The collaborative XLSX filter drops native Math objects during Save.
// Insert a typeset figure through the editor's ordinary image clipboard.
let sheetMathReady;
function loadSheetMath() {
  if (sheetMathReady) return sheetMathReady;
  sheetMathReady = new Promise((resolve,reject) => {
    window.MathJax = {
      startup:{typeset:false},
      options:{enableMenu:false},
      tex:{packages:['base','ams'],maxBuffer:2048,maxMacros:500},
      svg:{fontCache:'none'}
    };
    const script = document.createElement('script');
    script.src = '/vendor/math/tex-svg-3.2.2.js';
    script.onload = () => MathJax.startup.promise.then(resolve,reject);
    script.onerror = () => reject(Error('The equation renderer could not load.'));
    document.head.append(script);
  }).catch(error => {sheetMathReady=undefined;throw error;});
  return sheetMathReady;
}

async function composeSheetEquation(paste) {
  if (document.getElementById('sheet-equation')) return;
  const dialog = element('dialog','','workspace-dialog');
  dialog.id='sheet-equation';
  dialog.setAttribute('aria-labelledby','sheet-equation-title');
  const form = element('form');
  const title = element('h2','Insert equation');
  title.id='sheet-equation-title';
  const label = element('label','LaTeX equation');
  const input = element('input');
  input.required=true;input.maxLength=2048;input.spellcheck=false;
  input.placeholder=String.raw`\frac{a}{b}`;
  label.append(input);
  const templates=element('div','','math-templates');
  for (const [name,value] of [['Fraction',String.raw`\frac{a}{b}`],['Square root',String.raw`\sqrt{x}`],
    ['Power','x^{n}'],['Sum',String.raw`\sum_{i=1}^{n} i`],['Integral',String.raw`\int_a^b f(x)\,dx`]]) {
    const choice=element('button',name);
    choice.type='button';
    choice.onclick=()=>{input.value=value;render();input.focus();};
    templates.append(choice);
  }
  const preview = element('output');
  preview.setAttribute('aria-label','Equation preview');
  const message = element('p','Excel stores the typeset equation as an image.');
  message.setAttribute('role','status');
  const actions=element('div');
  const cancel=element('button','Cancel'),insert=element('button','Insert');
  cancel.type='button';cancel.onclick=()=>dialog.close();
  insert.type='submit';insert.disabled=true;
  actions.append(cancel,insert);
  form.append(title,label,templates,preview,message,actions);
  dialog.append(form);document.body.append(dialog);
  dialog.onclose=()=>dialog.remove();
  dialog.showModal();input.focus();
  let renderer, svg;
  function render() {
    svg=undefined;insert.disabled=true;preview.replaceChildren();
    if (!renderer || !input.value.trim()) return;
    try {
      const math=renderer.tex2svg(input.value,{display:true}).querySelector('svg');
      if(!math || math.querySelector('[data-mml-node="merror"]')) throw Error();
      preview.append(math);svg=math;insert.disabled=false;
      message.textContent='Excel stores the typeset equation as an image.';
    } catch {message.textContent='Check the equation notation.';}
  }
  input.oninput=render;
  form.onsubmit=async event=>{
    event.preventDefault();if(!svg || insert.disabled)return;
    insert.disabled=true;
    let url;
    try {
      const view=svg.viewBox.baseVal;
      // MathJax uses 1000 SVG units per em. Keep large matrices within the worksheet.
      const scale=Math.min(.024,1200/view.width,480/view.height);
      const width=Math.max(1,Math.ceil(view.width*scale)),height=Math.max(1,Math.ceil(view.height*scale));
      const copy=svg.cloneNode(true);
      copy.setAttribute('width',width);copy.setAttribute('height',height);
      copy.setAttribute('color','#f3f3f3');
      url=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(copy)],{type:'image/svg+xml'}));
      const image=new Image();image.src=url;await image.decode();
      const canvas=document.createElement('canvas');
      canvas.width=width+16;canvas.height=height+12;
      const ctx=canvas.getContext('2d');
      ctx.fillStyle='#292929';ctx.fillRect(0,0,canvas.width,canvas.height);
      ctx.drawImage(image,8,6);
      const png=await new Promise(resolve=>canvas.toBlob(resolve,'image/png'));
      if(!png)throw Error();
      if(dialog.open) {paste(await png.arrayBuffer());dialog.close();}
    } catch {message.textContent='The equation could not be inserted. Try again.';insert.disabled=false;}
    finally {if(url)URL.revokeObjectURL(url);}
  };
  try {await loadSheetMath();renderer=window.MathJax;if(dialog.open)render();}
  catch {if(dialog.open)message.textContent='The equation renderer could not load. Reopen the dialog to retry.';}
}
