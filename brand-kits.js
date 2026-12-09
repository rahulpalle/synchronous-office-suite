const slideBrandKey='synchronous.slideBrands';
const slideColor=value=>typeof value==='string' && /^[0-9a-f]{6}$/i.test(value)?value.toUpperCase():null;
const brandAccents=['82C8FF','68C3AF','F8C177','BEA5F3','EC91A9','79CADA'];
const brandPresets=[
  ['Midnight studio','Rubik','Carlito','121923 F1F6FF 82C8FF 68C3AF F8C177 BEA5F3 EC91A9 79CADA'],
  ['Editorial','Liberation Serif','Liberation Sans','FCF6EA 30261F A23B37 365B78 827443 BD7542 675477 50736B'],
  ['Evergreen','Caladea','Noto Sans','EDF4E8 192B21 396645 946542 56788B 8B5368 626743 635784'],
  ['Orbit','DejaVu Sans','Carlito','15172E F1EFFF AC9AFF 73D6D1 FFACAE 9CBEFF F6D38B B6DB95'],
  ['Cobalt','Rubik','Liberation Sans','F0F5FF 132743 275BBC 208582 B05265 AC7331 6D57A8 518242'],
  ['Terracotta','Georgia','Carlito','FFF4E8 38251E AE553F 5E7963 567C96 9A6A29 865A80 5F666A'],
  ['Graphite','Liberation Sans Narrow','Liberation Sans','202124 FAFAF7 CBD1D8 879DB2 D6B785 A9BCAB BE9CA8 B0A5C3'],
  ['Lagoon','Carlito','Noto Sans','073840 E5FFFC 70E0CC F6BF72 A6CBFF F2A6BA C9DF80 C0AAE6'],
  ['Marigold','Caladea','Liberation Sans','FFF7D9 342C1B B77813 43747B 9A5059 52724A 765886 57789D'],
  ['Gallery','DejaVu Serif','Noto Sans','F5F0FA 2F233B 79539B A95C71 547495 637B60 A26D39 478681'],
  ['Blueprint','Liberation Mono','Carlito','132B44 EAF4FF 85C2FF F9B883 81DBBE D7A6E7 F39B9F C9D882'],
  ['Rosewood','Georgia','Noto Serif','38232C FFF2EA F4B1A5 D9B978 A9C7A5 9CC0DB C9B0E8 E8C8A5']
].map(([name,headingFont,font,palette],i)=>{
  const [background,text,...accents]=palette.split(' ');
  return {id:'preset-'+i,name,headingFont,font,colors:[background,text,accents[0]],accents,logo:''};
});

function slideBrandLogo(value){
  return typeof value==='string' && value.length<=132000 && /^data:image\/png;base64,iVBORw0KGgo[A-Za-z0-9+/]*={0,2}$/.test(value)?value:'';
}
function normalizeBrand(brand){
  if(!brand || typeof brand.name!=='string' || !brand.name.trim() || brand.name.length>70 ||
    !officeFontFamilies.includes(brand.font) || !Array.isArray(brand.colors) ||
    brand.colors.length!==3 || !brand.colors.every(slideColor))return null;
  const headingFont=brand.headingFont ?? brand.font;
  const colors=brand.colors.map(slideColor);
  const accents=brand.accents ?? [colors[2],...brandAccents.slice(1)];
  if(!officeFontFamilies.includes(headingFont) || !Array.isArray(accents) || accents.length!==6 ||
    !accents.every(slideColor) || slideColor(accents[0])!==colors[2] || (brand.logo && !slideBrandLogo(brand.logo)))return null;
  return {name:brand.name.trim(),font:brand.font,headingFont,colors,accents:accents.map(slideColor),logo:slideBrandLogo(brand.logo)};
}
function slideBrands(){
  try{
    const data=JSON.parse(workspaceStorage.getItem(slideBrandKey) || '[]');
    return data.flatMap(brand=>{
      const style=normalizeBrand(brand);
      return style && typeof brand.id==='string'?[{...style,id:brand.id,isDefault:brand.isDefault===true}]:[];
    });
  }catch{return [];}
}
function availableBrands(){return [...slideBrands(),...brandPresets];}
function fillBrandPicker(picker,emptyLabel,selectDefault=false){
  const saved=slideBrands();
  picker.replaceChildren(new Option(emptyLabel,''));
  for(const [label,items] of [['My kits',saved],['Starter kits',brandPresets]]){
    if(!items.length)continue;
    const group=element('optgroup');group.label=label;
    for(const brand of items)group.append(new Option(brand.name,brand.id));
    picker.append(group);
  }
  if(selectDefault)picker.value=saved.find(brand=>brand.isDefault)?.id || '';
}
async function prepareBrandLogo(file){
  if(file.size>2*1024*1024)throw Error('Choose a logo under 2 MB.');
  const image=await createImageBitmap(file);
  try{
    const canvas=document.createElement('canvas');canvas.width=320;canvas.height=120;
    const scale=Math.min(320/image.width,120/image.height);
    const width=image.width*scale,height=image.height*scale;
    canvas.getContext('2d').drawImage(image,(320-width)/2,(120-height)/2,width,height);
    const value=slideBrandLogo(canvas.toDataURL('image/png'));
    if(!value)throw Error('This logo is too detailed. Choose a smaller image.');
    return value;
  }finally{image.close();}
}
function manageSlideBrands(back){
  const dialog=slideLibraryDialog('Brand kits');
  const picker=field('Saved kit','select','',dialog),editor=element('div');
  const importFile=element('input');importFile.type='file';importFile.accept='.json,application/json';importFile.hidden=true;
  const tools=element('div','','actions');
  tools.append(button('Import kit',()=>importFile.click()));
  if(back)tools.append(button('Back to templates',()=>{dialog.close();back();}));
  dialog.append(tools,importFile,editor);
  function list(id=''){
    fillBrandPicker(picker,'New brand kit');picker.value=id;
    edit(availableBrands().find(kit=>kit.id===id));
  }
  function edit(source){
    const existing=source && slideBrands().find(kit=>kit.id===source.id);
    const initial=source || brandPresets[0];
    const form=element('form'),name=field('Brand name','input',source?.name || '',form);
    name.required=true;name.maxLength=70;
    const fonts=element('div','','brand-typography');
    function fontField(label,value){
      const select=field(label,'select','',fonts);
      for(const font of [...officeFontFamilies].sort()) select.add(new Option(font));
      select.value=value;return select;
    }
    const heading=fontField('Heading font',initial.headingFont),body=fontField('Body font',initial.font);
    form.append(fonts);
    const palette=element('div','','slide-brand-palette');
    const controls=['Background','Text','Accent','Accent 2','Accent 3','Accent 4','Accent 5','Accent 6'].map((label,i)=>{
      const input=field(label,'input','',palette);input.type='color';
      input.value='#'+[...initial.colors.slice(0,2),...initial.accents][i];return input;
    });
    form.append(palette);
    const preview=element('div','','brand-preview'),title=element('strong'),sample=element('span','Body text'),swatches=element('span','','brand-swatches');
    const logoImage=element('img','','slide-brand-logo');logoImage.alt='Brand logo';
    preview.append(logoImage,title,sample,swatches);form.append(preview);
    let logo=initial.logo;
    function draw(){
      title.textContent=name.value.trim() || 'Heading';
      title.style.fontFamily=heading.value;sample.style.fontFamily=body.value;
      preview.style.background=controls[0].value;preview.style.color=controls[1].value;
      swatches.replaceChildren(...controls.slice(2).map(input=>{const swatch=element('i');swatch.style.background=input.value;return swatch;}));
      logoImage.hidden=!logo;if(logo)logoImage.src=logo;else logoImage.removeAttribute('src');
    }
    form.oninput=draw;draw();
    const upload=field('Upload logo','input','',form);upload.type='file';upload.accept='image/png,image/jpeg,image/webp';
    const useDefault=field('Use by default for new templates','input','',form);useDefault.type='checkbox';useDefault.checked=Boolean(existing?.isDefault);
    const status=element('p');status.setAttribute('role','status');
    const submit=element('button','Save brand kit','primary');submit.type='submit';
    upload.onchange=async()=>{
      const file=upload.files[0];if(!file)return;
      upload.disabled=submit.disabled=true;
      try{logo=await prepareBrandLogo(file);draw();status.textContent='';}
      catch(error){status.textContent=error.message;}
      finally{upload.disabled=submit.disabled=false;upload.value='';}
    };
    function definition(){
      const values=controls.map(input=>input.value.slice(1).toUpperCase());
      return {name:name.value.trim(),font:body.value,headingFont:heading.value,colors:values.slice(0,3),accents:values.slice(2),logo};
    }
    form.onsubmit=async event=>{
      event.preventDefault();if(submit.disabled || !name.value.trim())return;
      submit.disabled=true;
      try{
        const kits=slideBrands(),id=existing?.id || crypto.randomUUID();
        if(existing && JSON.stringify(kits.find(kit=>kit.id===id))!==JSON.stringify(existing))throw Error('This kit changed. Select it again before saving.');
        const kit={...definition(),id,isDefault:useDefault.checked};
        const updated=kits.filter(item=>item.id!==id).map(item=>kit.isDefault?{...item,isDefault:false}:item);
        workspaceStorage.setItem(slideBrandKey,JSON.stringify([...updated,kit]));
        if(window.betaAccount)await betaFlush();
        list(id);editor.querySelector('[role=status]').textContent='Brand kit saved.';
      }catch(error){status.textContent=error.message;}
      finally{submit.disabled=false;}
    };
    const actions=element('div','','actions');
    actions.append(submit,button('Remove logo',()=>{logo='';draw();}),button('Export kit',()=>{
      if(!name.value.trim()){name.focus();return;}
      downloadFile(name.value.trim()+'.brand.json','application/json',JSON.stringify({version:1,brand:definition()},null,2));
    }));
    if(existing){
      actions.append(button('Duplicate kit',()=>{picker.value='';edit({...definition(),name:(name.value.trim().slice(0,65)+' copy')});}));
      actions.append(button('Delete brand kit',async()=>{
        if(!await workspaceConfirm('Delete this brand kit?','Delete brand kit'))return;
        try{
          workspaceStorage.setItem(slideBrandKey,JSON.stringify(slideBrands().filter(item=>item.id!==existing.id)));
          if(window.betaAccount)await betaFlush();list();
        }catch(error){status.textContent=error.message;}
      }));
    }
    form.append(actions,status);editor.replaceChildren(form);
  }
  importFile.onchange=async()=>{
    const file=importFile.files[0];if(!file)return;
    try{
      if(file.size>150000)throw Error('Choose a brand kit under 150 KB.');
      const data=JSON.parse(await file.text()),brand=normalizeBrand(data.brand);
      if(data.version!==1 || !brand)throw Error('Choose a Synchronous brand kit JSON file.');
      if(brand.logo){
        const png=Uint8Array.from(atob(brand.logo.split(',')[1]),character=>character.charCodeAt(0));
        brand.logo=await prepareBrandLogo(new Blob([png],{type:'image/png'}));
      }
      picker.value='';edit(brand);
      editor.querySelector('[role=status]').textContent='Kit imported. Save to add it to your workspace.';
    }catch(error){editor.querySelector('[role=status]').textContent=error.message;}
    finally{importFile.value='';}
  };
  picker.onchange=()=>list(picker.value);list();
}
