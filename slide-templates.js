const slideTemplates=[
  {name:'Project update',colors:['121923','F1F6FF','82C8FF'],font:'Arial',slides:[
    ['Project update','Reporting period · Team','cover'],
    ['Progress at a glance','Completed milestones\nCurrent focus','columns','Upcoming milestones\nDependencies'],
    ['Decisions and next steps','Decision · Owner · Due date','standard']]},
  {name:'Pitch deck',colors:['23162A','FFF0F6','FFA9C5'],font:'Georgia',slides:[
    ['Company name','One sentence about what you do','cover'],
    ['The opportunity','Who has the problem?\nWhat is changing?','columns','What makes now the right time?'],
    ['Our solution','Show what changes for the customer.','standard'],
    ['Traction and the ask','Share the evidence and what you need to move forward.','standard']]},
  {name:'Research brief',colors:['F1F5EB','14281A','397650'],font:'Georgia',slides:[
    ['Research brief','Research question · Date','cover'],
    ['Method','Participants and scope','columns','How the evidence was collected'],
    ['Findings','Summarize the strongest evidence.','standard'],
    ['Implications','Recommendations and open questions.','standard']]},
  {name:'Client proposal',colors:['152621','EAF8EE','91DEC3'],font:'Arial',slides:[
    ['Client proposal','Prepared for · Date','cover'],
    ['Scope and outcomes','What we’ll deliver','columns','How we’ll measure success'],
    ['Timeline and investment','Milestones, responsibilities and costs.','standard']]},
  {name:'Workshop',colors:['291D16','FFF0E2','FFBC83'],font:'Arial',slides:[
    ['Workshop','Topic · Session date','cover'],['Agenda','Objectives and time blocks','standard'],
    ['Activity','Instructions','columns','Discussion prompts'],['Takeaways','Actions to practice after the session.','standard']]},
  {name:'Portfolio',colors:['181729','F3F0FF','B7A3FD'],font:'Georgia',slides:[
    ['Selected work','Name · Discipline','cover'],['Case study','Context and challenge','columns','Process and results'],
    ['Contact','How to get in touch','standard']]}
];
const slideBrandKey='synchronous.slideBrands';
const slideBrandFonts=['Arial','Georgia','Verdana','Courier New'];
const slideColor=value=>typeof value==='string' && /^[0-9a-f]{6}$/i.test(value)?value.toUpperCase():null;
function slideBrandLogo(value){
  if(typeof value!=='string' || value.length>132000 || !/^data:image\/png;base64,[A-Za-z0-9+/]+={0,2}$/.test(value))return '';
  return value;
}
function slideBrands(){
  try{
    const kits=JSON.parse(workspaceStorage.getItem(slideBrandKey) || '[]');
    return Array.isArray(kits)?kits.filter(brand=>brand && typeof brand.id==='string' && typeof brand.name==='string' &&
      slideBrandFonts.includes(brand.font) && Array.isArray(brand.colors) && brand.colors.length===3 && brand.colors.every(slideColor)):[];
  }catch{return [];}
}
function slideLibraryDialog(title){
  const dialog=element('dialog','','slide-library-dialog');
  const header=element('header');
  header.append(element('h2',title),ribbonTool('Close','close',()=>dialog.close()));
  dialog.setAttribute('aria-label',title);dialog.append(header);
  document.body.append(dialog);
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});dialog.showModal();
  return dialog;
}
function chooseSlideTemplate(){
  const dialog=slideLibraryDialog('Slide templates');
  const kit=field('Brand kit','select','',dialog);
  kit.append(new Option('Use template styling',''),...slideBrands().map(item=>new Option(item.name,item.id)));
  dialog.append(button('Manage brand kits',()=>{dialog.close();manageSlideBrands(chooseSlideTemplate);}));
  const grid=element('div','','slide-template-grid');dialog.append(grid);
  const saved=files.filter(file=>file.type==='Slide' && file.slideTemplate && !file.trash);
  if(saved.length){
    const library=element('div','','slide-template-grid');
    for(const source of saved){
      const use=button('Use '+source.name,async()=>{
        use.disabled=true;
        try{
          const {content,officeBlob,officeExtension,slideBrand}=source;
          const copy={...create('Slide',source.name+' copy',structuredClone(content)),officeBlob,officeExtension,slideBrand};
          if(officeBlob){
            copy.officeOriginal={key:officeBlob,at:Date.now()};
            if(!save([...files,copy]))return;
            if(window.betaAccount)await betaFlush();
          }
          dialog.close();openWorkspaceFile(copy,!officeBlob);
        }catch(error){workspaceAlert(error.message);}
        finally{use.disabled=false;}
      },'slide-template-card');
      library.append(use);
    }
    dialog.append(element('h3','Workspace templates'),library);
  }
  function draw(){
    const brand=slideBrands().find(item=>item.id===kit.value);
    grid.replaceChildren(...slideTemplates.map(template=>{
      const styling=brand || template;
      const card=button('',()=>{
        const [background,color,accent]=styling.colors;
        const content=template.slides.map(([title,body,layout,right=''])=>[title,body,layout,right,
          {font:styling.font,background,color,accent}]);
        const file={...create('Slide',template.name,content),
          slideBrand:{name:styling.name,font:styling.font,colors:styling.colors,logo:slideBrandLogo(brand?.logo)}};
        dialog.close();
        openWorkspaceFile(file,true);
      },'slide-template-card');
      const preview=element('span',template.name,'slide-template-preview');
      preview.style.backgroundColor='#'+styling.colors[0];
      preview.style.color='#'+styling.colors[1];
      preview.style.borderInlineStartColor='#'+styling.colors[2];
      preview.style.fontFamily=styling.font;
      card.setAttribute('aria-label',template.name+' template');
      card.append(preview,element('span',template.slides.length+' slides'));
      return card;
    }));
  }
  kit.onchange=draw;draw();
}
function manageSlideBrands(back){
  const dialog=slideLibraryDialog('Brand kits'),editor=element('div');
  const picker=field('Saved kit','select','',dialog);
  if(back)dialog.append(button('Back to templates',()=>{dialog.close();back();}));
  dialog.append(editor);
  function list(selected=''){
    picker.replaceChildren(new Option('New brand kit',''),...slideBrands().map(kit=>new Option(kit.name,kit.id)));
    picker.value=selected;edit();
  }
  function edit(){
    const existing=slideBrands().find(item=>item.id===picker.value);
    const form=element('form'),name=field('Brand name','input',existing?.name || '',form);
    name.required=true;name.maxLength=70;
    const font=field('Brand font','select','',form);
    font.append(...slideBrandFonts.map(value=>new Option(value)));
    font.value=existing?.font || 'Arial';
    const palette=element('div','','slide-brand-palette');
    const colors=['Slide background','Slide text','Accent'].map((label,i)=>{
      const color=field(label,'input','',palette);
      color.type='color';color.value='#'+(existing?.colors || ['121923','F1F6FF','82C8FF'])[i];return color;
    });
    form.append(palette);
    let logo=slideBrandLogo(existing?.logo);
    const preview=element('img','','slide-brand-logo');preview.alt='Brand logo';preview.hidden=!logo;if(logo)preview.src=logo;
    const upload=field('Upload logo','input','',form);
    upload.type='file';upload.accept='image/png,image/jpeg,image/webp';
    const status=element('p');status.setAttribute('role','status');
    const submit=element('button','Save brand kit','primary');submit.type='submit';
    upload.onchange=async()=>{
      const input=upload.files[0];if(!input)return;
      upload.disabled=submit.disabled=true;
      try{
        if(input.size>2*1024*1024)throw Error('Choose a logo under 2 MB.');
        const image=await createImageBitmap(input);
        try{
          const canvas=document.createElement('canvas');canvas.width=320;canvas.height=120;
          const scale=Math.min(320/image.width,120/image.height);
          const width=image.width*scale,height=image.height*scale;
          canvas.getContext('2d').drawImage(image,(320-width)/2,(120-height)/2,width,height);
          const encoded=slideBrandLogo(canvas.toDataURL('image/png'));
          if(!encoded)throw Error('This logo is too detailed. Choose a simpler image.');
          logo=encoded;preview.src=encoded;preview.hidden=false;status.textContent='';
        }finally{image.close();}
      }catch(error){status.textContent=error.message;}
      finally{upload.disabled=submit.disabled=false;upload.value='';}
    };
    form.onsubmit=event=>{
      event.preventDefault();
      if(!name.value.trim())return;
      const kits=slideBrands(),id=existing?.id || crypto.randomUUID();
      if(!existing && kits.length>=8){status.textContent='You can store up to eight brand kits.';return;}
      try{
        const kit={id,name:name.value.trim(),font:font.value,colors:colors.map(input=>input.value.slice(1).toUpperCase()),logo};
        workspaceStorage.setItem(slideBrandKey,JSON.stringify([...kits.filter(item=>item.id!==id),kit]));
        list(id);
        editor.querySelector('[role=status]').textContent='Brand kit saved.';
      }catch(error){status.textContent=error.message;}
    };
    const actions=element('div','','actions');
    actions.append(submit,button('Remove logo',()=>{logo='';preview.removeAttribute('src');preview.hidden=true;}));
    if(existing)actions.append(button('Delete brand kit',async()=>{
      if(!await workspaceConfirm('Delete this brand kit?','Delete brand kit'))return;
      try{workspaceStorage.setItem(slideBrandKey,JSON.stringify(slideBrands().filter(kit=>kit.id!==existing.id)));list();}
      catch(error){status.textContent=error.message;}
    }));
    form.append(preview,actions,status);editor.replaceChildren(form);
  }
  picker.onchange=edit;list();
}
