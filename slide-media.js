const presentationNS='http://schemas.openxmlformats.org/presentationml/2006/main';
function presentationSlides(pkg){
  const path='ppt/presentation.xml',doc=pkg.doc(path);
  return pkg.nodes(doc,'sldId').map(node=>pkg.linked(path,node));
}
function slideSound(pkg,path){
  const slide=pkg.doc(path),transition=pkg.nodes(slide,'transition')[0],action=transition && pkg.nodes(transition,'sndAc')[0],sound=action && pkg.nodes(action,'snd')[0];
  const rid=sound?.getAttributeNS(officeRelationships,'embed');
  const relPath=pkg.relPath(path),rels=pkg.doc(relPath),rel=rid && pkg.nodes(rels,'Relationship').find(r=>r.getAttribute('Id')===rid);
  const media=rel?pkg.target(path,rel):null;
  return {slide,transition,action,rels,relPath,media,rel};
}
function setSlideSound(pkg,path,wav){
  let {slide,transition,action,rels,relPath,media,rel}=slideSound(pkg,path);
  if(action)action.remove();
  if(rel && /^ppt\/media\/scout-narration-[\da-f-]+\.wav$/.test(media) && !pkg.nodes(slide,'snd').some(n=>n.getAttributeNS(officeRelationships,'embed')===rel.getAttribute('Id'))){
    // Keep referenced assets in case another slide reused this audio through its own relationship.
    rel.remove();
    const stillLinked=Object.keys(pkg.parts).filter(p=>p.endsWith('.rels') && p!==relPath).some(p=>{
      const owner=p.replace('/_rels/','/').replace(/\.rels$/,'');
      return pkg.nodes(pkg.doc(p),'Relationship').some(r=>r.getAttribute('TargetMode')!=='External' && /scout-narration-/.test(r.getAttribute('Target')) && pkg.target(owner,r)===media);
    });
    if(!stillLinked)delete pkg.parts[media];
  }
  if(wav){
    const id=crypto.randomUUID(),name='scout-narration-'+id+'.wav',rid='narration'+id.replaceAll('-','');
    const add=(parent,name)=>parent.appendChild(slide.createElementNS(presentationNS,'p:'+name));
    if(!transition){
      transition=slide.createElementNS(presentationNS,'p:transition');
      slide.documentElement.insertBefore(transition,Array.from(slide.documentElement.children).find(n=>['timing','extLst'].includes(n.localName)) || null);
    }
    const action=slide.createElementNS(presentationNS,'p:sndAc');
    transition.insertBefore(action,Array.from(transition.children).find(n=>n.localName==='extLst') || null);
    const sound=add(add(action,'stSnd'),'snd');sound.setAttributeNS(officeRelationships,'r:embed',rid);sound.setAttribute('name','Narration');
    const link=rels.createElementNS(rels.documentElement.namespaceURI,'Relationship');
    link.setAttribute('Id',rid);link.setAttribute('Type',officeRelationships+'/audio');link.setAttribute('Target','../media/'+name);
    rels.documentElement.append(link);pkg.parts['ppt/media/'+name]=wav;
    const types=pkg.doc('[Content_Types].xml');
    if(!pkg.nodes(types,'Default').some(n=>n.getAttribute('Extension')?.toLowerCase()==='wav')){
      const type=types.createElementNS(types.documentElement.namespaceURI,'Default');
      type.setAttribute('Extension','wav');type.setAttribute('ContentType','audio/wav');types.documentElement.append(type);pkg.saveXml('[Content_Types].xml',types);
    }
  }
  pkg.saveXml(path,slide);pkg.saveXml(relPath,rels);
}
async function narrationWav(blob){
  if(blob.size>12*1024*1024)throw Error('Choose an audio clip under 12 MB.');
  const ctx=new AudioContext({sampleRate:24000});
  try{
    const audio=await ctx.decodeAudioData(await blob.arrayBuffer());
    if(audio.duration>120)throw Error('Choose up to two minutes of audio per slide.');
    const size=audio.length*2,buf=new ArrayBuffer(44+size),v=new DataView(buf);
    const tag=(i,text)=>[...text].forEach((c,j)=>v.setUint8(i+j,c.charCodeAt(0)));
    tag(0,'RIFF');v.setUint32(4,36+size,true);tag(8,'WAVE');tag(12,'fmt ');v.setUint32(16,16,true);
    v.setUint16(20,1,true);v.setUint16(22,1,true);v.setUint32(24,audio.sampleRate,true);v.setUint32(28,audio.sampleRate*2,true);
    v.setUint16(32,2,true);v.setUint16(34,16,true);tag(36,'data');v.setUint32(40,size,true);
    const channels=Array.from({length:audio.numberOfChannels},(_,i)=>audio.getChannelData(i));
    for(let i=0;i<audio.length;i++){let sum=0;for(const c of channels)sum+=c[i];const s=Math.max(-1,Math.min(1,sum/channels.length));v.setInt16(44+2*i,Math.round(s*(s<0?32768:32767)),true);}
    return new Uint8Array(buf);
  }finally{await ctx.close();}
}
async function slideNarration(file){
  try{
    const source=file.officeBlob?await savedOfficeBlob(file):powerpointPackage(file);
    const pkg=await editableOfficePackage(source),paths=presentationSlides(pkg),dialog=$('file-action-dialog'),form=element('form');
    $('file-action-title').textContent='Slide narration';
    const select=field('Slide','select','',form);
    paths.forEach((p,i)=>{const text=pkg.nodes(pkg.doc(p),'t')[0]?.textContent || '';select.add(new Option('Slide '+(i+1)+(text?' · '+text.slice(0,55):''),p));});
    const audio=element('audio');audio.controls=true;audio.setAttribute('aria-label','Narration preview');form.append(audio);
    const picker=field('Audio file','input','',form);picker.type='file';picker.accept='audio/*';
    const status=element('p');status.setAttribute('role','status');
    const record=button('Record microphone',toggleRecording),remove=button('Remove narration',()=>commit(null)),save=element('button','Save narration','primary');
    const actions=element('div','','messages-compose-actions');actions.append(record,remove,save);form.append(status,actions);
    $('file-action-body').replaceChildren(form);dialog.showModal();
    let recorder,stream,clip,url,stopTimer,busy=false,closed=false;
    function preview(blob){audio.pause();audio.removeAttribute('src');if(url)URL.revokeObjectURL(url);url=null;audio.hidden=!blob;
      if(blob){url=URL.createObjectURL(blob);audio.src=url;}}
    function refresh(){clip=null;picker.value='';const {media}=slideSound(pkg,select.value),data=pkg.parts[media];preview(data?new Blob([data],{type:'audio/wav'}):null);
      save.disabled=true;remove.disabled=!data;status.textContent=data?'This slide has embedded audio.':'Choose audio or record up to two minutes.';}
    function choose(blob){if(!blob)return;clip=blob;preview(blob);save.disabled=false;status.textContent='Ready to save.';}
    picker.onchange=()=>choose(picker.files[0]);select.onchange=refresh;
    function stop(){clearTimeout(stopTimer);if(recorder?.state==='recording')recorder.stop();stream?.getTracks().forEach(t=>t.stop());}
    async function toggleRecording(){
      if(recorder?.state==='recording'){stop();return;}
      try{record.disabled=true;stream=await navigator.mediaDevices.getUserMedia({audio:true});if(closed){stop();return;}
        recorder=new MediaRecorder(stream);const chunks=[];recorder.ondataavailable=e=>{if(e.data.size)chunks.push(e.data);};
        recorder.onstop=()=>{stream?.getTracks().forEach(t=>t.stop());if(!closed){select.disabled=picker.disabled=false;record.textContent='Record microphone';choose(new Blob(chunks,{type:recorder.mimeType}));}};
        recorder.start();stopTimer=setTimeout(stop,119000);record.textContent='Stop recording';select.disabled=picker.disabled=save.disabled=remove.disabled=true;status.textContent='Recording…';
      }catch(error){stop();status.textContent=error.message;}finally{record.disabled=false;}
    }
    async function commit(blob){
      if(busy)return;busy=true;save.disabled=remove.disabled=record.disabled=select.disabled=picker.disabled=true;
      try{const bytes=blob?await narrationWav(blob):null;if(closed)return;
        const edited=await editableOfficePackage(source);setSlideSound(edited,select.value,bytes);
        const output=edited.blob();if(output.size>12*1024*1024)throw Error('The narrated deck exceeds the 12 MB editing limit. Use a shorter clip.');
        await commitOfficeBlob({...file,officeExtension:'pptx'},file,output);if(!closed)dialog.close();
      }catch(error){status.textContent=error.message;}finally{busy=false;save.disabled=!clip;remove.disabled=!slideSound(pkg,select.value).media;record.disabled=select.disabled=picker.disabled=false;}
    }
    form.onsubmit=e=>{e.preventDefault();if(clip)commit(clip);};afterWorkspaceDialogClose(dialog,()=>{closed=true;stop();preview(null);});refresh();
  }catch(e){workspaceAlert(e.message);}
}
async function presentationAudioTracks(blob){
  const archive=await readOfficeArchive(blob);
  if(!archive.names.some(path=>/^ppt\/media\/.*\.(wav|mp3|m4a)$/i.test(path)))return [];
  const pkg=await editableOfficePackage(blob);
  return presentationSlides(pkg).map(path=>{
    const {media}=slideSound(pkg,path);
    return media && pkg.parts[media]?new Blob([pkg.parts[media]],{type:media.endsWith('.mp3')?'audio/mpeg':media.endsWith('.m4a')?'audio/mp4':'audio/wav'}):null;
  });
}
function slideObjects(pkg,doc){
  return pkg.nodes(doc,'cNvPr').filter(n=>/^[1-9]\d*$/.test(n.getAttribute('id')) && ['sp','pic','graphicFrame','cxnSp','grpSp'].includes(n.parentNode.parentNode.localName))
    .map(n=>({id:n.getAttribute('id'),name:n.getAttribute('name') || 'Object '+n.getAttribute('id')}));
}
function addSlideTrigger(pkg,path,source,target,hide){
  const doc=pkg.doc(path),allowed=new Set(slideObjects(pkg,doc).map(s=>s.id));
  if(!allowed.has(source) || !allowed.has(target) || source===target)throw Error('Choose two different objects on this slide.');
  let next=Math.max(0,...pkg.nodes(doc,'cTn').map(n=>Number(n.getAttribute('id')) || 0))+1;
  function add(parent,tag,attrs={}){const node=doc.createElementNS(presentationNS,'p:'+tag);for(const [k,v] of Object.entries(attrs))node.setAttribute(k,v);parent.append(node);return node;}
  function child(parent,tag){return Array.from(parent.children).find(n=>n.localName===tag) || add(parent,tag);}
  let timing=pkg.nodes(doc,'timing')[0];
  if(!timing){timing=doc.createElementNS(presentationNS,'p:timing');doc.documentElement.insertBefore(timing,pkg.nodes(doc,'extLst').find(n=>n.parentNode===doc.documentElement) || null);}
  let root=pkg.nodes(timing,'cTn').find(n=>n.getAttribute('nodeType')==='tmRoot');
  if(!root){
    if(timing.children.length)throw Error('This slide has a custom timeline that cannot be extended.');
    root=add(add(add(timing,'tnLst'),'par'),'cTn',{id:next++,dur:'indefinite',restart:'never',nodeType:'tmRoot'});
  }
  const seq=add(child(root,'childTnLst'),'seq',{concurrent:'1',nextAc:'seek'});
  const interactive=add(seq,'cTn',{id:next++,restart:'whenNotActive',fill:'hold',evtFilter:'cancelBubble',nodeType:'interactiveSeq'});
  const cond=add(add(interactive,'stCondLst'),'cond',{evt:'onClick',delay:'0'});
  add(add(cond,'tgtEl'),'spTgt',{spid:source});
  const layer=parent=>{const level=add(add(child(parent,'childTnLst'),'par'),'cTn',{id:next++,fill:'hold'});
    add(add(level,'stCondLst'),'cond',{delay:'0'});return level;};
  const effect=layer(layer(layer(interactive)));
  for(const [k,v] of Object.entries({presetID:'1',presetClass:hide?'exit':'entr',presetSubtype:'0',nodeType:'clickEffect'}))effect.setAttribute(k,v);
  const set=add(child(effect,'childTnLst'),'set'),behavior=add(set,'cBhvr'),time=add(behavior,'cTn',{id:next++,dur:'1',fill:'hold'});
  add(add(time,'stCondLst'),'cond',{delay:'0'});add(add(behavior,'tgtEl'),'spTgt',{spid:target});
  add(add(behavior,'attrNameLst'),'attrName').textContent='style.visibility';add(add(set,'to'),'strVal',{val:hide?'hidden':'visible'});
  pkg.saveXml(path,doc);
}
async function slideTriggerDialog(file){
  try{
    const sourceBlob=file.officeBlob?await savedOfficeBlob(file):powerpointPackage(file);
    const pkg=await editableOfficePackage(sourceBlob);
    const paths=presentationSlides(pkg),dialog=$('file-action-dialog'),form=element('form');$('file-action-title').textContent='Object click animation';
    const slide=field('Slide','select','',form);paths.forEach((p,i)=>slide.add(new Option('Slide '+(i+1),p)));
    const source=field('Click this object','select','',form),target=field('Animate this object','select','',form),effect=field('Effect','select','',form);
    effect.add(new Option('Appear','appear'));effect.add(new Option('Disappear','disappear'));
    const status=element('p');status.setAttribute('role','status');const submit=element('button','Add animation','primary');form.append(status,submit);
    function choose(){source.replaceChildren();target.replaceChildren();const shapes=slideObjects(pkg,pkg.doc(slide.value));
      for(const s of shapes){source.add(new Option(s.name,s.id));target.add(new Option(s.name,s.id));}
      target.selectedIndex=Math.min(1,shapes.length-1);submit.disabled=shapes.length<2;
      status.textContent=submit.disabled?'Add two objects to this slide first.':'';}
    slide.onchange=choose;choose();$('file-action-body').replaceChildren(form);dialog.showModal();
    form.onsubmit=async e=>{e.preventDefault();submit.disabled=true;try{const edited=await editableOfficePackage(sourceBlob);addSlideTrigger(edited,slide.value,source.value,target.value,effect.value==='disappear');
      await commitOfficeBlob({...file,officeExtension:'pptx'},file,edited.blob());dialog.close();}
      catch(error){status.textContent=error.message;}finally{submit.disabled=false;}};
  }catch(e){workspaceAlert(e.message);}
}

const slideTimelineNS='urn:synchronous:slide-timeline:1';
const timelineEffects={appear:'Appear',disappear:'Disappear',fadeIn:'Fade in',fadeOut:'Fade out',wipeIn:'Wipe in',wipeOut:'Wipe out',motion:'Motion path',spin:'Spin',scale:'Grow or shrink'};
const timelineStarts={click:'On slide click',with:'With previous',after:'After previous',object:'On object click'};
const defaultMotion='M 0 0 L 0.25 0 E';
function cleanMotionPath(value){
  const path=String(value || '').trim().replace(/,/g,' ').toUpperCase();
  if(path.length>4096)throw Error('Use a shorter motion path.');
  const parts=path.match(/[MLCZE]|[-+]?(?:\d+\.?\d*|\.\d+)(?:E[-+]?\d+)?/g) || [];
  if(parts.join('')!==path.replace(/\s/g,'') || parts[0]!=='M')throw Error('Start the path with M and use L or C for each segment.');
  const out=[];let i=0,drawn=false;
  while(i<parts.length){
    const op=parts[i++];if(op==='E'){if(i!==parts.length)throw Error('End the path after E.');break;}
    const count={M:2,L:2,C:6,Z:0}[op];if(count===undefined || (out.length && op==='M'))throw Error('Use one continuous M, L, C or Z path.');
    out.push(op);for(let k=0;k<count;k++){
      const n=Number(parts[i++]);if(!Number.isFinite(n)||Math.abs(n)>10)throw Error('Path coordinates must be within ten slide lengths.');
      out.push(String(n));
    }if(op==='L'||op==='C')drawn=true;
  }
  if(!drawn)throw Error('Add a line or curve to the path.');return out.join(' ')+' E';
}
// The native editor rewrites timing IDs and drops vendor extensions when saving.
// Recover the editable controls from representable PowerPoint timing branches.
function importSlideTimeline(doc){
  const nodes=(p,n)=>p?Array.from(p.getElementsByTagNameNS(presentationNS,n)):[];
  const child=(p,n)=>Array.from(p?.children || []).find(x=>x.localName===n);
  const layers=t=>Array.from(child(t,'childTnLst')?.children || []);
  const start=t=>child(child(t,'stCondLst'),'cond');
  const steps=[],branches=[];
  function readGroup(group,trigger){
    const rows=[];let lastStart=0,lastEnd=0;
    for(const offset of layers(group)){
      const offsetTime=child(offset,'cTn'),effects=layers(offsetTime);
      if(offset.localName!=='par' || effects.length!==1)return [];
      const effect=child(effects[0],'cTn'),behaviors=layers(effect);
      if(!effect)return [];
      const cls=effect.getAttribute('presetClass'),exit=cls==='exit';
      const animation=behaviors.find(b=>b.localName!=='set'),set=behaviors.find(b=>b.localName==='set');
      let effectName,options={};
      if(['entr','exit'].includes(cls)){
        const filter=animation?.getAttribute('filter');
        if(!set || behaviors.length!==(animation?2:1) || (animation && (animation.localName!=='animEffect' || !['fade','wipe(right)'].includes(filter)))
          || nodes(set,'attrName')[0]?.textContent!=='style.visibility' || nodes(set,'strVal')[0]?.getAttribute('val')!==(exit?'hidden':'visible'))return [];
        effectName=filter==='fade'?(exit?'fadeOut':'fadeIn'):filter?(exit?'wipeOut':'wipeIn'):exit?'disappear':'appear';
      }else if(behaviors.length===1 && animation){
        if(cls==='path' && animation.localName==='animMotion'){
          try{options.path=cleanMotionPath(animation.getAttribute('path'));}catch{return [];}effectName='motion';
        }else if(cls==='emph' && animation.localName==='animRot' && animation.hasAttribute('by')){
          effectName='spin';options.angle=Number(animation.getAttribute('by'))/60000;
        }else if(cls==='emph' && animation.localName==='animScale'){
          const by=child(animation,'by');if(!by || by.getAttribute('x')!==by.getAttribute('y'))return [];
          effectName='scale';options.percent=Number(by.getAttribute('x'))/1000;
        }else return [];
      }else return [];
      const targets=[...new Set(nodes(effect,'spTgt').map(n=>n.getAttribute('spid')))];
      if(targets.length!==1 || nodes(effect,'tgtEl').some(n=>child(n,'spTgt')?.children.length))return [];
      const nodeType=effect.getAttribute('nodeType'),when=rows.length?(nodeType==='afterEffect'?'after':nodeType==='withEffect'?'with':null)
        :trigger?'object':start(group)?.getAttribute('delay')==='indefinite'?'click':'with';
      const absolute=Number(start(offsetTime)?.getAttribute('delay') || 0),duration=animation?Number(nodes(animation,'cTn')[0]?.getAttribute('dur')):1;
      const delay=absolute-(when==='after'?lastEnd:when==='with'?lastStart:0);
      if(!when || !Number.isInteger(duration)||duration<1||duration>60000||!Number.isInteger(delay)||delay<0||delay>60000)return [];
      rows.push({target:targets[0],effect:effectName,...options,
        start:when,trigger:trigger || '',delay,duration});lastStart=absolute;lastEnd=absolute+duration;
    }
    return rows;
  }
  const root=nodes(doc,'cTn').find(n=>n.getAttribute('nodeType')==='tmRoot');
  for(const seq of layers(root)){
    const t=child(seq,'cTn'),type=t?.getAttribute('nodeType');if(!['interactiveSeq','mainSeq'].includes(type))continue;
    const groups=layers(t);
    for(const g of groups){
      const group=child(g,'cTn'),interactive=type==='interactiveSeq',cond=start(t),trigger=interactive?nodes(cond,'spTgt')[0]?.getAttribute('spid'):'';
      if(!group || (interactive && (!trigger || cond?.getAttribute('evt')!=='onClick' || groups.length!==1)))continue;
      const branch=interactive?t:group;
      if(nodes(branch,'cTn').some(n=>['repeatCount','repeatDur','autoRev','accel','decel','spd'].some(a=>n.hasAttribute(a))))continue;
      const rows=readGroup(group,trigger);if(rows.length){steps.push(...rows);branches.push(branch.getAttribute('id'));}
    }
  }
  return {steps,branches};
}
function readSlideTimeline(doc){
  const mark=doc.getElementsByTagNameNS(slideTimelineNS,'timeline')[0];
  if(!mark)return importSlideTimeline(doc);
  const data=JSON.parse(mark.textContent);
  if(!Array.isArray(data.steps)||data.steps.length>128||!Array.isArray(data.branches))throw Error('Cannot read the saved slide timeline.');
  return data;
}
function writeSlideTimeline(pkg,path,steps){
  const doc=pkg.doc(path),old=readSlideTimeline(doc),ids=new Set(slideObjects(pkg,doc).map(s=>s.id));
  if(steps.length>128)throw Error('A timeline supports up to 128 effects per slide.');
  for(const s of steps){
    if(!ids.has(s.target)||!Object.hasOwn(timelineEffects,s.effect)||!Object.hasOwn(timelineStarts,s.start))throw Error('Choose an available object, effect and start.');
    if(s.start==='object' && (!ids.has(s.trigger)||s.trigger===s.target))throw Error('Choose a different object to trigger this effect.');
    if(![s.delay,s.duration].every(n=>Number.isInteger(n)&&n>=0&&n<=60000)||s.duration<1)throw Error('Use a duration above zero and timing values up to 60 seconds.');
  }
  function add(p,tag,attrs={}){const n=doc.createElementNS(presentationNS,'p:'+tag);for(const [k,v] of Object.entries(attrs))n.setAttribute(k,v);p.append(n);return n;}
  function child(p,tag){return Array.from(p.children).find(n=>n.localName===tag)||add(p,tag);}
  for(const n of pkg.nodes(doc,'cTn'))if(old.branches.includes(n.getAttribute('id')))n.parentNode.remove();
  doc.getElementsByTagNameNS(slideTimelineNS,'timeline')[0]?.parentNode.remove();
  if(!steps.length){pkg.saveXml(path,doc);return;}
  let timing=pkg.nodes(doc,'timing')[0];
  if(!timing){timing=add(doc.documentElement,'timing');const ext=Array.from(doc.documentElement.children).find(n=>n.localName==='extLst');if(ext)ext.before(timing);}
  let serial=pkg.nodes(doc,'cTn').reduce((max,n)=>Math.max(max,Number(n.getAttribute('id'))||0),0);
  const time=(p,attrs)=>add(p,'cTn',{id:++serial,...attrs});
  function condition(t,delay,evt,target){
    const c=add(child(t,'stCondLst'),'cond',evt?{evt,delay}:{delay});
    if(target)add(add(c,'tgtEl'),'spTgt',{spid:target});return c;
  }
  function layer(parent,delay,attrs={}){
    const t=time(add(child(parent,'childTnLst'),'par'),{fill:'hold',...attrs});condition(t,delay);return t;
  }
  let root=pkg.nodes(timing,'cTn').find(n=>n.getAttribute('nodeType')==='tmRoot');
  if(!root){
    if(timing.children.length)throw Error('This presentation uses a custom timing root.');
    root=time(add(add(timing,'tnLst'),'par'),{dur:'indefinite',restart:'never',nodeType:'tmRoot'});
  }
  let main=pkg.nodes(root,'cTn').find(n=>n.getAttribute('nodeType')==='mainSeq'),group,lastStart=0,lastEnd=0;
  function mainSequence(){
    if(main)return main;
    const seq=add(child(root,'childTnLst'),'seq',{concurrent:'1',nextAc:'seek'});main=time(seq,{dur:'indefinite',nodeType:'mainSeq'});
    for(const [name,evt] of [['prevCondLst','onPrev'],['nextCondLst','onNext']])add(add(add(add(seq,name),'cond',{evt,delay:'0'}),'tgtEl'),'sldTgt');
    return main;
  }
  const branches=[];
  for(const s of steps){
    if(s.start==='object'){
      const seq=add(child(root,'childTnLst'),'seq',{concurrent:'1',nextAc:'seek'});
      const t=time(seq,{restart:'whenNotActive',fill:'hold',evtFilter:'cancelBubble',nodeType:'interactiveSeq'});
      branches.push(t.getAttribute('id'));condition(t,0,'onClick',s.trigger);group=layer(t,0);lastStart=lastEnd=0;
    }else if(s.start==='click'||!group){
      group=layer(mainSequence(),s.start==='click'?'indefinite':0);branches.push(group.getAttribute('id'));lastStart=lastEnd=0;
    }
    const start=(s.start==='with'?lastStart:s.start==='after'?lastEnd:0)+s.delay;
    const exit=['fadeOut','wipeOut','disappear'].includes(s.effect),fade=s.effect.startsWith('fade'),wipe=s.effect.startsWith('wipe');
    const motion=s.effect==='motion',spin=s.effect==='spin',scale=s.effect==='scale';
    const duration=fade||wipe||motion||spin||scale?s.duration:1;
    const effect=layer(layer(group,start),0,{presetID:motion?0:spin?8:scale?6:fade?10:wipe?22:1,presetClass:motion?'path':spin||scale?'emph':exit?'exit':'entr',presetSubtype:wipe?2:0,nodeType:s.start==='with'?'withEffect':s.start==='after'?'afterEffect':'clickEffect'});
    const kids=child(effect,'childTnLst');
    if(motion||spin||scale){
      const angle=s.angle ?? 90,percent=s.percent ?? 125;
      if(spin && (!Number.isFinite(angle)||Math.abs(angle)>3600) || scale && (!Number.isFinite(percent)||percent<1||percent>1000))throw Error('Check the animation amount.');
      const animation=motion?add(kids,'animMotion',{origin:'layout',path:cleanMotionPath(s.path ?? defaultMotion),pathEditMode:'relative'}):
        spin?add(kids,'animRot',{by:Math.round(angle*60000)}):add(kids,'animScale');
      const behavior=add(animation,'cBhvr',{additive:'base'});time(behavior,{dur:duration,fill:'hold'});
      add(add(behavior,'tgtEl'),'spTgt',{spid:s.target});
      const attrs=add(behavior,'attrNameLst');for(const key of motion?['ppt_x','ppt_y']:spin?['r']:['ppt_w','ppt_h'])add(attrs,'attrName').textContent=key;
      if(scale)add(animation,'by',{x:Math.round(percent*1000),y:Math.round(percent*1000)});
    }else{
    const visibility=add(kids,'set'),behavior=add(visibility,'cBhvr');
    condition(time(behavior,{dur:1,fill:'hold'}),exit?duration-1:0);add(add(behavior,'tgtEl'),'spTgt',{spid:s.target});
    add(add(behavior,'attrNameLst'),'attrName').textContent='style.visibility';add(add(visibility,'to'),'strVal',{val:exit?'hidden':'visible'});
    if(fade||wipe){
      const animation=add(kids,'animEffect',{transition:exit?'out':'in',filter:fade?'fade':'wipe(right)'});
      const behavior=add(animation,'cBhvr');time(behavior,{dur:duration,fill:'hold'});add(add(behavior,'tgtEl'),'spTgt',{spid:s.target});
    }
    }
    lastStart=start;lastEnd=start+duration;
  }
  const ext=add(child(doc.documentElement,'extLst'),'ext',{uri:'{B1381747-D73A-47B9-A910-879B47691F42}'});
  const mark=doc.createElementNS(slideTimelineNS,'sync:timeline');mark.textContent=JSON.stringify({steps,branches});ext.append(mark);pkg.saveXml(path,doc);
}
async function slideTimelineDialog(file){
  try{
    const blob=file.officeBlob?await savedOfficeBlob(file):powerpointPackage(file),pkg=await editableOfficePackage(blob);
    const paths=presentationSlides(pkg),dialog=$('file-action-dialog'),form=element('form'),edits=new Map();
    $('file-action-title').textContent='Animation timeline';
    const slide=field('Slide','select','',form);paths.forEach((p,i)=>slide.add(new Option('Slide '+(i+1),p)));
    const list=element('ol','','slide-timeline'),status=element('p');status.setAttribute('role','status');
    const addStep=button('Add effect',()=>{const shapes=objects();steps().push({target:shapes.at(-1).id,effect:'fadeIn',start:'click',trigger:shapes[0].id,duration:500,delay:0});paint();});
    const save=element('button','Save timeline','primary');form.append(list,addStep,status,save);
    const objects=()=>slideObjects(pkg,pkg.doc(slide.value));
    function steps(){if(!edits.has(slide.value))edits.set(slide.value,readSlideTimeline(pkg.doc(slide.value)).steps);return edits.get(slide.value);}
    function paint(){
      const rows=steps(),shapes=objects();list.replaceChildren();addStep.disabled=!shapes.length||rows.length>=128;
      status.textContent=!shapes.length?'Add an object to this slide first.':'';
      rows.forEach((s,i)=>{
        const li=element('li'),controls=element('div','','timeline-fields');li.append(controls);
        function choice(label,key,options){const input=field(label,'select','',controls);for(const [v,name] of options)input.add(new Option(name,v));input.value=s[key];input.onchange=()=>{s[key]=input.value;paint();};}
        const options=shapes.map(o=>[o.id,o.name]);choice('Object','target',options);choice('Effect','effect',Object.entries(timelineEffects));choice('Start','start',Object.entries(timelineStarts));
        if(s.start==='object'){if(!options.some(([id])=>id===s.trigger))s.trigger=(options.find(([id])=>id!==s.target)||options[0])?.[0];choice('Trigger object','trigger',options);}
        if(s.effect==='motion'){
          const presets={'Line right':defaultMotion,'Line up':'M 0 0 L 0 -0.25 E','Curve':'M 0 0 C 0.1 -0.3 0.25 0.25 0.4 0 E','Loop':'M 0 0 C 0.33 -0.3 0.33 0.3 0 0 Z E'};
          const path=field('Motion path','input',s.path ?? defaultMotion,controls);path.required=true;path.oninput=()=>s.path=path.value;
          const picker=field('Path preset','select','',controls);picker.add(new Option('Custom path',''));
          for(const [name,p] of Object.entries(presets))picker.add(new Option(name,p));picker.value=Object.values(presets).includes(path.value)?path.value:'';
          picker.onchange=()=>{if(picker.value)path.value=s.path=picker.value;};path.addEventListener('input',()=>picker.value='');
        }
        if(s.effect==='spin' || s.effect==='scale'){const spin=s.effect==='spin',key=spin?'angle':'percent';
          const n=field(spin?'Rotation (degrees)':'Scale (%)','input',String(s[key] ?? (spin?90:125)),controls);
          n.type='number';n.min=spin?-3600:1;n.max=spin?3600:1000;n.step='.1';n.required=true;n.oninput=()=>s[key]=n.valueAsNumber;
        }
        function seconds(label,key,min){const n=field(label,'input',String(s[key]/1000),controls);n.type='number';n.min=min;n.max=60;n.step='.001';n.required=true;n.oninput=()=>s[key]=Math.round(n.valueAsNumber*1000);}
        seconds('Delay (seconds)','delay',0);if(!['appear','disappear'].includes(s.effect))seconds('Duration (seconds)','duration',.001);
        const up=button('Move up',()=>{rows.splice(i-1,0,rows.splice(i,1)[0]);paint();}),down=button('Move down',()=>{rows.splice(i+1,0,rows.splice(i,1)[0]);paint();});
        up.disabled=i===0;down.disabled=i===rows.length-1;li.append(up,down,button('Remove effect',()=>{rows.splice(i,1);paint();}));list.append(li);
      });
    }
    slide.onchange=paint;paint();$('file-action-body').replaceChildren(form);dialog.showModal();
    form.onsubmit=async e=>{e.preventDefault();if(save.disabled)return;save.disabled=true;try{
      const edited=await editableOfficePackage(blob);
      for(const [p,rows] of edits)if(JSON.stringify(rows)!==JSON.stringify(readSlideTimeline(pkg.doc(p)).steps))writeSlideTimeline(edited,p,rows);
      await commitOfficeBlob({...file,officeExtension:'pptx'},file,edited.blob());dialog.close();
    }catch(err){status.textContent=err.message;}finally{save.disabled=false;}};
  }catch(e){workspaceAlert(e.message);}
}
