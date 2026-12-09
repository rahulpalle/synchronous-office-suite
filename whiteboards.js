function sharedWhiteboards(){
  const dialog=$('file-action-dialog'),body=$('file-action-body'),life=new AbortController();
  let timer,token=0;
  $('file-action-title').textContent='Shared whiteboards';body.replaceChildren();dialog.showModal();
  afterWorkspaceDialogClose(dialog,()=>{clearTimeout(timer);life.abort();dialog.classList.remove('whiteboard-dialog');});
  dialog.classList.add('whiteboard-dialog');
  const request=(action,params,data)=>collabRequest(action,params,data,life.signal);
  const report=e=>{if(dialog.open && !life.signal.aborted){let s=body.querySelector('[role=status]');if(!s){s=element('p');s.setAttribute('role','status');body.append(s);}s.textContent=e.message;}};
  async function boards(){
    const rev=++token;clearTimeout(timer);
    try{
      const {user}=await request('session');if(!user){collabLogin(body,boards);return;}
      const {rooms}=await request('inbox');if(rev!==token)return;
      const list=element('div','','messages-inbox');
      for(const r of rooms.filter(r=>r.kind==='board'))list.append(button(r.name,()=>open(r),'messages-conversation'));
      body.replaceChildren(button('New whiteboard',()=>collabRoomForm(body,'board',open,boards)),list);
      if(!list.childElementCount)list.append(element('p','No shared whiteboards yet.'));
    }catch(e){report(e);}
  }
  function open(room){
    const rev=++token;clearTimeout(timer);
    const tools=element('div','','whiteboard-tools'),surface=element('canvas'),status=element('p');
    status.setAttribute('role','status');surface.tabIndex=0;surface.setAttribute('aria-label','Whiteboard canvas');
    const text=element('input');text.setAttribute('aria-label','Sticky note text');text.placeholder='Sticky note text';text.maxLength=2000;
    const log=element('ul','','board-items');log.setAttribute('aria-label','Board items');
    const mirror=element('details');mirror.append(element('summary','Board items'),log);
    let tool='Pan',scale=1,ox=0,oy=0,start,preview,loaded=false,saving=false;
    surface.setAttribute('aria-busy','true');
    const events=new Map(),shapes=new Map(),ctx=surface.getContext('2d');
    const modes=[],color=element('input');color.type='color';color.value='#cccccc';color.setAttribute('aria-label','Stroke color');
    const labels={rect:'Rectangle',line:'Line',ellipse:'Ellipse',arrow:'Arrow',pen:'Pen stroke'};
    function choose(name){tool=name;for(const b of modes)b.setAttribute('aria-pressed',String(b.textContent===tool));text.hidden=tool!=='Note';}
    for(const name of ['Pan','Note','Rectangle','Ellipse','Line','Arrow','Pen','Move','Erase']){const b=button(name,()=>choose(name));modes.push(b);tools.append(b);}
    choose(tool);tools.prepend(button('All boards',boards));tools.append(text,color,button('Export PNG',()=>exportBoard('png')),button('Export SVG',()=>exportBoard('svg')),button('Reset view',()=>{scale=1;ox=oy=0;draw();}));
    body.replaceChildren(element('h3',room.name),element('small',room.members.map(m=>'@'+m).join(', ')),tools,surface,status,mirror);
    function draw(){
      const width=surface.clientWidth,height=surface.clientHeight,dpr=Math.min(devicePixelRatio,2);
      if(!width || !height)return;surface.width=Math.round(width*dpr);surface.height=Math.round(height*dpr);
      ctx.setTransform(dpr*scale,0,0,dpr*scale,dpr*ox,dpr*oy);
      for(const s of shapes.values())if(s.id!==preview?.id)paint(ctx,s,2/scale);
      if(preview)paint(ctx,preview,2/scale);
    }
    function linePath(s){
      if(s.type==='pen')return s.points.map(([x,y],i)=>(i?'L':'M')+(s.x+x)+' '+(s.y+y)).join(' ');
      const x=s.x+s.w,y=s.y+s.h;
      let d='M'+s.x+' '+s.y+' L'+x+' '+y;
      if(s.type==='arrow'){
        const angle=Math.atan2(s.h,s.w),size=Math.min(16,Math.hypot(s.w,s.h)*.4);
        for(const offset of [-.5,.5])d+=' M'+x+' '+y+' L'+(x-size*Math.cos(angle+offset))+' '+(y-size*Math.sin(angle+offset));
      }
      return d;
    }
    function noteLines(note,context){
      const lines=[];let line='';
      for(const word of note.text.split(/\s+/)){
        if(line && context.measureText(line+' '+word).width>note.w-16){lines.push(line);line='';}
        line+=(line?' ':'')+word;
      }
      lines.push(line);return lines;
    }
    function paint(ctx,s,width){
        ctx.strokeStyle=s.color || '#ccc';ctx.lineWidth=width;ctx.lineJoin=ctx.lineCap='round';
        if(['pen','line','arrow'].includes(s.type))ctx.stroke(new Path2D(linePath(s)));
        else if(s.type==='ellipse'){ctx.beginPath();ctx.ellipse(s.x+s.w/2,s.y+s.h/2,Math.abs(s.w/2),Math.abs(s.h/2),0,0,Math.PI*2);ctx.fillStyle='#303036';ctx.fill();ctx.stroke();}
        else {ctx.fillStyle=s.type==='note'?'#423c28':'#303036';ctx.fillRect(s.x,s.y,s.w,s.h);ctx.strokeRect(s.x,s.y,s.w,s.h);
          if(s.type==='note'){ctx.save();ctx.beginPath();ctx.rect(s.x,s.y,s.w,s.h);ctx.clip();ctx.font='15px sans-serif';ctx.fillStyle='#fff';
            noteLines(s,ctx).forEach((line,i)=>ctx.fillText(line,s.x+8,s.y+21+i*19));ctx.restore();}
        }
    }
    function vectorImage(left,top,width,height){
      const node=(tag,attributes={})=>{
        const el=document.createElementNS('http://www.w3.org/2000/svg',tag);
        for(const [name,value] of Object.entries(attributes))el.setAttribute(name,value);
        return el;
      };
      const root=node('svg',{viewBox:[left,top,width,height].join(' '),width,height});
      const title=node('title');title.textContent=room.name;root.append(title,node('rect',{x:left,y:top,width,height,fill:'#161616'}));
      const measure=document.createElement('canvas').getContext('2d');measure.font='15px sans-serif';
      for(const s of shapes.values()){
        const group=node('g',{stroke:s.color || '#ccc','stroke-width':2,'stroke-linecap':'round','stroke-linejoin':'round'});
        root.append(group);
        if(s.type==='ellipse')group.append(node('ellipse',{cx:s.x+s.w/2,cy:s.y+s.h/2,rx:Math.abs(s.w/2),ry:Math.abs(s.h/2),fill:'#303036'}));
        else if(s.type==='rect' || s.type==='note'){
          group.append(node('rect',{x:s.x,y:s.y,width:s.w,height:s.h,fill:s.type==='note'?'#423c28':'#303036'}));
          if(s.type==='note'){
            const content=node('svg',{x:s.x,y:s.y,width:s.w,height:s.h,overflow:'hidden'});
            group.append(content);
            noteLines(s,measure).forEach((line,i)=>{
              const text=node('text',{x:8,y:21+i*19,stroke:'none',fill:'#fff','font-family':'sans-serif','font-size':15});
              text.textContent=line;content.append(text);
            });
          }
        }else group.append(node('path',{d:linePath(s),fill:'none'}));
      }
      return new XMLSerializer().serializeToString(root);
    }
    async function exportBoard(format){
      if(!loaded || !shapes.size){status.textContent='Add an item before exporting.';return;}
      let left=Infinity,top=Infinity,right=-Infinity,bottom=-Infinity;
      for(const s of shapes.values()){left=Math.min(left,s.x,s.x+s.w);top=Math.min(top,s.y,s.y+s.h);
        right=Math.max(right,s.x,s.x+s.w);bottom=Math.max(bottom,s.y,s.y+s.h);}
      const w=right-left+40,h=bottom-top+40,ratio=Math.min(2,4096/w,4096/h);
      if(format==='svg'){downloadFile(room.name+'.svg','image/svg+xml',vectorImage(left-20,top-20,w,h));return;}
      const out=element('canvas');out.width=Math.max(1,Math.ceil(w*ratio));out.height=Math.max(1,Math.ceil(h*ratio));
      const c=out.getContext('2d');c.fillStyle='#161616';c.fillRect(0,0,out.width,out.height);c.scale(ratio,ratio);c.translate(20-left,20-top);
      for(const s of shapes.values())paint(c,s,2);
      const png=await new Promise(r=>out.toBlob(r,'image/png'));
      if(png)downloadFile(room.name+'.png','image/png',png);else status.textContent='PNG export failed.';
    }
    const resize=new ResizeObserver(()=>{if(surface.isConnected)draw();else resize.disconnect();});resize.observe(surface);
    function rebuild(){shapes.clear();for(const e of [...events.values()].sort((a,b)=>a.sent-b.sent || a.id.localeCompare(b.id))){const s=e.shape;if(s.type==='erase')shapes.delete(s.id);else shapes.set(s.id,s);}
      log.replaceChildren(...[...shapes.values()].map(s=>element('li',s.text || labels[s.type])));draw();}
    let refreshId=0;
    async function refresh(){
      const generation=++refreshId;clearTimeout(timer);
      try{let before,changed=false;
        do{const page=await request('history',{room:room.id,...(before?{before}:{})});if(rev!==token || !surface.isConnected || generation!==refreshId)return;
          let overlap=false;for(const e of page.items){if(events.has(e.id))overlap=true;else{events.set(e.id,e);changed=true;}}
          before=overlap?null:page.before;
        }while(before);
        if(changed || !loaded)rebuild();loaded=true;surface.setAttribute('aria-busy','false');
      }catch(e){report(e);}finally{if(surface.isConnected && rev===token && generation===refreshId && !life.signal.aborted)timer=setTimeout(refresh,4000);}
    }
    function point(e){const r=surface.getBoundingClientRect();return {x:(e.clientX-r.left-ox)/scale,y:(e.clientY-r.top-oy)/scale};}
    function hit(p){return [...shapes.values()].reverse().find(s=>p.x>=Math.min(s.x,s.x+s.w)-5 && p.x<=Math.max(s.x,s.x+s.w)+5 && p.y>=Math.min(s.y,s.y+s.h)-5 && p.y<=Math.max(s.y,s.y+s.h)+5);}
    surface.onkeydown=e=>{const step=50;
      if(e.key==='ArrowLeft')ox+=step;else if(e.key==='ArrowRight')ox-=step;else if(e.key==='ArrowUp')oy+=step;else if(e.key==='ArrowDown')oy-=step;
      else if(e.key==='+')scale=Math.min(8,scale*1.2);else if(e.key==='-')scale=Math.max(.1,scale/1.2);else return;
      e.preventDefault();draw();};
    surface.onwheel=e=>{e.preventDefault();const p=point(e),old=scale;scale=Math.max(.1,Math.min(8,scale*Math.exp(-e.deltaY*.001)));ox+=p.x*(old-scale);oy+=p.y*(old-scale);draw();};
    surface.onpointerdown=e=>{if(saving || !loaded || e.button!==0)return;const p=point(e);
      start={p,px:e.clientX,py:e.clientY,ox,oy,id:crypto.randomUUID(),shape:hit(p),points:[[p.x,p.y]]};surface.setPointerCapture(e.pointerId);};
    function shapeAt(p){const s=start;
      if(tool==='Erase')return s.shape?{type:'erase',id:s.shape.id}:null;
      if(tool==='Move')return s.shape?{...s.shape,x:s.shape.x+p.x-s.p.x,y:s.shape.y+p.y-s.p.y}:null;
      if(tool==='Pen'){
        let points=s.points;const last=points.at(-1);if(last[0]!==p.x || last[1]!==p.y)points.push([p.x,p.y]);
        if(points.length>512)s.points=points=points.filter((_,i)=>i%2===0 || i===points.length-1);
        if(points.length<2)return null;const xs=points.map(p=>p[0]),ys=points.map(p=>p[1]),x=Math.min(...xs),y=Math.min(...ys);
        return {id:s.id,type:'pen',color:color.value,x,y,w:Math.max(...xs)-x,h:Math.max(...ys)-y,text:'',points:points.map(([a,b])=>[a-x,b-y])};
      }
      if(tool==='Note')return text.value.trim()?{id:s.id,color:color.value,type:'note',x:s.p.x,y:s.p.y,w:170,h:100,text:text.value.trim()}:null;
      const line=tool==='Line' || tool==='Arrow',dx=p.x-s.p.x,dy=p.y-s.p.y;
      return {id:s.id,color:color.value,type:tool==='Arrow'?'arrow':tool==='Ellipse'?'ellipse':line?'line':'rect',x:line?s.p.x:Math.min(s.p.x,p.x),y:line?s.p.y:Math.min(s.p.y,p.y),
        w:line?dx:Math.max(12,Math.abs(dx)),h:line?dy:Math.max(12,Math.abs(dy)),text:''};
    }
    surface.onpointermove=e=>{if(!start)return;if(tool==='Pan'){ox=start.ox+e.clientX-start.px;oy=start.oy+e.clientY-start.py;}
      else if(tool!=='Erase')preview=shapeAt(point(e));draw();};
    surface.onpointercancel=()=>{start=null;preview=null;draw();};
    surface.onpointerup=async e=>{if(!start)return;const shape=tool==='Pan'?null:shapeAt(point(e));start=null;preview=null;draw();
      if(!shape){if(tool==='Note')text.focus();return;}saving=true;status.textContent='Saving…';
      try{await request('send',{room:room.id},{id:crypto.randomUUID(),shape});await refresh();status.textContent='Saved';}
      catch(error){report(error);}finally{saving=false;}};
    refresh();
  }
  boards();
}
