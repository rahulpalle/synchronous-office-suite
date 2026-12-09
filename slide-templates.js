const slideTemplates=[
  {name:'Project update',category:'Planning',colors:['121923','F1F6FF','82C8FF'],font:'Arial',slides:[
    ['Project update','Reporting period · Team','cover'],
    ['Progress at a glance','Completed milestones\nCurrent focus','columns','Upcoming milestones\nDependencies'],
    ['Decisions and next steps','Decision · Owner · Due date','standard']]},
  {name:'Pitch deck',category:'Finance',colors:['23162A','FFF0F6','FFA9C5'],font:'Georgia',slides:[
    ['Company name','One sentence about what you do','cover'],
    ['The opportunity','Who has the problem?\nWhat is changing?','columns','What makes now the right time?'],
    ['Our solution','Show what changes for the customer.','standard'],
    ['Traction and the ask','Share the evidence and what you need to move forward.','standard']]},
  {name:'Research brief',category:'Research',colors:['F1F5EB','14281A','397650'],font:'Georgia',slides:[
    ['Research brief','Research question · Date','cover'],
    ['Method','Participants and scope','columns','How the evidence was collected'],
    ['Findings','Summarize the strongest evidence.','standard'],
    ['Implications','Recommendations and open questions.','standard']]},
  {name:'Client proposal',category:'Sales',colors:['152621','EAF8EE','91DEC3'],font:'Arial',slides:[
    ['Client proposal','Prepared for · Date','cover'],
    ['Scope and outcomes','What we’ll deliver','columns','How we’ll measure success'],
    ['Timeline and investment','Milestones, responsibilities and costs.','standard']]},
  {name:'Workshop',category:'Education',colors:['291D16','FFF0E2','FFBC83'],font:'Arial',slides:[
    ['Workshop','Topic · Session date','cover'],['Agenda','Objectives and time blocks','standard'],
    ['Activity','Instructions','columns','Discussion prompts'],['Takeaways','Actions to practice after the session.','standard']]},
  {name:'Portfolio',category:'Design',colors:['181729','F3F0FF','B7A3FD'],font:'Georgia',slides:[
    ['Selected work','Name · Discipline','cover'],['Case study','Context and challenge','columns','Process and results'],
    ['Contact','How to get in touch','standard']]}
];
const moreSlideTemplates=[
  ['Board review','Executive',['Operating snapshot','Revenue and cash|People and capacity'],['Risk register','Exposure by business unit|Mitigation and owner'],['Decision requested','Options, recommendation and voting date']],
  ['Product roadmap','Product',['Customer priorities','Top requests|Evidence and impact'],['Release plan','Next release|Following release'],['Dependencies','Owner, milestone and decision date']],
  ['Incident review','Operations',['Customer impact','Affected services|Duration and reach'],['Timeline','Detection, response and recovery'],['Corrective actions','Immediate repairs|Longer-term prevention']],
  ['Lesson plan','Education',['Learning goals','What learners should be able to do'],['Guided practice','Worked example|Try it independently'],['Knowledge check','Prompt, evidence and feedback']],
  ['Campaign plan','Marketing',['Audience','Primary segment|Secondary segment'],['Creative direction','Message and proof|Channels and formats'],['Measurement','Conversion goal, baseline and review date']],
  ['Quarterly results','Finance',['Performance','Actual results|Plan and variance'],['Cash and outlook','Liquidity, forecast and assumptions'],['Next quarter','Priorities|Risks and owners']],
  ['Design critique','Design',['Design problem','Who is affected|Success criteria'],['Alternatives','Concept A|Concept B'],['Feedback','Decisions, experiments and next review']],
  ['Team onboarding','People',['First week','Access and tools|People to meet'],['How we work','Routines and handoffs'],['First month','Goals, milestones and check-ins']],
  ['Data story','Analytics',['Question','Decision to inform|Population and period'],['Evidence','Key finding|Alternative explanation'],['Recommendation','Proposed action and follow-up metric']],
  ['Conference talk','Education',['Why this matters','Problem and consequences'],['A worked example','Before|After'],['Takeaways','Three ideas to put into practice']],
  ['Sales discovery','Sales',['Customer priorities','Business goals|Current obstacles'],['Working hypothesis','What we heard|What to validate'],['Next conversation','Owner, deliverable and date']],
  ['Sprint retrospective','Product',['Sprint outcome','Goal|What shipped'],['Retrospective','What helped|What slowed us down'],['Experiments','Action, accountable person and success signal']]
];
for(const [index,[name,category,...sections]] of moreSlideTemplates.entries()){
  const kit=brandPresets[index%brandPresets.length];
  slideTemplates.push({name,category,colors:kit.colors,font:kit.font,headingFont:kit.headingFont,slides:[
    [name,'Team · Date','cover'],...sections.map(([title,text])=>{
      const [body,right]=text.split('|');return [title,body,right?'columns':'standard',right || ''];
    })
  ]});
}
const documentTemplates=[
  ['Project brief','Planning',['Objective','What problem are we solving, and for whom?'],['Scope','Deliverables, exclusions and dependencies'],['Milestones','Dates, owners and acceptance criteria']],
  ['Meeting minutes','Operations',['Meeting details','Date, facilitator and attendees'],['Decisions','Decision, rationale and owner'],['Action items','Task, accountable person and due date']],
  ['Research report','Research',['Research question','Question and scope'],['Method and evidence','Participants, sources and limitations'],['Findings','Results and supporting evidence'],['Recommendations','What should change and why?']],
  ['Client proposal','Sales',['Client objectives','Outcomes and success measures'],['Approach','Phases, deliverables and responsibilities'],['Commercial terms','Timeline, fees and approval']],
  ['Decision memo','Executive',['Decision requested','State the choice and deadline'],['Options','Alternatives, benefits and trade-offs'],['Recommendation','Chosen option, owner and next review']],
  ['Operating procedure','Operations',['Purpose and scope','When and where to use this procedure'],['Prerequisites','People, tools and inputs'],['Procedure','Steps, expected results and escalation']],
  ['Creative brief','Design',['Audience','Who this work is for'],['Message','Primary message and supporting proof'],['Deliverables','Formats, channels and deadlines']],
  ['Lesson guide','Education',['Objectives','Learning outcomes'],['Activities','Materials, instructions and timing'],['Assessment','Evidence of learning and feedback']]
];
const sheetTemplates=[
  {name:'Department budget',category:'Finance',columns:['Department','Budget','Actual','Remaining'],
    records:[['Operations',18000,15400],['Marketing',12000,13100],['Product',25000,21800]],
    formula:r=>'=B'+r+'-C'+r,formats:['','Currency','Currency','Currency'],summary:['Total remaining','=SUM(Data!D2:D4)','Currency']},
  {name:'Inventory planner',category:'Operations',columns:['Item','On hand','Reserved','Available'],
    records:[['Starter kit',48,12],['Desk stand',32,18],['Travel case',70,16]],
    formula:r=>'=B'+r+'-C'+r,summary:['Available units','=SUM(Data!D2:D4)']},
  {name:'Invoice tracker',category:'Finance',columns:['Customer','Invoiced','Received','Outstanding'],
    records:[['North Studio',2400,1800],['West Market',3200,3200],['East Collective',1650,800]],
    formula:r=>'=B'+r+'-C'+r,formats:['','Currency','Currency','Currency'],summary:['Total outstanding','=SUM(Data!D2:D4)','Currency']},
  {name:'Campaign performance',category:'Marketing',columns:['Channel','Visits','Sign-ups','Conversion rate'],
    records:[['Search',1200,84],['Newsletter',850,102],['Referral',320,48]],
    formula:r=>'=IFERROR(C'+r+'/B'+r+',0)',formats:['','','','Percentage'],
    summary:['Overall conversion','=IFERROR(SUM(Data!C2:C4)/SUM(Data!B2:B4),0)','Percentage']},
  {name:'Team capacity',category:'Planning',columns:['Team','Available hours','Planned hours','Free hours'],
    records:[['Design',120,95],['Engineering',240,210],['Operations',160,135]],
    formula:r=>'=B'+r+'-C'+r,summary:['Unallocated hours','=SUM(Data!D2:D4)']},
  {name:'Expense report',category:'Operations',columns:['Expense','Units','Unit cost','Amount'],
    records:[['Train fare',2,48],['Hotel nights',3,145],['Meals',4,18]],
    formula:r=>'=B'+r+'*C'+r,formats:['','','Currency','Currency'],summary:['Total expenses','=SUM(Data!D2:D4)','Currency']}
];
function templateWorkbook(template,brand){
  const rows=[template.columns,...template.records.map((record,i)=>[...record,template.formula(i+2)])];
  function sheet(name,rows,formats){
    const styles={};
    for(const [r,row] of rows.entries())for(const [c] of row.entries()){
      styles[columnName(c)+(r+1)]=r?{font:brand.font,size:11,format:formats[c] || ''}:
        {font:brand.headingFont,size:11,bold:true,fill:'#'+brand.colors[0],color:'#'+brand.colors[1]};
    }
    const widths=rows[0].map((_,c)=>Math.max(16,...rows.map(row=>String(row[c]).startsWith('=')?0:String(row[c]).length+3)));
    return {name,rows,styles,widths,tabColor:'#'+brand.accents[name==='Data'?0:1]};
  }
  const [metric,formula,format]=template.summary;
  return {worksheets:[sheet('Data',rows,template.formats || []),sheet('Summary',[['Metric','Result'],[metric,formula]],['',format])]};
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
function supportsOfficeTemplate(file){
  return ['Doc','Sheet','Slide'].includes(file.type) && !file.sharedDocument && !file.responseSourceForm && !file.trash;
}
function isWorkspaceTemplate(file){
  return supportsOfficeTemplate(file) && (file.officeTemplate ?? file.slideTemplate);
}
function chooseOfficeTemplate(type){
  const slides=type==='Slide',sheets=type==='Sheet',title=slides?'Slide templates':sheets?'Workbook templates':'Document templates';
  const dialog=slideLibraryDialog(title),filters=element('div','','template-filters');
  const search=field('Search templates','input','',filters);search.type='search';
  const category=field('Category','select','',filters);
  const kit=field('Brand kit','select','',filters);fillBrandPicker(kit,'Use template styling',true);
  const catalog=slides?slideTemplates:sheets?sheetTemplates:documentTemplates.map(([name,category,...sections])=>({name,category,sections}));
  const workspaceTemplates=files.filter(f=>f.type===type && isWorkspaceTemplate(f));
  for(const label of ['All categories',...new Set(catalog.map(item=>item.category || 'General').sort())])category.add(new Option(label));
  if(workspaceTemplates.length)category.add(new Option('Workspace templates'));
  dialog.append(filters,button('Manage brand kits',()=>{dialog.close();manageSlideBrands(()=>chooseOfficeTemplate(type));}));
  const grid=element('div','','slide-template-grid');dialog.append(grid);
  const workspace=element('section');dialog.append(workspace);
  function openTemplate(template,brand){
    if(sheets){
      const {font,headingFont,colors,accents}=brand || brandPresets[1];
      const workbookBrand={font,headingFont,colors,accents};
      const file={...create('Sheet',template.name,templateWorkbook(template,workbookBrand)),workbookBrand};
      dialog.close();openWorkspaceFile(file,true);return;
    }
    if(!slides){
      const html='<h1>'+xml(template.name)+'</h1>'+template.sections.map(([h,text])=>'<h2>'+xml(h)+'</h2><p>'+xml(text)+'</p>').join('');
      const file={...create('Doc',template.name,{html}),documentBrand:brand || brandPresets[1]};
      dialog.close();openWorkspaceFile(file,true);return;
    }
    const styling=brand || template;
    const [background,color,accent]=styling.colors;
    const content=template.slides.map(([title,body,layout,right=''])=>[title,body,layout,right,
      {font:styling.font,headingFont:styling.headingFont || styling.font,background,color,accent}]);
    const file={...create('Slide',template.name,content),slideBrand:{name:styling.name,font:styling.font,
      headingFont:styling.headingFont || styling.font,colors:styling.colors,accents:styling.accents,logo:slideBrandLogo(brand?.logo)}};
    dialog.close();openWorkspaceFile(file,true);
  }
  function draw(){
    const brand=availableBrands().find(item=>item.id===kit.value);
    const term=search.value.trim().toLowerCase();
    const matches=catalog.filter(t=>(category.value==='All categories' || category.value===(t.category || 'General')) &&
      (t.name+' '+(t.category || '')).toLowerCase().includes(term));
    grid.replaceChildren(...matches.map(template=>{
      const styling=brand || (slides?template:brandPresets[1]);
      const card=button('',()=>openTemplate(template,brand),'slide-template-card');
      const preview=element('span',template.name,'slide-template-preview');
      preview.style.backgroundColor='#'+styling.colors[0];preview.style.color='#'+styling.colors[1];
      preview.style.borderInlineStartColor='#'+styling.colors[2];preview.style.fontFamily=styling.headingFont || styling.font;
      card.setAttribute('aria-label',template.name+' template');
      card.append(preview,element('span',slides?template.slides.length+' slides':sheets?'Data and summary sheets':template.sections.length+' sections'));
      return card;
    }));
    workspace.replaceChildren();
    const saved=['Workspace templates','All categories'].includes(category.value)?workspaceTemplates.filter(f=>f.name.toLowerCase().includes(term)):[];
    if(saved.length){
      const library=element('div','','slide-template-grid');
      workspace.append(element('h3','Workspace templates'),element('p','Copies use the saved file’s content and styling.'),library);
      for(const source of saved){
        const use=button('Use '+source.name,async()=>{
          use.disabled=true;
          try{
            const {content,officeBlob,officeExtension,slideBrand,documentBrand,workbookBrand}=source;
            const copy={...create(type,source.name+' copy',structuredClone(content)),officeExtension,slideBrand,documentBrand,workbookBrand};
            if(officeBlob){
              const savedCopy=await commitOfficeBlob(copy,undefined,await savedOfficeBlob(source));
              if(window.betaAccount)await betaFlush();
              dialog.close();openWorkspaceFile(savedCopy);
            }else{dialog.close();openWorkspaceFile(copy,true);}
          }catch(error){workspaceAlert(error.message);}
          finally{use.disabled=false;}
        },'slide-template-card');
        library.append(use);
      }
    }
    if(!matches.length && !saved.length)grid.append(element('p','No matching templates.'));
  }
  search.oninput=category.onchange=kit.onchange=draw;draw();
}
