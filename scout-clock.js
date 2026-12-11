// Shared by the browser and the public API so older tabs can also get a complete answer.
function scoutClockReply(prompt,localZone,now=new Date()) {
  const question=prompt.trim().toLowerCase().replace(/\s+/g,' ').replace(/[?!.,]+$/,'')
    .replace(/^(?:(?:hey )?scout[, ]+|please |(?:can|could|would) (?:you|u) |do you know |(?:check|tell me|show me|give me) )+/,'')
    .replace(/(?:,? please| right now| rn| now)+$/,'');
  const match=/^(?:what time (?:is it|it is)|(?:(?:what(?:['’]?s| is)|do you have) )?(?:the |my )?(?:current |local )?time)(?: right now| rn| now)?(?: (?:in|at|for) (.+)| here)?$/.exec(question);
  if(!match)return '';
  const place=match[1];
  const local=!place || /^(?:me|here|my (?:location|time ?zone))$/.test(place);
  let zone=localZone;
  if(!local){
    const city=place.replaceAll(' ','_');
    const zones=Intl.supportedValuesOf?.('timeZone').filter(id=>id.split('/').at(-1).toLowerCase()===city) || [];
    zone=zones.length===1?zones[0]:place;
  }
  try{
    const clock=new Intl.DateTimeFormat(undefined,{timeZone:zone,hour:'numeric',minute:'2-digit',timeZoneName:'short'});
    const label=clock.resolvedOptions().timeZone.split('/').at(-1).replaceAll('_',' ');
    return 'It’s '+clock.format(now)+(!local && label!=='UTC'?' in '+label:'')+'.';
  }catch{return '';}
}

if(typeof module!=='undefined' && module.exports)module.exports={scoutClockReply};
