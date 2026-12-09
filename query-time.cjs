const day=86400000,hour=3600000,minute=60000,second=1000;
const durationScales={Days:day,Hours:hour,Minutes:minute,Seconds:second};
const modulo=(value,scale)=>(value%scale+scale)%scale;

function formatDuration(ms){
  const value=Math.abs(ms),pad=n=>String(n).padStart(2,'0');
  const fraction=value%1000?'.'+String(Math.round(value%1000)).padStart(3,'0').replace(/0+$/,''):'';
  return (ms<0?'-':'')+Math.floor(value/day)+'.'+pad(Math.floor(value/hour)%24)+':'+pad(Math.floor(value/minute)%60)+':'+pad(Math.floor(value/second)%60)+fraction;
}

function temporalArithmetic(op,a,b,kindOf,temporal){
  const left=kindOf(a),right=kindOf(b);
  if(op==='-' && left && left===right)return temporal('duration',a.ms-b.ms);
  if(op==='+' && left==='duration' && right && right!=='duration')return temporalArithmetic(op,b,a,kindOf,temporal);
  if((op==='+' || op==='-') && left && right==='duration'){
    let value=a.ms+(op==='+'?b.ms:-b.ms);
    if(left==='time')value=modulo(value,day);
    if(left==='date')value=Math.floor(value/day)*day;
    return temporal(left,value,a.offset);
  }
  if(op==='/' && left==='duration' && right==='duration')return a.ms/b.ms;
  if(op==='*' && typeof a==='number' && right==='duration')return temporal('duration',a*b.ms);
  if(left==='duration' && typeof b==='number' && (op==='*'||op==='/'))return temporal('duration',op==='*'?a.ms*b:a.ms/b);
  throw Error('The date, time or duration values are incompatible with '+op+'.');
}

function registerCalendarFunctions({register,temporal,kindOf,num,calendarValue,repeated,fail,builtins}){
  const integer=n=>Number.isSafeInteger(n)?n:fail('Expected a whole number.');
  function duration(v){return kindOf(v)==='duration'?v.ms:fail('Expected a duration.');}
  function offset(hours,minutes=0){
    integer(hours);integer(minutes);
    if(Math.abs(hours)>14 || Math.abs(minutes)>59 || Math.abs(hours*60+minutes)>840 || hours*minutes<0)fail('Invalid time zone offset.');
    return hours*60+minutes;
  }
  function zoned(v){if(kindOf(v)!=='datetimezone')fail('Expected a datetimezone.');return v;}
  function dateOf(v){
    if(!['date','datetime','datetimezone'].includes(kindOf(v)))fail('Expected a date or datetime.');
    return new Date(v.ms+v.offset*minute);
  }
  function changeMonth(v,count){
    const d=dateOf(v),original=d.getUTCDate();d.setUTCDate(1);d.setUTCMonth(d.getUTCMonth()+integer(count));
    const last=new Date(d);last.setUTCMonth(last.getUTCMonth()+1,0);
    d.setUTCDate(Math.min(original,last.getUTCDate()));
    return temporal(kindOf(v),+d-v.offset*minute,v.offset);
  }
  register('#duration',4,4,(days,hours,minutes,seconds)=>temporal('duration',num(days)*day+num(hours)*hour+num(minutes)*minute+num(seconds)*second));
  register('#datetimezone',8,8,(y,m,d,h,mi,s,zh,zm)=>{
    const tz=offset(zh,zm);return temporal('datetimezone',calendarValue('datetime',y,m,d,h,mi,s).ms-tz*minute,tz);
  });
  for(const [name,scale] of Object.entries(durationScales)){
    register('Duration.Total'+name,1,1,v=>v===null?null:duration(v)/scale);
    register('Duration.'+name,1,1,v=>{
      if(v===null)return null;
      const ms=duration(v),component=name==='Days'?Math.trunc(ms/day):name==='Hours'?Math.trunc(ms/hour)%24:name==='Minutes'?Math.trunc(ms/minute)%60:(ms%minute)/second;
      return component || 0;
    });
  }
  register('Duration.ToText',1,1,v=>v===null?null:formatDuration(duration(v)));
  register('Duration.FromText',1,1,v=>{
    if(v===null)return null;
    const m=typeof v==='string' && /^(-)?(?:(\d+)\.)?(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d{1,7})?))?$/.exec(v.trim());
    if(!m || +m[3]>23 || +m[4]>59 || +(m[5]||0)>=60)fail('Invalid duration.');
    return temporal('duration',(m[1]?-1:1)*(+(m[2]||0)*day + +m[3]*hour + +m[4]*minute + +(m[5]||0)*second));
  });
  register('Duration.From',1,1,v=>v===null || kindOf(v)==='duration'?v:typeof v==='number'?temporal('duration',v*day):builtins.get('Duration.FromText')(v));
  register('DateTimeZone.SwitchZone',2,3,(v,h,m)=>v===null?null:temporal('datetimezone',zoned(v).ms,offset(h,m)));
  register('DateTimeZone.ToUtc',1,1,v=>v===null?null:temporal('datetimezone',zoned(v).ms));
  register('DateTimeZone.RemoveZone',1,1,v=>v===null?null:temporal('datetime',zoned(v).ms+v.offset*minute));
  register('DateTime.AddZone',2,3,(v,h,m)=>{
    if(v===null)return null;if(kindOf(v)!=='datetime')fail('Expected a datetime.');
    const tz=offset(h,m);return temporal('datetimezone',v.ms-tz*minute,tz);
  });
  for(const [name,kind] of [['Dates','date'],['DateTimes','datetime'],['DateTimeZones','datetimezone'],['Times','time'],['Durations','duration']]){
    register('List.'+name,3,3,(start,count,step)=>{
      if(kindOf(start)!==kind)fail('Expected a '+kind+' starting value.');
      const increment=duration(step);if(kind==='date' && increment%day)fail('A date list needs a whole-day step.');
      return repeated(count,i=>temporal(kind,kind==='time'?modulo(start.ms+i*increment,day):start.ms+i*increment,start.offset));
    });
  }
  for(const [name,multiplier] of [['AddMonths',1],['AddQuarters',3],['AddYears',12]])
    register('Date.'+name,2,2,(v,n)=>v===null?null:changeMonth(v,integer(n)*multiplier));
  for(const [name,n] of [['AddDays',1],['AddWeeks',7]])
    register('Date.'+name,2,2,(v,count)=>v===null?null:temporalArithmetic('+',v,temporal('duration',num(count)*n*day),kindOf,temporal));
  register('Date.DaysInMonth',1,1,v=>{if(v===null)return null;const d=dateOf(v);d.setUTCMonth(d.getUTCMonth()+1,0);return d.getUTCDate();});
  register('Date.DayOfYear',1,1,v=>{if(v===null)return null;const d=dateOf(v),first=new Date(d);first.setUTCMonth(0,1);return 1+Math.round((d-first)/day);});
  register('Date.IsLeapYear',1,1,v=>{if(v===null)return null;const y=dateOf(v).getUTCFullYear();return !(y%4) && (!!(y%100) || !(y%400));});
  for(const [n,i] of ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'].entries())builtins.set('Day.'+i,n);
  register('Date.DayOfWeek',1,2,(v,first=0)=>{if(v===null)return null;if(integer(first)<0 || first>6)fail('Invalid first day of week.');return modulo(dateOf(v).getUTCDay()-first,7);});
}

module.exports={formatDuration,temporalArithmetic,registerCalendarFunctions};
