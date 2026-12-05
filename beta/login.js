const form=document.querySelector('form');
const params=new URLSearchParams(location.hash.slice(1));
for(const [action,title] of [['invite','Create beta account'],['recover','Reset password']]){
  const key=params.get(action);
  if(!key)continue;
  form.elements[action].value=key;
  document.querySelector('h1').textContent=form.querySelector('button').textContent=title;
  form.elements.password.autocomplete='new-password';
  form.elements.password.minLength=12;
  history.replaceState(null,'',location.pathname+location.search);
  break;
}
const next=new URLSearchParams(location.search).get('next');
if(next && /^\/\?edit=[a-f0-9-]{36}$/.test(next)) form.elements.next.value=next;
if(next==='/call.html' && /^#[a-f0-9-]{36}$/.test(location.hash))form.elements.next.value=next+location.hash;
form.onsubmit=async e=>{
  e.preventDefault();const button=form.querySelector('button');button.disabled=true;
  try{
    const r=await fetch(form.action,{method:'POST',body:new URLSearchParams(new FormData(form))});
    const data=await r.json();if(!r.ok)throw Error(data.error);
    location.replace(form.elements.next.value || '/');
  }catch(e){form.querySelector('[role=status]').textContent=e.message;button.disabled=false;}
};
