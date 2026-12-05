// Keep data-validation rules on the selected native cell range.
const validationDialog=document.getElementById('cell-validation');
const ruleForm=validationDialog.querySelector('form');
const ruleFields=ruleForm.elements;
function displayValidation(data) {
  if(data.error){
    if(validationDialog.open){
      validationDialog.querySelector('[role=status]').textContent=data.error;
      ruleFields.apply.disabled=false;
    }else workspaceAlert(data.error);
    return;
  }
  if(data.saved){validationDialog.close();return;}
  const rule=data.rule;
  for(const [key,value] of Object.entries(rule)){
    const field=ruleFields.namedItem(key);
    if(!field) continue;
    if(field.type==='checkbox') field.checked=value;else field.value=value;
  }
  validationDialog.querySelector('[role=status]').textContent='';
  ruleFields.apply.disabled=false;
  updateRuleFields();
  validationDialog.showModal();
}
function updateRuleFields(){
  const type=ruleFields.type.value;
  const compare=!['ANY','LIST','CUSTOM'].includes(type);
  ruleFields.operator.closest('label').hidden=!compare;
  const formula=ruleFields.formula1;
  formula.closest('label').hidden=type==='ANY';
  formula.required=type!=='ANY';
  const between=compare && ['BETWEEN','NOT_BETWEEN'].includes(ruleFields.operator.value);
  ruleFields.formula2.closest('label').hidden=!between;ruleFields.formula2.required=between;
  formula.previousElementSibling.textContent=type==='LIST'?'List or cell range':type==='CUSTOM'?'Formula':between?'First value':'Value';
  formula.placeholder=type==='LIST'?'E.g. "Open";"Closed" or $A$1:$A$5':'';
}
ruleFields.type.onchange=ruleFields.operator.onchange=updateRuleFields;
ruleFields.cancel.onclick=()=>validationDialog.close();
ruleForm.onsubmit=event=>{
  event.preventDefault();
  const rule=Object.fromEntries(new FormData(ruleForm));
  rule.alert=ruleFields.alert.value;
  for(const key of ['allowBlank','showError','showInput'])rule[key]=ruleFields[key].checked;
  ruleFields.apply.disabled=true;
  officeThread.postMessage({kind:'set-validation',rule});
};
validationDialog.addEventListener('close',()=>{canvas.focus();});
