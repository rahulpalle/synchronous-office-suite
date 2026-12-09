// Compile Microsoft's syntax tree into the expression nodes used by the worksheet evaluator.
const {DefaultSettings,TaskUtils}=require('@microsoft/powerquery-parser');
async function parseQuery(script){
  if(typeof script!=='string' || script.length>32000)throw Error('Use an M query under 32,000 characters.');
  const parsed=await TaskUtils.tryLexParse(DefaultSettings,script);
  if(parsed.resultKind!=='Ok'){
    const e=parsed.error?.innerError,pos=e?.foundToken?.positionStart || e?.token?.positionStart || e?.position;
    const where=pos && Number.isInteger(pos.lineNumber)?' (line '+(pos.lineNumber+1)+')':'';
    throw Error((parsed.error?.message || 'Invalid M syntax.')+where);
  }
  return parsed.ast;
}
const elements=w=>w.elements.map(e=>e.kind==='Csv'?e.node:e);
function quoted(s){
    return s.slice(1,-1).replace(/""|#\(([^)]*)\)/g,(token,codes)=>{
      if(token==='""')return '"';
      return codes.split(',').map(code=>{
        if(['cr','lf','tab','#'].includes(code))return {cr:'\r',lf:'\n',tab:'\t','#':'#'}[code];
        if(/^(?:[A-F0-9]{4}|[A-F0-9]{8})$/i.test(code))return String.fromCodePoint(parseInt(code,16));
        throw Error('Unknown M character escape '+code+'.');
      }).join('');
    });
}
const name=n=>n.literal.startsWith('#"')?quoted(n.literal.slice(1)):n.literal;
function sharedMembers(ast){
  return ast.kind==='Section'?elements(ast.sectionMembers).filter(m=>m.sharedConstant).map(m=>name(m.namePairedExpression.key)):[];
}
function compileQuery(root,member){
  function type(n){
    switch(n.kind){
      case 'AsType':case 'AsNullablePrimitiveType':return type(n.paired);
      case 'NullableType':case 'NullablePrimitiveType':return {...type(n.paired),nullable:true};
      case 'PrimitiveType':return {t:n.primitiveTypeKind};
      case 'RecordType':case 'TableType':{
        const fields=n.fields || n.rowType;
        if(fields.kind!=='FieldSpecificationList')throw Error('A named table row type is unsupported.');
        return {t:n.kind==='TableType'?'table':'record',fields:elements(fields.content).map(f=>({key:name(f.name),optional:!!f.optionalConstant,type:f.fieldTypeSpecification?type(f.fieldTypeSpecification.fieldType):{t:'any'}}))};
      }
      case 'ListType':return {t:'list',item:type(n.content)};
      case 'FunctionType':return {t:'function',params:params(n.parameters),returns:type(n.functionReturnType)};
      case 'IdentifierExpression':return {t:name(n.identifier)};
      default:throw Error('Unsupported M type expression: '+n.kind);
    }
  }
  const params=n=>elements(n.content).map(p=>({key:name(p.name),type:p.parameterType?type(p.parameterType):null,optional:!!p.optionalConstant}));
  const pairs=nodes=>nodes.map(n=>[name(n.key),expression(n.value)]);
  function defs(nodes){const entries=pairs(nodes),map=new Map(entries);if(map.size!==entries.length)throw Error('Duplicate query step.');return map;}
  function suffix(base,n){
    switch(n.kind){
      case 'InvokeExpression':return ['call',base,elements(n.content).map(expression)];
      case 'ItemAccessExpression':return ['item',base,expression(n.content),!!n.optionalConstant];
      case 'FieldSelector':return ['field',base,name(n.content),!!n.optionalConstant];
      case 'FieldProjection':return ['project',base,elements(n.content).map(f=>name(f.content)),!!n.optionalConstant];
      default:throw Error('Unsupported M selector: '+n.kind);
    }
  }
  function expression(n){
    switch(n.kind){
      case 'LiteralExpression':{
        const v=n.literal,k=n.literalKind;
        return ['const',k==='Text'?quoted(v):k==='Logical'?v==='true':k==='Null'?null:v==='#infinity'?Infinity:v==='#nan'?NaN:Number(v)];
      }
      case 'TypePrimaryType':case 'PrimitiveType':return ['type',type(n.paired || n)];
      case 'IdentifierExpression':return ['var',name(n.identifier),!!n.inclusiveConstant];
      case 'ParenthesizedExpression':return expression(n.content);
      case 'LetExpression':return ['let',defs(elements(n.variableList)),expression(n.expression)];
      case 'IfExpression':return ['if',expression(n.condition),expression(n.trueExpression),expression(n.falseExpression)];
      case 'EachExpression':return ['fn',[{key:'_'}],expression(n.paired)];
      case 'FunctionExpression':return ['fn',params(n.parameters),expression(n.expression),n.functionReturnType?type(n.functionReturnType):null];
      case 'RecursivePrimaryExpression':return elements(n.recursiveExpressions).reduce(suffix,expression(n.head));
      case 'FieldProjection':case 'FieldSelector':return suffix(['var','_'],n);
      case 'RecordExpression':case 'RecordLiteral':return ['record',pairs(elements(n.content))];
      case 'ListExpression':case 'ListLiteral':return ['list',elements(n.content).map(expression)];
      case 'RangeExpression':return ['range',expression(n.left),expression(n.right)];
      case 'UnaryExpression':return elements(n.operators).reduceRight((r,op)=>[{'+':'positive','-':'neg',not:'not'}[op.constantKind],r],expression(n.typeExpression));
      case 'IsExpression':case 'AsExpression':{const target=type(n.right);return ['typecheck',n.operatorConstant.constantKind,expression(n.left),target.t,!!target.nullable];}
      case 'ArithmeticExpression':case 'LogicalExpression':case 'EqualityExpression':case 'RelationalExpression':case 'NullCoalescingExpression':
        return ['op',n.operatorConstant.constantKind,expression(n.left),expression(n.right)];
      case 'ErrorHandlingExpression':return ['try',expression(n.protectedExpression),n.handler?expression(n.handler.paired):null,n.handlerKind==='Catch'];
      case 'ErrorRaisingExpression':return ['error',expression(n.paired)];
      case 'NotImplementedExpression':return ['error',['const','This M expression is unfinished.']];
      case 'MetadataExpression':return ['metadata',expression(n.left),expression(n.right)];
      default:throw Error('Unsupported M expression: '+n.kind);
    }
  }
  if(root.kind!=='Section')return expression(root);
  const members=elements(root.sectionMembers),shared=sharedMembers(root);
  if(!shared.includes(member) && (member || shared.length!==1))throw Error('Choose a shared section member: '+shared.join(', '));
  return ['section',defs(members.map(m=>m.namePairedExpression)),shared,root.name?name(root.name):'',member || shared[0]];
}
module.exports={parseQuery,compileQuery,sharedMembers};
