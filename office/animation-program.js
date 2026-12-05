// The Impress SVG filter emits arithmetic expressions for paths, colors and scaling.
// Evaluate the numeric grammar directly so presentation data cannot execute JavaScript.
function effectNumber(expression, variables) {
  if (typeof expression === 'number') return expression;
  const source = String(expression ?? '').replace(/\s+/g, '');
  if (source.length > 256) return NaN;
  const tokens = source.match(/(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|(?:Math\.)?[A-Za-z_][\w]*|[()+*/,%^\-]/gi) || [];
  if (!tokens.length || tokens.join('') !== source) return NaN;
  const functions = {abs:Math.abs,sqrt:Math.sqrt,asin:Math.asin,acos:Math.acos,atan:Math.atan,sin:Math.sin,cos:Math.cos,tan:Math.tan,exp:Math.exp,log:Math.log,min:Math.min,max:Math.max};
  let pos = 0;
  function primary() {
    const token = tokens[pos++];
    if (token === '+' || token === '-') return (token === '-' ? -1 : 1) * primary();
    if (token === '(') {
      const value = arithmetic(0);
      return tokens[pos++] === ')' ? value : NaN;
    }
    if (!token) return NaN;
    if (/^[\d.]/.test(token)) return Number(token);
    const name = token.replace(/^Math\./,'');
    if (name === 'PI') return Math.PI;
    if (name === 'E') return Math.E;
    if (Object.hasOwn(variables, name)) return variables[name];
    if (!Object.hasOwn(functions,name) || tokens[pos++] !== '(') return NaN;
    const args = [arithmetic(0)];
    while (tokens[pos] === ',') { pos++; args.push(arithmetic(0)); }
    return tokens[pos++] === ')' ? functions[name](...args) : NaN;
  }
  function arithmetic(min) {
    let value = primary();
    const order = {'+':1,'-':1,'*':2,'/':2,'%':2,'^':3};
    while (Object.hasOwn(order,tokens[pos]) && order[tokens[pos]] >= min) {
      const op = tokens[pos++];
      const next = arithmetic(order[op] + (op === '^' ? 0 : 1));
      switch(op) {
        case '+': value += next; break;
        case '-': value -= next; break;
        case '*': value *= next; break;
        case '/': value /= next; break;
        case '%': value %= next; break;
        case '^': value **= next; break;
      }
    }
    return value;
  }
  const result = arithmetic(0);
  return pos === tokens.length ? result : NaN;
}

function adaptPlaybackProgram(source) {
  return effectNumber.toString() + '\n' + source
    .replaceAll('document.documentElement.createSVG','ROOT_NODE.createSVG')
    .replace("this.mouseAreaElement.setAttribute( 'onmouseover', 'theSlideIndexPage.aThumbnailSet[' + this.index  + '].onMouseOver()' );", "this.mouseAreaElement.addEventListener('mouseover', this.onMouseOver.bind(this));")
    .replace("window.setTimeout('switchSlide(1, false)',", "window.setTimeout(function(){switchSlide(1,false);},")
    .replace("window.setTimeout( 'aSlideShow.update()',", "window.setTimeout(function(){aSlideShow.update();},")
    .replace('eval( aFunctorSet.getmod )', "aFunctorSet.getmod ? makeScaler(1/(aFunctorSet.getmod.includes('nWidth') ? nWidth : nHeight)) : undefined")
    .replace('eval( aFunctorSet.setmod )', "aFunctorSet.setmod ? makeScaler(aFunctorSet.setmod.includes('nWidth') ? nWidth : nHeight) : undefined")
    .replace('eval(sFormula)', 'effectNumber(sFormula,{width,height,x,y,__PARAM0__})')
    .replace('var aValue =  eval( sValue );', 'var aValue = effectNumber(sValue,{width,height,x,y});')
    .replaceAll('return eval( sValue );', "return ({hsl,rgb,prgb})[sValue.slice(0,sValue.indexOf('('))](...sValue.slice(sValue.indexOf('(')+1,-1).split(',').map(Number));");
}
