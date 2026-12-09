let equationRendererReady;
function loadEquationRenderer() {
  if (equationRendererReady) return equationRendererReady;
  equationRendererReady = new Promise((resolve,reject) => {
    window.MathJax = {
      startup:{typeset:false},
      options:{enableMenu:false},
      tex:{packages:['base','ams'],maxBuffer:2048,maxMacros:500},
      svg:{fontCache:'none'}
    };
    const script = document.createElement('script');
    script.src = '/vendor/math/tex-svg-3.2.2.js';
    script.onload = () => MathJax.startup.promise.then(resolve,reject);
    script.onerror = () => reject(Error('The equation renderer could not load.'));
    document.head.append(script);
  }).catch(error => {equationRendererReady=undefined;throw error;});
  return equationRendererReady;
}
