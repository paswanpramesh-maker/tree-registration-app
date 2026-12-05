(function(){const o=()=>new Proxy(function(){},{get:(t,k)=>k==='then'?undefined:k===Symbol.toPrimitive?(()=>0):o(),apply:()=>o()});window.L=o();})();
window.Chart=function(){this.destroy=()=>{}};
