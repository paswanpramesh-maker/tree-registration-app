(function(){const o=()=>new Proxy(function(){},{get:(t,k)=>k==='then'?undefined:o(),apply:()=>o()});window.L=o();})();
window.Chart=function(){this.destroy=()=>{}};
