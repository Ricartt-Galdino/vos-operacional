// VOS · Layout estável no preenchimento
// Ao trocar entre uma hora vazia e uma com dados, blocos como o cabeçalho do MPH,
// a faixa de status do Excel, a barra de minutos e o contexto do guindaste mudavam
// de altura e empurravam a grade e as observações. Aqui cada bloco guarda a maior
// altura já vista no mesmo navio, terno e escala e não encolhe ao passar por uma
// hora vazia. Trocar de terno, escala ou tamanho de janela libera o espaço.
(()=>{
  'use strict';
  if(typeof ResizeObserver!=='function')return;
  const SELECTORS=['.mph-head','.xl-tracking','.pa-balance','.pa-context','.gang-bay-trail'].map(s=>'.phrase-panel '+s).join(',');
  const tallest=new WeakMap(),watched=new Set();
  let context='';

  function hold(el){
    if(!el.isConnected||!el.offsetParent)return;
    const height=el.offsetHeight;
    if(height<=(tallest.get(el)||0))return;
    tallest.set(el,height);
    const style=getComputedStyle(el);
    // min-height vale para a caixa de conteúdo, sem padding e borda.
    const extra=style.boxSizing==='border-box'?0:
      ['paddingTop','paddingBottom','borderTopWidth','borderBottomWidth'].reduce((n,k)=>n+(parseFloat(style[k])||0),0);
    el.style.minHeight=Math.max(0,height-extra)+'px';
  }
  const observer=new ResizeObserver(entries=>{for(const entry of entries)hold(entry.target);});
  function watch(){
    for(const el of document.querySelectorAll(SELECTORS)){
      if(watched.has(el))continue;
      watched.add(el);observer.observe(el);
    }
    for(const el of watched)if(!el.isConnected){observer.unobserve(el);watched.delete(el);}
  }
  function release(){
    for(const el of watched){el.style.minHeight='';tallest.delete(el);}
  }
  function check(){
    const ctx=window.getGangPhraseContext?.(),s=window.getVosSchedule?.();
    const next=ctx&&s?[ctx.id,ctx.gang,s.date,s.shift].join('|'):'';
    if(next!==context){context=next;release();}
    watch();
  }
  for(const name of ['vos-context','vos-progress-updated'])window.addEventListener(name,check);
  window.addEventListener('vos-view',e=>{if(e.detail!=='phrases'){context='';release();}});
  let resizeTimer;
  window.addEventListener('resize',()=>{clearTimeout(resizeTimer);resizeTimer=setTimeout(()=>{release();for(const el of watched)hold(el);},200);});
  check();
  window.vosStableLayout={release,check};
})();
