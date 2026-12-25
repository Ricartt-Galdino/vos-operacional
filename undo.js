// Ctrl+Z / Ctrl+Y nos lançamentos. Cada pausa de edição vira um passo: o que
// foi gravado (frases, valores, guindaste, operador, FIRST/LAST, N4) pode ser
// desfeito e refeito sem recarregar a página. Campos de texto longos (frases,
// formulários) mantêm o desfazer próprio do navegador enquanto estão em foco.
(()=>{
  'use strict';
  const keys={texts:'vos-hourly-phrases-v1',values:'vos-valores-excel-v1',bases:'vos-calculation-basis-v1',
    timeline:'vos-equipment-timeline-v1',analysis:'vos-analysis-v1',events:'vos-n4-moves-v1'};
  const fixed=new Set(Object.values(keys));
  const tracked=k=>fixed.has(k)||String(k).startsWith('vos-gang-hours-v1:');
  const LIMIT=60,PAUSE=800;
  const done=[],undone=[];
  let pending=null,timer=0,restoring=false,ready=false;
  const proto=Storage.prototype,setItem=proto.setItem,removeItem=proto.removeItem;
  function note(storage,k){
    if(!ready||restoring||storage!==localStorage||!tracked(k))return;
    if(!pending)pending=new Map();
    if(!pending.has(k))pending.set(k,localStorage.getItem(k));
    clearTimeout(timer);timer=setTimeout(close,PAUSE);
  }
  proto.setItem=function(k,v){note(this,k);return setItem.call(this,k,v);};
  proto.removeItem=function(k){note(this,k);return removeItem.call(this,k);};
  function close(){
    clearTimeout(timer);
    if(!pending)return;
    const step=new Map([...pending].filter(([k,v])=>v!==localStorage.getItem(k)));
    pending=null;
    if(!step.size)return;
    done.push(step);if(done.length>LIMIT)done.shift();
    undone.length=0;
  }
  function apply(step){
    const back=new Map();
    if(step.side)back.side=[step.side[1],step.side[0]];
    restoring=true;
    try{
      for(const [k,v] of step){
        back.set(k,localStorage.getItem(k));
        v==null?removeItem.call(localStorage,k):setItem.call(localStorage,k,v);
      }
      const place=step.side?.[0]();
      const get=k=>{try{return JSON.parse(localStorage.getItem(k)||'{}')||{};}catch{return {};}};
      window.vosExcel.applyImport(get(keys.values),get(keys.bases),get(keys.timeline));
      window.vosRecords.applyImport(get(keys.texts));
      window.vosAnalysis.reloadSettings();
      const s=place||window.getVosSchedule?.();
      if(s)window.vosRecords.switchHour(s.date,s.shift,s.hour);
      for(const name of ['vos-records-synced','vos-rates-updated','vos-equipment-updated'])window.dispatchEvent(new Event(name));
    }finally{setTimeout(()=>{restoring=false;},0);}
    return back;
  }
  function run(from,to,word){
    close();
    const step=from.pop();
    if(!step){window.vosAssistant?.notify?.('Nada para '+word+'.');return false;}
    const focus=document.activeElement,field=focus?.dataset?.field;
    to.push(apply(step));
    // Volta o foco para a mesma coluna da grade, se ela continua na tela.
    const again=field&&document.querySelector('.vos-sheet input[data-field="'+field+'"]');
    if(again){again.focus({preventScroll:true});again.select?.();}
    window.vosAssistant?.notify?.(word==='desfazer'?'Desfeito · Ctrl+Y refaz':'Refeito');
    return true;
  }
  const undo=()=>run(done,undone,'desfazer'),redo=()=>run(undone,done,'refazer');
  // Passo com dados fora das chaves acompanhadas (ex.: mudar a data de um período).
  function pair(undoSide,redoSide){close();const step=done.at(-1);if(step)step.side=[undoSide,redoSide];}
  // Texto em edição fora da grade (frases, formulários, diálogos) usa o desfazer do navegador.
  function native(target){
    if(document.querySelector('dialog[open]'))return true;
    if(!target||target===document.body)return false;
    if(target.isContentEditable||target.tagName==='TEXTAREA')return true;
    return /^(INPUT|SELECT)$/.test(target.tagName)&&!target.closest('.vos-sheet');
  }
  document.addEventListener('keydown',e=>{
    if(!(e.ctrlKey||e.metaKey)||e.altKey||e.isComposing)return;
    const k=e.key.toLowerCase(),isUndo=k==='z'&&!e.shiftKey,isRedo=k==='y'||k==='z'&&e.shiftKey;
    if(!isUndo&&!isRedo||native(e.target))return;
    e.preventDefault();e.stopPropagation();
    isUndo?undo():redo();
  },true);
  // Gravações da abertura da página não são passos do usuário.
  const arm=()=>setTimeout(()=>{ready=true;},1500);
  document.readyState==='complete'?arm():window.addEventListener('load',arm,{once:true});
  window.vosUndo={undo,redo,pair,flush:close,size:()=>({undo:done.length+(pending?1:0),redo:undone.length})};
})();
// Fechar a aba com edição pela metade (Resumo do navio, FIRST/LAST sem Aplicar): o navegador pergunta.
window.addEventListener('beforeunload',e=>{
  if((window.vosPendingEdits||[]).some(f=>{try{return f();}catch{return false;}})){e.preventDefault();e.returnValue='';}
});
