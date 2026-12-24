// VOS · Atalhos de teclado do preenchimento
// Alt+→ / Alt+← muda a hora, Alt+1 a Alt+5 troca o terno e Alt+P abre a próxima pendência.
// Usa os mesmos caminhos dos cliques; não grava nada por conta própria.
(()=>{
  'use strict';
  const $=id=>document.getElementById(id);
  const A=window.vosAnalysis,P=window.vosAssistant,R=window.vosRecords;
  if(!A||!P||!R)return;
  const HOUR=3600000;
  const filling=()=>document.body.dataset.view==='phrases'&&!!window.getGangPhraseContext?.();
  const summaryOpen=()=>!!document.querySelector('.phrase-panel.book-open');

  // Lembra a coluna (ou as observações) para continuar no mesmo lugar depois da troca.
  // O blur confirma o que estava sendo digitado antes de mudar de hora ou terno.
  function leave(){
    const node=document.activeElement;
    const field=node?.closest?.('.excel-cells input')?.dataset.field;
    const picker=node?.closest?.('.sheet-value')?.dataset.field;
    const remarks=node?.id==='phrase-result';
    if(node&&node!==document.body)node.blur();
    return ()=>{
      const {hour}=window.getVosSchedule();
      const select=picker&&document.querySelector('.sheet-value[data-row="'+hour+'"][data-field="'+picker+'"] select');
      if(field)window.vosPeriodSheet.select(hour,field);
      else if(select)select.focus({preventScroll:true});
      else if(remarks)$('phrase-result').focus({preventScroll:true});
      else document.querySelector('#phrase-hours [aria-pressed=true]')?.focus({preventScroll:true});
    };
  }
  function moveHour(step){
    const before=window.getVosSchedule(),restore=leave();
    const hour=before.hour+step;
    if(hour>=0&&hour<6)R.switchHour(before.date,before.shift,hour);
    else{
      // Passa para a escala vizinha, inclusive depois da meia-noite.
      const start=new Date(A.stamp({...before,hour:0})+step*6*HOUR);
      const next={date:start.toISOString().slice(0,10),shift:start.getUTCHours(),hour:step>0?0:5};
      R.switchHour(next.date,next.shift,next.hour);
      P.notify('Escala '+String(next.shift).padStart(2,'0')+'–'+String((next.shift+6)%24).padStart(2,'0')+' · '+next.date.split('-').reverse().join('/'));
    }
    restore();
  }
  function openGang(gang){
    const tab=document.querySelector('#terno-selector button[data-gang="'+gang+'"]');
    if(!tab)return;
    const restore=leave();
    tab.click();
    restore();
  }
  function nextPending(){
    if(document.body.dataset.view==='now'){document.querySelector('#now-view .now-next:not(:disabled)')?.click();return;}
    if(!filling())return;
    const restore=leave();
    if(!P.nextPending()){restore();P.notify('Nenhuma pendência neste navio nesta escala.');return;}
    // Pendência sem campo próprio: mostra e foca a linha da hora.
    if(document.activeElement===document.body){
      const row=document.querySelector('#phrase-hours [aria-pressed=true]');
      row?.scrollIntoView?.({block:'center'});row?.focus({preventScroll:true});
    }
  }
  document.addEventListener('keydown',event=>{
    if(!event.altKey||event.ctrlKey||event.metaKey||event.shiftKey||event.isComposing||event.defaultPrevented)return;
    const step={ArrowRight:1,ArrowLeft:-1}[event.key];
    // Só os números acima das letras: Alt + teclado numérico digita símbolos no Windows (º, ª).
    const gang=Number(/^Digit([1-5])$/.exec(event.code||'')?.[1]);
    const pending=event.code==='KeyP';
    if(!step&&!gang&&!pending)return;
    if(!filling()&&!(pending&&document.body.dataset.view==='now'))return;
    // Evita que Alt+seta volte a página do navegador durante o preenchimento.
    event.preventDefault();
    if(document.querySelector('dialog[open]'))return;
    if(step){if(!summaryOpen())moveHour(step);}
    else if(event.repeat)return;
    else if(gang)openGang(gang);
    else nextPending();
  });
})();
