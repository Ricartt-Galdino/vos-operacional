(()=>{
  'use strict';
  const E=window.vosExcel, $=id=>document.getElementById(id);
  const {el}=window.vosAssistant;
  const crew=document.querySelector('.phrase-panel'),schedule=crew.querySelector('.phrase-schedule');
  const hours=$('phrase-hours'),fields=[...E.copyFields.moves,...E.copyFields.stops];

  function tick(){
    const now=new Date(),real=window.vosBrasiliaSchedule(now),view=window.getVosSchedule();

    for(const button of hours.children){
      const current=real.date===view.date&&real.shift===view.shift&&real.hour===Number(button.dataset.hour);
      if(current)button.setAttribute('aria-current','time');else button.removeAttribute('aria-current');
    }
  }
  let clockTimer;
  function followClock(){
    clearTimeout(clockTimer);
    tick();
    if(!document.hidden)clockTimer=setTimeout(followClock,60050-Date.now()%60000);
  }
  document.addEventListener('visibilitychange',()=>{if(!document.hidden)followClock();});
  followClock();
  const legends={LOAD:'Carga',DISCH:'Descarga',GBM:'Gear box',HCM:'Mov. de tampas',HCT:'Tempo tampas',
    HLL:'Qtd. excesso',HLT:'Tempo excesso',CMO:'Translado',HSC:'Passagem de serviço',
    CBR:'Quebra guindaste',WCH:'Remoção na praça',WCY:'Fila no terminal',WCB:'Quebra no pátio',
    SFT:'Segurança',WTH:'Clima',JDL:'Navio / tripulação',UNS:'Falha dos TPAs',WR:'Reefer',OTH:'Outros'};
  const inputs=new Map(),rows=[],totals=new Map();
  const period=el('select');
  period.setAttribute('aria-label','Escolher escala');
  const hh=n=>String(n%24).padStart(2,'0');
  for(const start of [7,13,19,1]){
    period.append(new Option(hh(start)+'00 x '+hh(start+6)+'00',String(start)));
  }
  period.onchange=()=>window.selectVosHour(Number(period.value),0);
  const remark=el('div','','sheet-remarks');
  const remarkContext=el('span');
  remark.append(el('strong','Observações'),remarkContext,$('phrase-copy'));
  crew.querySelector('.pa-tools').before(remark);
  let grid,active;
  const headings=new Map(), shortcuts=$('phrase-buttons');
  const extra=el('details','','other-occurrences');
  shortcuts.before(extra);
  extra.append(el('summary','＋ Outras ocorrências'),shortcuts);
  function setupHeading(label,code){
    headings.set(code,label);
    const columns=[code,...({HCT:['HCM'],HLT:['HLL']}[code]||[])];
    function highlight(){
      const on=!!label.onclick&&(label.matches(':hover')||label.matches(':focus-visible'));
      for(const field of columns){
        for(const cell of grid.querySelectorAll('[data-field="'+field+'"]'))cell.classList.toggle('column-hover',on);
      }
    }
    for(const event of ['mouseenter','mouseleave','focus','blur'])label.addEventListener(event,highlight);
    label.onkeydown=e=>{
      if(label.onclick&&(e.key==='Enter'||e.key===' ')){
        e.preventDefault();
        if(!e.repeat)label.click();
      }
    };
  }
  function updateHeadings(current){
    const buttons=new Map();
    let extras=0;
    for(const button of shortcuts.querySelectorAll('button')){
      const code=button.dataset.code;
      const mapped=headings.has(code)&&!buttons.has(code);
      button.classList.toggle('in-sheet',mapped);
      if(mapped)buttons.set(code,button);
      else extras++;
    }
    extra.hidden=!extras;
    for(const [code,label] of headings){
      const button=buttons.get(code);
      const used=!!button?.classList.contains('phrase-used');
      const missing=current.missingTimes.includes(code),unexplained=current.missingPhrases.includes(code);
      label.classList.toggle('has-entry',used);
      label.classList.toggle('needs-time',missing);
      label.classList.toggle('needs-phrase',unexplained);
      const status=missing?'Falta tempo':unexplained?'Falta frase':used?'Registrado':'';
      label.title=[code,E.descriptions[code]||legends[code],status,button?'Adicionar em '+current.label:''].filter(Boolean).join(' · ');
      if(button){
        label.tabIndex=0;
        label.setAttribute('role','button');
        label.setAttribute('aria-label',label.title);
        label.onclick=()=>button.click();
      }else{
        label.onclick=null;
        for(const attr of ['role','tabindex','aria-label'])label.removeAttribute(attr);
      }
    }
  }
  const pretty=eq=>eq?eq.replace(/(\d+)$/,' $1'):'—';
  const time=n=>n==null?'':E.format(n);
  const delay=r=>E.copyFields.stops.reduce((n,code)=>n+(r.minutes[code]||0),0);
  function select(index,field){
    if(index<0||index>5)return;
    if(index!==active){
      if(grid.contains(document.activeElement))document.activeElement.blur();
      hours.children[index].click();
    }
    const input=inputs.get(field);
    if(input){
      input.focus({preventScroll:true});input.select();
      input.scrollIntoView?.({block:'nearest',inline:'nearest'});
    }else{
      hours.children[index].focus({preventScroll:true});
    }
  }
  function mount(panel){
    schedule.after(panel);
    grid=panel.querySelector('.excel-blocks');
    const scroll=el('div','','sheet-scroll');
    grid.before(scroll);scroll.append(grid);
    // Keep both copy actions within reach when the sheet scrolls horizontally.
    const copyBar=el('div','','sheet-copy-bar');
    const buttons=[...grid.querySelectorAll('button[data-copy-block]')].map(button=>({button,header:button.parentElement}));
    const narrow=window.matchMedia('(max-width: 1300px)');
    function positionCopies(){
      if(narrow.matches)scroll.before(copyBar);
      for(const {button,header} of buttons)(narrow.matches?copyBar:header).append(button);
      if(!narrow.matches)copyBar.remove();
    }
    narrow.addEventListener('change',positionCopies);
    positionCopies();
    grid.classList.add('vos-sheet');
    grid.setAttribute('role','group');grid.setAttribute('aria-label','Dados por hora da escala');
    const corner=el('strong','Escala','sheet-band');
    grid.prepend(corner);
    // Keep a single set of editable inputs. Only its grid row changes.
    const columns=['HORA','REQ','CRANE','DRIVER',...E.copyFields.moves,'GUT',...E.copyFields.stops,'TOTAL','CHANGE'];
    const labelFor=field=>legends[field]||({HORA:'Escala',REQ:'Período',CRANE:'Guindaste',DRIVER:'Operador',GUT:'Auto',TOTAL:'Paradas',CHANGE:'Alteração'})[field];
    const req=el('select','','req-select');
    req.setAttribute('aria-label','Requisição do período');
    for(const value of ['NOT REQUESTED','REQUESTED'])req.append(new Option(value,value));
    req.onchange=()=>window.vosStatement.confirmRequest(req,req.value==='REQUESTED');
    grid.append(req);
    for(const [index,field] of columns.entries()){
      const label=el('div','','sheet-label');label.dataset.field=field;
      label.style.gridColumn=index+1;
      label.title=E.descriptions[field]||labelFor(field);
      label.append(el('strong',field),el('span',labelFor(field)));
      if(fields.includes(field))setupHeading(label,field);
      if(field==='REQ'){
        label.style.cursor='pointer';
        label.onclick=()=>{req.focus();try{req.showPicker?.();}catch{}};
      }
      if(field==='HORA'){
        label.title='Escolher escala';
        label.lastChild.textContent='Escala ▾';
        label.append(period);
      }
      grid.append(label);
      if(index>0&&index<4)continue;
      const total=el('div',index?'':'Total da escala','sheet-sum');
      total.dataset.field=field;
      total.style.gridColumn=index?String(index+1):'1 / 5';
      if(index)totals.set(field,total);
      grid.append(total);
    }
    grid.append(hours);
    for(const [index,input] of [...grid.querySelectorAll('.excel-cells input')].entries()){
      const code=fields[index];
      inputs.set(code,input);
      input.dataset.field=code;
      const heading=grid.querySelector('.sheet-label[data-field="'+code+'"]');
      input.addEventListener('focus',()=>heading.classList.add('editing'));
      input.addEventListener('blur',()=>heading.classList.remove('editing'));
      input.addEventListener('keydown',event=>{
        if(event.isComposing||event.ctrlKey||event.altKey||event.metaKey)return;
        const {key,shiftKey}=event;
        if(['ArrowUp','ArrowDown','Enter'].includes(key)){
          event.preventDefault();
          const target=active+(key==='ArrowUp'||key==='Enter'&&shiftKey?-1:1);
          if(target>=0&&target<6)select(target,code);else input.select();
        }else if(key==='Tab'){
          const next=fields[index+(shiftKey?-1:1)];
          if(next){event.preventDefault();select(active,next);}
        }
      });
    }
    for(let i=0;i<6;i++){
      const cells=new Map();
      for(let j=2;j<columns.length;j++){
        const code=columns[j],cell=el('div','','sheet-value');
        cell.style.gridArea=(i+3)+' / '+(j+1);
        cell.dataset.field=code;cell.dataset.row=i;
        if(code==='CRANE'){
          const picker=el('select');
          for(const eq of E.equipmentOptions)picker.append(new Option(eq?pretty(eq):'—',eq));
          picker.onchange=()=>{
            const value=picker.value;
            if(i!==active)hours.children[i].click();
            const control=$('hour-equipment');
            control.value=value;
            control.dispatchEvent(new Event('change'));
            picker.value=control.value;
          };
          cell.append(picker);
        }else if(code==='DRIVER'){
          const picker=el('select');
          picker.append(new Option('—',''));
          for(const name of window.gangHours.drivers)picker.append(new Option(name,name));
          picker.append(new Option('+ Outro operador','__new'));
          picker.onchange=()=>{
            const name=picker.value;
            if(i!==active)hours.children[i].click();
            const slot={...window.getGangPhraseContext(),...window.getVosSchedule(),hour:i};
            if(name==='__new'){
              picker.value=window.gangHours.driverAt(slot);
              window.vosStatement.operator(slot);return;
            }
            window.gangHours.setDriver(slot,name);
          };
          cell.append(picker);
        }else if(code==='CHANGE'){
          const change=el('button');change.type='button';
          change.onclick=()=>{select(i);window.vosStatement.change();};
          cell.append(change);
        }else cell.onclick=()=>select(i,code);
        cells.set(code,cell);grid.append(cell);
      }
      rows.push(cells);
    }
    const controls=el('div','','sheet-actions');
    $('summary-drawer').append(controls);
    controls.append(panel.querySelector('.excel-recalculate'));
    $('summary-drawer').append(el('span','Atalhos na grade · Enter ↓  ·  Shift + Enter ↑  ·  Tab →  ·  Alt + ← → hora  ·  Alt + 1 a 5 terno  ·  Alt + P próxima pendência','sheet-hint'));
  }
  function sheetData(states,slot,requested){
    const summary={TOTAL:0};
    const lines=states.map((r,index)=>{
      const key=window.vosAnalysis.keyOf({...slot,hour:index});
      const adjust=window.gangHours.adjust(key);
      const mph=window.vosMph.calculate(r,adjust);
      const deficit=requested&&!mph.reason&&mph.value+1e-9<mph.target;
      const qty=delay(r);
      summary.TOTAL+=qty;
      const gut=window.vosStatement.gut({...slot,hour:index},r,adjust,states);
      summary.GUT=(summary.GUT||0)+gut;
      for(const [code,v] of [['LOAD',adjust.load2],['DISCH',adjust.disch2]])if(v)summary[code]=(summary[code]||0)+v;
      for(const code of fields){
        const value=r.values[code]??r.minutes[code];
        if(value!=null)summary[code]=(summary[code]||0)+value;
      }
      return {adjust,deficit,qty,gut};
    });
    return {lines,summary};
  }
  window.vosPeriodSheet={sheetData,select};
  // Troca de linha suave: os campos de edição deslizam da linha anterior até a nova
  // enquanto as alturas das linhas mudam por transição (motion.css). Só anima entre
  // horas do mesmo terno e escala; trocar de terno, escala ou navio é imediato.
  const calm=window.matchMedia?.('(prefers-reduced-motion: reduce)');
  let glideFrom=null,glideContext='';
  function glide(context){
    const from=glideFrom;
    glideFrom=active;
    const same=context===glideContext;glideContext=context;
    if(!same||from==null||from===active||calm?.matches||typeof grid.animate!=='function')return;
    const row=parseFloat(getComputedStyle(grid).getPropertyValue('--row-height'))||32;
    const offset=(from-active)*row;
    for(const block of grid.querySelectorAll('.excel-cells[data-block]')){
      block.animate([{transform:'translateY('+offset+'px)',opacity:.55},{transform:'none',opacity:1}],
        {duration:170,easing:'cubic-bezier(.2,.7,.2,1)'});
    }
  }
  function render(states){
    const panel=crew.querySelector('.excel-panel');
    if(!states||!panel)return;
    if(!grid)mount(panel);
    active=window.getVosSchedule().hour;
    tick();
    period.value=String(window.getVosSchedule().shift);
    const current=states[active],ctx=window.getGangPhraseContext();
    const slot={...ctx,...window.getVosSchedule()};
    const requested=window.vosStatement.requested(slot,states.some(r=>r.hasData));
    grid.querySelector('.req-select').value=requested?'REQUESTED':'NOT REQUESTED';
    grid.classList.toggle('requested',requested);
    updateHeadings(current);
    glide([ctx.id,ctx.gang,window.getVosSchedule().date,window.getVosSchedule().shift].join('|'));
    grid.style.setProperty('--active-row',String(active+3));
    grid.style.setProperty('--hour-tracks',rows.map((_,i)=>i===active?'var(--focus-height)':'var(--row-height)').join(' '));
    remarkContext.textContent=ctx.gang+'° TERNO   /   '+current.label+'   /   '+pretty(current.equipment);
    const {lines,summary}=sheetData(states,slot,requested);
    for(const r of states){
      const selected=r.index===active;
      const {adjust,deficit,qty,gut}=lines[r.index];
      for(const [code,cell] of rows[r.index]){
        const data=fields.includes(code);
        if(code==='DRIVER'||code==='CHANGE'||code==='GUT'){
          cell.classList.toggle('is-active',selected);
          if(code==='DRIVER'){
            const picker=cell.firstChild,name=window.gangHours.driverAt({...slot,hour:r.index});
            if(name&&![...picker.options].some(o=>o.value===name))picker.append(new Option(name,name));
            picker.value=name;picker.setAttribute('aria-label','Operador '+r.label);
            cell.classList.toggle('missing-driver',requested&&r.hasData&&!!r.equipment&&!name);
          }else if(code==='CHANGE'){
            cell.firstChild.textContent=adjust.change||'+ Troca';
            cell.firstChild.title='Troca, entrada ou saída · '+r.label;
          }else cell.textContent=gut?time(gut):'';
          continue;
        }
        const value=r.values[code]??r.minutes[code];
        if(cell.hidden!==(selected&&data))cell.hidden=selected&&data;
        const missing=r.missingTimes.includes(code);
        if(selected&&data){
          const input=inputs.get(code);
          input.classList.toggle('below-target',deficit&&['LOAD','DISCH','GBM','HCM'].includes(code)&&value!=null);
          input.classList.toggle('sheet-missing',missing);
          if(missing)input.title='Informe o tempo de '+code+' em minutos';
          continue;
        }
        cell.classList.toggle('is-active',selected);
        cell.classList.toggle('below-target',deficit&&['LOAD','DISCH','GBM','HCM'].includes(code)&&value!=null);
        cell.classList.toggle('is-issue',r.invalid.includes(code)||missing||r.missingPhrases.includes(code));
        const shown=code==='CRANE'?pretty(r.equipment):code==='TOTAL'?(r.hasData?time(qty):''):
          r.invalid.includes(code)||missing?'!':r.values[code]??time(r.minutes[code]);
        if(code==='CRANE'){
          const picker=cell.firstChild;
          picker.value=r.equipment||'';
          picker.setAttribute('aria-label','Guindaste a partir de '+r.label);
        }else if(cell.textContent!==String(shown))cell.textContent=shown;
        const help=missing?'Falta tempo':r.invalid.includes(code)?'Valor inválido':r.missingPhrases.includes(code)?'Falta frase':shown;
        const title=code==='CRANE'?'Alterar equipamento a partir de '+r.label:
          r.label+' · '+(code==='TOTAL'?'Total de paradas':E.descriptions[code]||code)+(help!==''?' · '+help:'');
        if(cell.title!==title)cell.title=title;
      }
    }
    for(const [code,cell] of totals){
      const n=requested?summary[code]:null;
      const shown=n==null?'—':code==='TOTAL'||code==='GUT'||states.some(r=>r.minutes[code]!=null)?time(n):n;
      if(cell.textContent!==String(shown))cell.textContent=shown;
    }
  }
  window.addEventListener('vos-progress-updated',e=>render(e.detail?.states));
})();
