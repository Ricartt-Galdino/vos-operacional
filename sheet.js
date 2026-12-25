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
  // Versão curta das legendas para as colunas estreitas (a completa fica no título).
  const brief={DISCH:'Desc.',HCM:'Mov. tampa',HCT:'Tempo tampa',HLL:'Qtd. exc.',HLT:'Tempo exc.',CMO:'Transl.',HSC:'Pass. serv.',CBR:'Quebra guind.',WCH:'Rem. praça',WCY:'Fila term.',WCB:'Quebra pátio',SFT:'Segur.',JDL:'Navio / trip.',UNS:'Falha TPAs',CHANGE:'Alter.'};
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
  let grid,active,range=null,lastStates=null;
  const calm=window.matchMedia?.('(prefers-reduced-motion: reduce)');
  const rangeInfo=el('div','','sheet-range-info');rangeInfo.hidden=true;rangeInfo.setAttribute('role','status');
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
  // Só rola quando a célula está fora da vista, e então traz a grade inteira de uma
  // vez, devagar: andar pelas linhas não puxa a tela a cada tecla.
  function reveal(node){
    const scroll=grid.closest('.sheet-scroll');
    if(typeof scroll?.scrollBy!=='function'){node.scrollIntoView?.({block:'nearest',inline:'nearest'});return;}
    const cell=node.getBoundingClientRect(),box=scroll.getBoundingClientRect(),behavior=calm?.matches?'instant':'smooth';
    if(getComputedStyle(node.parentElement).position!=='sticky'){
      const left=cell.left-box.left-(parseFloat(getComputedStyle(scroll).scrollPaddingLeft)||0),right=cell.right-box.right+2;
      if(scroll.scrollWidth>scroll.clientWidth&&(left<0||right>0))scroll.scrollBy({left:left<0?left:right,behavior});
    }
    const top=window.vosPeriodView?.top()??120,end=innerHeight-10;
    if(cell.top>=top&&cell.bottom<=end)return;
    window.vosPeriodView?.release();
    window.scrollBy({top:cell.top<top?Math.max(box.top-top,cell.bottom-end):Math.max(cell.bottom-end,Math.min(box.bottom-end,box.top-top)),behavior});
  }
  function select(index,field){
    if(index<0||index>5)return;
    if(index!==active){
      if(grid.contains(document.activeElement))document.activeElement.blur();
      hours.children[index].click();
    }
    const input=inputs.get(field);
    if(input){
      input.focus({preventScroll:true});input.select();
      reveal(input);
    }else{
      hours.children[index].focus({preventScroll:true});
    }
  }
  const craneList=el('datalist'),driverList=el('datalist');craneList.id='sheet-crane-list';driverList.id='sheet-driver-list';
  for(const eq of E.equipmentOptions.filter(Boolean))craneList.append(new Option(pretty(eq),pretty(eq)));
  document.body.append(craneList,driverList);
  // gang-hours.js carrega depois deste arquivo: a lista de operadores é preenchida ao montar a grade.
  function fillDrivers(){if(!driverList.options.length)for(const name of window.gangHours?.drivers||[])driverList.append(new Option(name,name));}
  const optionsFor=code=>[...(code==='CRANE'?craneList:driverList).options].map(o=>o.value);
  // "sts1", "STS 01", "mhc5" → STS01 / MHC05. Vazio ou "—" tira o guindaste.
  function craneCode(text){
    const t=String(text).trim();
    if(!t||t==='—'||t==='-')return '';
    const m=/^(STS|MHC)\s*0*(\d{1,2})$/i.exec(t);
    const eq=m?m[1].toUpperCase()+String(m[2]).padStart(2,'0'):null;
    return eq&&E.equipmentOptions.includes(eq)?eq:null;
  }
  function commitPicker(node,i,code){
    const slot={...window.getGangPhraseContext(),...window.getVosSchedule(),hour:i};
    if(code==='CRANE'){
      const eq=craneCode(node.value),current=E.shownEquipment(window.vosAnalysis.keyOf(slot),lastStates?.[i]);
      if(eq===null){
        node.value=pretty(current).replace('—','');
        window.vosAssistant?.notify?.('Guindaste não reconhecido. Use '+E.equipmentOptions.filter(Boolean).map(pretty).join(', ')+'.');return;
      }
      node.value=eq?pretty(eq):'';
      if(eq===current)return;
      if(i!==active)hours.children[i].click();
      const control=$('hour-equipment');
      control.value=eq;control.dispatchEvent(new Event('change'));
      node.value=control.value?pretty(control.value):'';
    }else{
      const name=node.value.trim().replace(/\s+/g,' ');
      node.value=name;
      if(name===window.gangHours.driverAt(slot))return;
      if(name&&!optionsFor('DRIVER').includes(name))driverList.append(new Option(name,name));
      if(i!==active)hours.children[i].click();
      window.gangHours.setDriver(slot,name);
    }
  }
  // Foca o seletor (guindaste/operador) de uma hora, trocando de hora se preciso.
  function picker(index,code){
    if(index<0||index>5)return;
    if(index!==active){
      if(grid.contains(document.activeElement))document.activeElement.blur();
      hours.children[index].click();
    }
    const node=rows[index]?.get(code)?.querySelector('input');
    if(node){node.focus({preventScroll:true});node.select();reveal(node);}
  }
  // Setas andam pela grade como nas outras células. Alt+↓ (ou a setinha) abre a lista.
  function pickerKeys(node,i,code){
    node.addEventListener('keydown',event=>{
      if((event.ctrlKey||event.metaKey)&&!event.shiftKey&&!event.altKey&&event.key.toLowerCase()==='d'){
        event.preventDefault();
        const above=i>0&&rows[i-1]?.get(code)?.querySelector('input')?.value;
        if(!above){window.vosAssistant?.notify?.(i?'A hora de cima está vazia nesta coluna.':'Primeira hora da escala · não há hora acima.');return;}
        node.value=above;commitPicker(node,i,code);node.select();
        return;
      }
      if(event.isComposing||event.ctrlKey||event.altKey||event.metaKey)return;
      const {key,shiftKey}=event;
      if(key==='Escape'){node.value=node.dataset.before??node.value;node.select();return;}
      if(key==='ArrowUp'||key==='ArrowDown'||key==='Enter'){
        event.preventDefault();
        if(key==='Enter')commitPicker(node,i,code);
        picker(i+(key==='ArrowUp'||key==='Enter'&&shiftKey?-1:1),code);
        return;
      }
      if(key==='ArrowLeft'||key==='ArrowRight'){
        const left=key==='ArrowLeft',a=node.selectionStart,b=node.selectionEnd,n=node.value.length;
        const all=a===0&&b===n,edge=a==null||(left?a===0&&b===0:a===n&&b===n);
        if(!all&&!edge)return;
        if(left&&code==='CRANE')return;
        event.preventDefault();
        if(left)picker(i,'CRANE');else code==='CRANE'?picker(i,'DRIVER'):select(i,fields[0]);
      }
    });
  }
  function mount(panel){
    fillDrivers();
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
      label.title=field==='TOTAL'?'Total de paradas: soma de CMO a OTH, como na coluna TOTAL do VOS no Excel. HCT e HLT ficam fora.':E.descriptions[field]||labelFor(field);
      label.append(el('strong',field),el('span',labelFor(field)));
      label.lastChild.dataset.brief=brief[field]||labelFor(field);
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
    grid.append(hours,cursor);
    grid.style.setProperty('--hour-tracks','repeat(6,var(--row-height))');
    if(typeof ResizeObserver==='function')new ResizeObserver(()=>{const input=focused();if(input){cursor.classList.add('sem-deslize');follow(input);void cursor.offsetWidth;cursor.classList.remove('sem-deslize');}}).observe(grid);
    for(const [index,input] of [...grid.querySelectorAll('.excel-cells input')].entries()){
      const code=fields[index];
      inputs.set(code,input);
      input.dataset.field=code;
      const heading=grid.querySelector('.sheet-label[data-field="'+code+'"]');
      input.addEventListener('focus',()=>{heading.classList.add('editing');follow(input);});
      input.addEventListener('blur',()=>{heading.classList.remove('editing');setTimeout(release,0);});
      input.addEventListener('paste',event=>pasteBlock(event,code));
      input.addEventListener('keydown',event=>{
        if(gridKeys(event,input,index,code))return;
        if(event.isComposing||event.ctrlKey||event.altKey||event.metaKey)return;
        const {key,shiftKey}=event;
        if(['ArrowUp','ArrowDown','Enter'].includes(key)){
          event.preventDefault();
          const target=active+(key==='ArrowUp'||key==='Enter'&&shiftKey?-1:1);
          if(target>=0&&target<6)select(target,code);else input.select();
        }else if(key==='Tab'){
          const next=fields[index+(shiftKey?-1:1)];
          if(next){event.preventDefault();select(active,next);}
        }else if(key==='ArrowLeft'||key==='ArrowRight'){
          // Como no Excel: anda de célula quando o texto está todo selecionado ou o cursor está na borda.
          const left=key==='ArrowLeft',a=input.selectionStart,b=input.selectionEnd,n=input.value.length;
          const all=a===0&&b===n,edge=a==null||(left?a===0&&b===0:a===n&&b===n);
          if(!all&&!edge)return;
          const next=fields[index+(left?-1:1)];
          if(next){event.preventDefault();select(active,next);}
          else if(left){event.preventDefault();picker(active,'DRIVER');}
        }
      });
    }
    // ---- Seleção (Shift+setas), apagar, Ctrl+D, Ctrl+C e colar bloco do Excel ----
    const keyFor=i=>window.vosAnalysis.keyOf({...window.getGangPhraseContext(),...window.getVosSchedule(),hour:i});
    const notify=m=>window.vosAssistant?.notify?.(m);
    const isTime=code=>window.vosExcel.timeMinutes&&!['LOAD','DISCH','GBM','HCM','HLL'].includes(code);
    const valueAt=(i,code)=>{const r=lastStates?.[i];if(!r)return '';const v=r.values[code]??(r.minutes[code]!=null?time(r.minutes[code]):'');return v==null?'':String(v);};
    const bounds=()=>range&&{r0:Math.min(range.row,range.toRow),r1:Math.max(range.row,range.toRow),c0:Math.min(range.col,range.toCol),c1:Math.max(range.col,range.toCol)};
    function clearRange(){range=null;paintRange();}
    function paintRange(){
      grid.querySelectorAll('.in-range').forEach(n=>n.classList.remove('in-range'));
      const b=bounds();
      if(!b||b.r0===b.r1&&b.c0===b.c1){rangeInfo.hidden=true;return;}
      let n=0,count=0,minutes=0,timed=0;
      for(let r=b.r0;r<=b.r1;r++)for(let c=b.c0;c<=b.c1;c++){
        const code=fields[c];n++;
        (r===active?inputs.get(code):rows[r].get(code))?.classList.add('in-range');
        const st=lastStates?.[r];if(!st)continue;
        if(st.minutes[code]!=null){minutes+=st.minutes[code];timed++;}
        else if(typeof st.values[code]==='number')count+=st.values[code];
      }
      rangeInfo.textContent=n+' células'+(count?' · soma '+count:'')+(timed?' · tempo '+time(minutes):'')+' · Delete apaga · Ctrl+C copia · Ctrl+D repete de cima';
      rangeInfo.hidden=false;
    }
    function eachCell(fn){const b=bounds();for(let r=b.r0;r<=b.r1;r++)for(let c=b.c0;c<=b.c1;c++)fn(r,fields[c],c);}
    function gridKeys(event,input,index,code){
      const {key,shiftKey}=event,ctrl=event.ctrlKey||event.metaKey;
      if(event.isComposing||event.altKey)return false;
      const arrows={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};
      if(shiftKey&&!ctrl&&arrows[key]){
        event.preventDefault();
        if(!range)range={row:active,col:index,toRow:active,toCol:index};
        range.toRow=Math.max(0,Math.min(5,range.toRow+arrows[key][0]));
        range.toCol=Math.max(0,Math.min(fields.length-1,range.toCol+arrows[key][1]));
        paintRange();return true;
      }
      const multi=range&&bounds()&&(bounds().r0!==bounds().r1||bounds().c0!==bounds().c1);
      if(multi&&!ctrl&&(key==='Delete'||key==='Backspace')){
        event.preventDefault();
        let n=0;eachCell((r,f)=>{if(window.vosExcel.setCell(keyFor(r),f,''))n++;});
        window.vosExcel.commitCells();clearRange();
        notify(n+' células apagadas · os tempos automáticos voltam · Ctrl+Z desfaz');return true;
      }
      if(multi&&ctrl&&key.toLowerCase()==='c'){
        event.preventDefault();
        const b=bounds(),lines=[];
        for(let r=b.r0;r<=b.r1;r++){const line=[];for(let c=b.c0;c<=b.c1;c++)line.push(valueAt(r,fields[c]));lines.push(line.join('\t'));}
        navigator.clipboard?.writeText(lines.join('\r\n')).then(()=>notify('Células copiadas'),()=>notify('O navegador não deixou copiar.'));
        return true;
      }
      if(ctrl&&!shiftKey&&key.toLowerCase()==='d'){
        event.preventDefault();
        if(multi){
          const b=bounds();let n=0;
          eachCell((r,f)=>{if(r>b.r0&&window.vosExcel.setCell(keyFor(r),f,valueAt(b.r0,f)))n++;});
          window.vosExcel.commitCells();clearRange();notify(n?'Valores de cima repetidos':'Selecione mais de uma hora para repetir.');
        }else if(active>0){
          const v=valueAt(active-1,code);
          input.value=v;input.dispatchEvent(new Event('input',{bubbles:true}));input.select();
          if(!v)notify('A hora de cima está vazia nesta coluna.');
        }else notify('Primeira hora da escala · não há hora acima.');
        return true;
      }
      if(range&&!shiftKey&&key!=='Shift'&&key!=='Control'&&key!=='Meta')clearRange();
      return false;
    }
    // Cola um bloco copiado do Excel (várias células) a partir da célula atual,
    // na mesma ordem de colunas do VOS (K:AE). Células vazias não apagam nada.
    function pasteBlock(event,code){
      const text=event.clipboardData?.getData('text/plain')||'';
      if(!/[\t\n]/.test(text.replace(/[\r\n]+$/,'')))return;
      event.preventDefault();
      const cols=window.vosExcel.sheetColumns,start=cols.indexOf(code);
      const lines=text.replace(/\r/g,'').replace(/\n+$/,'').split('\n').map(l=>l.split('\t'));
      let ok=0,bad=[],over=0;
      lines.forEach((cells,i)=>{
        const hour=active+i;
        if(hour>5){if(cells.some(c=>c.trim()))over++;return;}
        cells.forEach((v,j)=>{
          const col=cols[start+j];v=v.trim();
          if(!v||!col||col==='GUT'||col==='_')return;
          if(window.vosExcel.setCell(keyFor(hour),col,v))ok++;else bad.push(col+' '+v);
        });
      });
      window.vosExcel.commitCells();
      notify(ok+(ok===1?' valor colado':' valores colados')+(bad.length?' · ignorados: '+bad.slice(0,4).join(', '):'')+(over?' · '+over+' linha(s) além da última hora':'')+' · Ctrl+Z desfaz');
    }
    grid.after(rangeInfo);
    for(let i=0;i<6;i++){
      const cells=new Map();
      for(let j=2;j<columns.length;j++){
        const code=columns[j],cell=el('div','','sheet-value');
        cell.style.gridArea=(i+3)+' / '+(j+1);
        cell.dataset.field=code;cell.dataset.row=i;
        if(code==='CRANE'||code==='DRIVER'){
          // Clicou, digita (como as outras células). A setinha mostra a lista.
          const picker=el('input');picker.type='text';picker.autocomplete='off';picker.spellcheck=false;
          picker.setAttribute('list',code==='CRANE'?'sheet-crane-list':'sheet-driver-list');
          picker.placeholder='—';picker.maxLength=64;picker.dataset.picker=code;
          picker.addEventListener('focus',()=>{picker.dataset.before=picker.value;picker.select();});
          picker.addEventListener('change',()=>commitPicker(picker,i,code));
          // Escolher na lista grava na hora (o valor bate exatamente com uma opção).
          picker.addEventListener('input',()=>{if(optionsFor(code).includes(picker.value))commitPicker(picker,i,code);});
          pickerKeys(picker,i,code);cell.append(picker);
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
    $('summary-drawer').append(el('span','Atalhos na grade · Setas andam  ·  Shift+setas selecionam  ·  Ctrl+D repete de cima  ·  Ctrl+V cola do Excel  ·  Ctrl+Z desfaz  ·  Ctrl+Y refaz  ·  Ctrl+M metas  ·  Enter ↓  ·  Shift + Enter ↑  ·  Tab →  ·  Alt + ← → hora  ·  Alt + 1 a 5 terno  ·  Alt + P próxima pendência','sheet-hint'));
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
  // Troca de linha sem nada pular: todas as linhas têm a mesma altura e os valores
  // ficam parados. Só a faixa da linha ativa e o contorno da célula deslizam, por
  // transform (interface.css). Trocar de terno, escala ou navio posiciona direto.
  let placed='';
  function place(context){
    const same=context===placed;placed=context;
    if(!same&&typeof requestAnimationFrame==='function'){
      grid.classList.add('sem-deslize');
      requestAnimationFrame(()=>requestAnimationFrame(()=>grid.classList.remove('sem-deslize')));
    }
    grid.style.setProperty('--active-index',String(active));
    grid.classList.toggle('linha-alternada',active%2===1);
  }
  // Contorno único da célula em edição: anda junto com o foco, como no Excel.
  const cursor=el('div','','sheet-cursor');cursor.setAttribute('aria-hidden','true');
  function follow(input){
    const cell=(input.closest('label')||input).getBoundingClientRect(),box=grid.getBoundingClientRect();
    if(!cell.width)return;
    const first=!cursor.classList.contains('visivel');
    if(first)cursor.classList.add('sem-deslize');
    cursor.style.setProperty('--x',(cell.left-box.left)+'px');
    cursor.style.setProperty('--w',cell.width+'px');
    if(first){void cursor.offsetWidth;cursor.classList.remove('sem-deslize');}
    cursor.classList.add('visivel');
  }
  const focused=()=>{const a=document.activeElement;return inputs.get(a?.dataset?.field)===a?a:null;};
  function release(){if(!focused())cursor.classList.remove('visivel');}
  function render(states){
    const panel=crew.querySelector('.excel-panel');
    if(!states||!panel)return;
    if(!grid)mount(panel);
    lastStates=states;
    if(active!==window.getVosSchedule().hour&&range)range=null;
    active=window.getVosSchedule().hour;
    tick();
    period.value=String(window.getVosSchedule().shift);
    const current=states[active],ctx=window.getGangPhraseContext();
    const slot={...ctx,...window.getVosSchedule()};
    const requested=window.vosStatement.requested(slot,states.some(r=>r.hasData));
    grid.querySelector('.req-select').value=requested?'REQUESTED':'NOT REQUESTED';
    grid.classList.toggle('requested',requested);
    updateHeadings(current);
    place([ctx.id,ctx.gang,window.getVosSchedule().date,window.getVosSchedule().shift].join('|'));
    grid.style.setProperty('--active-row',String(active+3));
    remarkContext.textContent=ctx.gang+'° TERNO   /   '+current.label+'   /   '+pretty(current.equipment);
    const {lines,summary}=sheetData(states,slot,requested);
    for(const r of states){
      const selected=r.index===active;
      const {adjust,deficit,qty,gut}=lines[r.index],slotKey=window.vosAnalysis.keyOf({...slot,hour:r.index});
      for(const [code,cell] of rows[r.index]){
        const data=fields.includes(code);
        if(code==='DRIVER'||code==='CHANGE'||code==='GUT'){
          cell.classList.toggle('is-active',selected);
          if(code==='DRIVER'){
            const picker=cell.firstChild,name=window.gangHours.driverAt({...slot,hour:r.index});
            if(name&&!optionsFor('DRIVER').includes(name))driverList.append(new Option(name,name));
            if(document.activeElement!==picker)picker.value=name;picker.setAttribute('aria-label','Operador '+r.label);
            cell.classList.toggle('missing-driver',requested&&r.hasData&&!!r.equipment&&!name);
          }else if(code==='CHANGE'){
            // Mostra o que houve e a hora; vazio fica só um "+" discreto.
            const b=cell.firstChild,kind=adjust.change;
            if(kind){
              const m=Number.isFinite(adjust.changeMinute)?(parseInt(r.label,10)*60+adjust.changeMinute)%1440:null;
              const at=m==null?'sem hora':String(Math.floor(m/60)).padStart(2,'0')+':'+String(m%60).padStart(2,'0');
              const name=document.createElement('b'),when=document.createElement('small');
              name.textContent=kind;when.textContent=at;b.replaceChildren(name,when);
              b.className='change-set change-'+kind.toLowerCase();
              b.title=kind+' às '+at+(kind==='TROCA'&&adjust.second?' · '+r.equipment+' → '+adjust.second:'')+' · clique para editar';
            }else{
              b.textContent='+';b.className='change-empty';
              b.title='Registrar TROCA, SAIU ou ENTROU de guindaste · '+r.label;
            }
            b.setAttribute('aria-label',b.title);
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
        // Origem e zero são só leitura visual: canto azul = digitado, zero esmaecido.
        const origin=data&&value!=null?E.originOf(slotKey,code):'';
        if((cell.dataset.origin||'')!==origin)cell.dataset.origin=origin;
        cell.toggleAttribute('data-zero',data?value===0:code==='TOTAL'&&r.hasData&&!qty);
        cell.classList.toggle('below-target',deficit&&['LOAD','DISCH','GBM','HCM'].includes(code)&&value!=null);
        cell.classList.toggle('is-issue',r.invalid.includes(code)||missing||r.missingPhrases.includes(code));
        const shown=code==='CRANE'?pretty(E.shownEquipment(slotKey,r)):code==='TOTAL'?(r.hasData?time(qty):''):
          r.invalid.includes(code)||missing?'!':r.values[code]??time(r.minutes[code]);
        if(code==='CRANE'){
          const picker=cell.firstChild;
          if(document.activeElement!==picker)picker.value=shown==='—'?'':shown;
          picker.setAttribute('aria-label','Guindaste em '+r.label);
        }else if(cell.textContent!==String(shown))cell.textContent=shown;
        const help=missing?'Falta tempo':r.invalid.includes(code)?'Valor inválido':r.missingPhrases.includes(code)?'Falta frase':shown;
        const title=code==='CRANE'?'Alterar o guindaste só em '+r.label:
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
  window.addEventListener('vos-progress-updated',()=>{if(grid&&!range)grid.querySelectorAll('.in-range').forEach(n=>n.classList.remove('in-range'));});
  window.addEventListener('vos-progress-updated',e=>render(e.detail?.states));
})();
