(() => {
  const read = key => {
    try { return JSON.parse(localStorage.getItem(key)) || {}; } catch { return {}; }
  };
  const ratesKey = 'vos-minutos-v1';
  const rowKey = 'vos-valores-excel-v1';
  const fields = 'LOAD DISCH GBM HCM HCT HLL HLT GUT _ CMO HSC CBR WCH WCY WCB SFT WTH JDL UNS WR OTH'.split(' ');
  const counts = new Set(['LOAD','DISCH','GBM','HCM','HLL']);
  const timeFields = new Set(['HCT','HLT','CMO','HSC','CBR','WCH','WCY','WCB','SFT','WTH','JDL','UNS','WR','OTH']);
  const descriptions = {
    LOAD:'Carga', DISCH:'Descarga', GBM:'Gear box', HCM:'Movimentos de tampas',
    HCT:'Tempo de tampas', HLL:'Qtd. de excessos', HLT:'Tempo de excesso', GUT:'Sem utilização',
    CMO:'Translado / casaria', HSC:'Passagem de serviço', CBR:'Quebra do guindaste',
    WCH:'Remoção na praça', WCY:'Congestionamento', WCB:'Quebra no pátio',
    SFT:'Segurança', WTH:'Clima', JDL:'Navio / tripulação', UNS:'Falha dos TPAs',
    WR:'Reefer', OTH:'Outros'
  };
  const defaults = {HCT_STS:4,HCT_MHC:7,CMO_STS:3,CMO_MHC:6,WCH:2,HSC:11,HLT:15,CBR:null,WCY:null,WCB:null,SFT:null,WTH:null,JDL:null,UNS:null,WR:null,OTH:null};
  defaults.CMO_STS_CASARIA=15;
  const labels = {
    HCT_STS:'STS', HCT_MHC:'MHC', CMO_STS:'STS', CMO_MHC:'MHC',
    CMO_STS_CASARIA:'STS com casaria', WCH:'Remoção por contêiner', HLT:'Excesso por contêiner'
  };
  const rateGroups = [
    {title:'Tampas', keys:['HCT_STS','HCT_MHC']},
    {title:'Translados', keys:['CMO_STS','CMO_MHC','CMO_STS_CASARIA']},
    {title:'Outras operações', keys:['WCH','HSC','HLT']},
    {title:'Paralisações', stoppages:true, keys:['CBR','WCY','WCB','SFT','WTH','JDL','UNS','WR','OTH']}
  ];
  const rates = {...defaults,...read(ratesKey)};
  const overrides = read(rowKey);
  const basisKey='vos-calculation-basis-v1';
  const bases=read(basisKey);
  const equipmentKey='vos-equipment-timeline-v1';
  const equipmentTimelines=read(equipmentKey);
  // Merge only local changes into the most recent map. Never replay another
  // hour (or another cell in the same row) from this tab's cached snapshot.
  const maps=new Map([[rowKey,overrides],[basisKey,bases],[equipmentKey,equipmentTimelines]]);
  const baseline=new Map();
  const clone=data=>JSON.parse(JSON.stringify(data));
  const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
  function accept(key,data){
    const cache=maps.get(key);
    if(cache!==data){
      for(const id of Object.keys(cache))if(!Object.hasOwn(data,id))delete cache[id];
      Object.assign(cache,data);
    }
    baseline.set(key,clone(data));
  }
  for(const [key,data] of maps)accept(key,data);
  function mergeMap(key,value){
    const old=baseline.get(key),latest=JSON.parse(localStorage.getItem(key)||'{}');
    const external=!same(old,latest);
    let conflict=false;
    function merge(target,prior,next,field){
      if(same(prior[field],next[field]))return;
      if(!same(target[field],prior[field])&&!same(target[field],next[field])){
        conflict=true;return;
      }
      if(Object.hasOwn(next,field))target[field]=next[field];else delete target[field];
    }
    for(const id of new Set([...Object.keys(old),...Object.keys(value)])){
      if(same(value[id],old[id]))continue;
      if(key!==rowKey){merge(latest,old,value,id);continue;}
      const before=old[id]||{},after=value[id]||{},row=latest[id]||{};
      for(const field of new Set([...Object.keys(before),...Object.keys(after)]))merge(row,before,after,field);
      latest[id]=row;
    }
    localStorage.setItem(key,JSON.stringify(latest));
    accept(key,latest);
    if(external)queueMicrotask(()=>window.dispatchEvent(new CustomEvent('vos-external-row',{detail:{conflict}})));
    return !conflict;
  }
  window.addEventListener('storage',event=>{
    if(!maps.has(event.key)&&event.key!==ratesKey)return;
    if(event.key===ratesKey)Object.assign(rates,defaults,read(ratesKey));
    else accept(event.key,read(event.key));
    window.dispatchEvent(new CustomEvent('vos-external-row',{detail:{conflict:false}}));
  });
  const equipmentOptions=['','STS01','STS02','MHC03','MHC05','MHC06'];
  function equipmentPosition(key){
    let parts;try{parts=JSON.parse(key);}catch{return null;}
    if(!Array.isArray(parts)||parts.length!==5)return null;
    const [id,gang,date,shift,hour]=parts;
    if(typeof id!=='string'||!Number.isInteger(gang)||gang<1||gang>5||!/^\d{4}-\d{2}-\d{2}$/.test(date)||![1,7,13,19].includes(shift)||!Number.isInteger(hour)||hour<0||hour>5)return null;
    const time=Date.parse(date+'T00:00:00Z')+(shift+hour)*3600000;
    return Number.isFinite(time)?{id,gang,time,group:JSON.stringify([id,gang])}:null;
  }
  function equipmentFor(context,key){
    const position=equipmentPosition(key),timeline=position&&equipmentTimelines[position.group];
    if(!timeline)return context?.equipment||'';
    const change=timeline.changes?.filter(change=>change.time<=position.time).sort((a,b)=>b.time-a.time)[0];
    return change?change.equipment:(bases[key]?.equipment??timeline.initial??context?.equipment??'');
  }
  // Guindaste mostrado na grade: só em hora com registro ou em que ele foi escolhido.
  // Hora vazia fica em branco; ao lançar, vale o guindaste do terno (equipmentFor).
  function shownEquipment(key,row){
    if(row?.hasData)return row.equipment||'';
    const position=equipmentPosition(key),timeline=position&&equipmentTimelines[position.group];
    return timeline?.changes?.find(c=>c.time===position.time&&c.chosen)?.equipment||'';
  }
  // Hora sem guindaste: tampas e translado dependem do tipo (STS ou MHC). Usa o
  // guindaste mais próximo do mesmo terno só para o cálculo e avisa para escolher.
  function nearbyEquipment(key){
    const position=equipmentPosition(key),timeline=position&&equipmentTimelines[position.group];
    if(!timeline)return '';
    let best='',gap=Infinity;
    for(const c of timeline.changes||[]){
      const d=Math.abs(c.time-position.time);
      if(c.equipment&&kind({equipment:c.equipment})&&(d<gap||d===gap&&c.time>position.time)){best=c.equipment;gap=d;}
    }
    if(!best&&kind({equipment:timeline.initial}))best=timeline.initial;
    return gap<=12*3600000||best===timeline.initial?best:'';
  }
  // Chave da hora seguinte do mesmo terno (passa para a próxima escala e o próximo dia).
  function nextHourKey(key){
    const [id,gang,date,shift,hour]=JSON.parse(key);
    if(hour<5)return JSON.stringify([id,gang,date,shift,hour+1]);
    const shifts=[1,7,13,19],i=shifts.indexOf(shift);
    if(i<3)return JSON.stringify([id,gang,date,shifts[i+1],0]);
    const next=new Date(Date.parse(date+'T00:00:00Z')+86400000).toISOString().slice(0,10);
    return JSON.stringify([id,gang,next,1,0]);
  }
  // onlyHour: a troca vale só para esta hora; a hora seguinte fica como estava,
  // inclusive em branco. Cada hora é preenchida uma por vez, como o DRIVER.
  function setEquipment(context,key,equipment,{onlyHour=false}={}){
    const position=equipmentPosition(key);
    if(!position||context?.id!==position.id||context.gang!==position.gang||!equipmentOptions.includes(equipment))return false;
    const previous=equipmentTimelines[position.group];
    const following=onlyHour?nextHourKey(key):null,nextTime=position.time+3600000;
    const keepNext=following?equipmentFor(context,following):null;
    const changes=[...(previous?.changes||[]).filter(change=>change.time!==position.time),{time:position.time,equipment,chosen:true}];
    if(following&&keepNext!==equipment&&!changes.some(change=>change.time===nextTime))changes.push({time:nextTime,equipment:keepNext});
    const timeline={initial:previous?.initial??bases[key]?.equipment??context.equipment??'',changes:changes.sort((a,b)=>a.time-b.time)};
    equipmentTimelines[position.group]=timeline;
    if(!persist(equipmentKey,equipmentTimelines)){accept(equipmentKey,read(equipmentKey));return false;}
    const until=timeline.changes.find(change=>change.time>position.time)?.time??Infinity;
    // Preserve saved rates and manual values. Only the equipment changes from
    // this hour up to the next explicit change for this ship and gang.
    for(const [savedKey,saved] of Object.entries(bases)){
      const savedPosition=equipmentPosition(savedKey);
      if(savedPosition?.group===position.group&&savedPosition.time>=position.time&&savedPosition.time<until)saved.equipment=equipment;
    }
    return persist(basisKey,bases);
  }
  let activeContext=null,activeText='',activeTotal=null;
  function persist(key,value){
    try{if(maps.has(key))return mergeMap(key,value);localStorage.setItem(key,JSON.stringify(value));return true;}
    catch{window.dispatchEvent(new CustomEvent('vos-save-error',{detail:'Não foi possível salvar os valores neste navegador.'}));return false;}
  }
  function basis(context,key,hasData){
    if(!bases[key]&&hasData){bases[key]={rates:{...rates},equipment:context?.equipment||''};persist(basisKey,bases);}
    if(bases[key]&&!bases[key].equipment&&context?.equipment){bases[key].equipment=context.equipment;persist(basisKey,bases);}
    return bases[key]||{rates,equipment:context?.equipment||''};
  }
  // Capture the current rules for existing records before the user changes settings.
  const fleet=read('vos-auto-ships-v1');
  const texts=read('vos-hourly-phrases-v1');
  for(const key of new Set([...Object.keys(texts),...Object.keys(overrides)])){
    let parts;try{parts=JSON.parse(key);}catch{continue;}
    if(!Array.isArray(parts)||parts.length!==5||(!texts[key]?.trim()&&!Object.keys(overrides[key]||{}).length))continue;
    const ship=fleet.ships?.find(ship=>ship.id===parts[0]);
    const context={equipment:ship?.equipment?.[parts[1]-1]||''};
    basis({equipment:equipmentFor(context,key)},key,true);
  }
  const kind = context => /^(STS|MHC)/i.exec(context?.equipment || '')?.[1].toUpperCase();
  const hatchRate = context => rates['HCT_'+kind(context)];
  const format = minutes => String(Math.floor(minutes/60)).padStart(2,'0')+':'+String(minutes%60).padStart(2,'0');
  function normalizeTime(value) {
    const text = String(value).trim();
    // 8 → 00:08 · 45 → 00:45 · 105 → 01:05 · 0130 → 01:30 · 1h05 / 1.05 / 1,05 → 01:05
    if (/^\d{3,4}$/.test(text)&&Number(text.slice(-2))<60) return format(Number(text.slice(0,-2))*60+Number(text.slice(-2)));
    if (/^\d+$/.test(text)) return format(Number(text));
    const loose=/^(\d+)\s*[hH.,]\s*([0-5]?\d)?$/.exec(text);
    if (loose) return format(Number(loose[1])*60+Number(loose[2]||0));
    const match = /^(\d+):([0-5]?\d)$/.exec(text);
    return match ? format(Number(match[1]) * 60 + Number(match[2])) : text;
  }
  function timeMinutes(value) {
    const match = /^(\d+):([0-5]\d)$/.exec(normalizeTime(value));
    if (!match) return null;
    const minutes = Number(match[1]) * 60 + Number(match[2]);
    return Number.isSafeInteger(minutes) ? minutes : null;
  }
  const button = document.getElementById('nav-rates');
  const dialog=document.createElement('dialog');
  dialog.id='rates-dialog';
  dialog.className='rates-dialog';
  dialog.setAttribute('aria-labelledby','rates-heading');
  dialog.setAttribute('aria-describedby','rates-help');
  dialog.innerHTML=`<form>
    <div class="rates-header">
      <div>
        <h2 id="rates-heading">Configurar tempos</h2>
        <p id="rates-help">Tempos em minutos para novos registros. Os registros anteriores mantêm as regras salvas.</p>
      </div>
      <button class="rates-close" type="button" data-rates-close aria-label="Fechar configuração de tempos">×</button>
    </div>
    <div class="rates-content">
      <div class="rates-groups"></div>
    </div>
    <footer class="rates-actions">
      <button type="button" data-rates-close>Cancelar</button>
      <button class="primary" type="submit">Salvar tempos</button>
    </footer>
  </form>`;
  document.body.append(dialog);
  const form=dialog.querySelector('form');
  const editableRates=rateGroups.flatMap(group=>group.keys);
  function rateField(key){
    const label=document.createElement('label');
    label.className='rate-field';
    const code=key.split('_')[0];
    const badge=document.createElement('strong');
    badge.className='rate-code';
    badge.textContent=code;
    const caption=document.createElement('span');
    caption.className='rate-caption';
    const name=document.createElement('span');
    name.textContent=labels[key]||descriptions[code];
    caption.append(badge,name);
    const input=document.createElement('input');
    Object.assign(input,{name:key,type:'number',min:'0',max:'1440',step:'1',inputMode:'numeric',placeholder:'Manual'});
    const value=document.createElement('span');
    value.className='rate-value';
    const unit=document.createElement('span');
    unit.className='rate-unit';
    unit.textContent='min';
    unit.setAttribute('aria-hidden','true');
    value.append(input,unit);
    label.append(caption,value);
    return label;
  }
  const ratesContent=form.querySelector('.rates-content');
  const operations=form.querySelector('.rates-groups');
  for(const {title,keys,stoppages} of rateGroups){
    const section=document.createElement('section');
    section.className=stoppages?'rates-stoppages':'rates-group';
    const heading=document.createElement('h3');
    heading.textContent=title;
    const grid=document.createElement('div');
    grid.className='rates-grid';
    grid.append(...keys.map(rateField));
    section.append(heading,grid);
    (stoppages?ratesContent:operations).append(section);
  }
  button.onclick=()=>{
    for(const key of editableRates)form.elements[key].value=rates[key]??'';
    dialog.showModal();
    ratesContent.scrollTop=0;
  };
  for(const closeButton of form.querySelectorAll('[data-rates-close]'))closeButton.onclick=()=>dialog.close();
  form.onsubmit=e=>{
    e.preventDefault();
    if(!form.reportValidity())return;
    const nextRates={...rates};for(const key of editableRates)nextRates[key]=form.elements[key].value===''?null:Number(form.elements[key].value);
    if(!persist(ratesKey,nextRates))return;
    Object.assign(rates,nextRates);
    dialog.close();window.dispatchEvent(new Event('vos-rates-updated'));
  };
  const panel=document.createElement('section');
  panel.className='excel-panel';
  panel.innerHTML='<header class="excel-context"><strong class="excel-context-ship"></strong><span class="excel-context-separator" aria-hidden="true">›</span><span class="excel-context-gang"></span><span class="excel-context-separator" aria-hidden="true">›</span><span class="excel-context-hour"></span><small class="excel-context-hint"></small></header><div class="excel-content"><h3>Dados para o Excel</h3><div class="excel-blocks"><section class="excel-block" aria-labelledby="excel-moves-heading"><header class="excel-block-heading"><h4 id="excel-moves-heading">Movimentos e desempenho</h4><button type="button" data-copy-block="moves"></button></header><div class="excel-scroll"><div class="excel-cells" data-block="moves"></div></div></section><section class="excel-block" aria-labelledby="excel-stops-heading"><header class="excel-block-heading"><h4 id="excel-stops-heading">Paradas operacionais</h4><button type="button" data-copy-block="stops"></button></header><div class="excel-scroll"><div class="excel-cells" data-block="stops"></div></div></section></div><div class="excel-protected" hidden></div><div class="excel-copy-status" role="status" aria-live="polite"></div></div>';
  const content=panel.querySelector('.excel-content'),status=panel.querySelector('.excel-copy-status');
  const movementCells=panel.querySelector('[data-block="moves"]'),delayCells=panel.querySelector('[data-block="stops"]');
  const inputs={};
  const origins={},resets={};
  let currentKey;
  const flashTimers=new Map();
  function clearFlashes(){
    for(const timer of flashTimers.values())clearTimeout(timer);
    flashTimers.clear();
    panel.querySelectorAll('.excel-cell-flash').forEach(cell=>cell.classList.remove('excel-cell-flash'));
  }
  let phraseCodes = new Set();
  const warning = document.createElement('div');
  warning.className = 'excel-phrase-warning';
  warning.setAttribute('role','status');
  content.append(warning);
  function updatePhraseWarnings() {
    const missing = [];
    for (const [field,input] of Object.entries(inputs)) {
      const hasTime = timeMinutes(input.value || input.dataset.auto || '') > 0;
      const needsPhrase = timeFields.has(field) && hasTime && !phraseCodes.has(field);
      input.classList.toggle('needs-phrase',needsPhrase);
      input.title = needsPhrase ? 'Adicione uma frase de '+field+' no preenchimento desta hora' : descriptions[field];
      if(field==='GBM')input.title='Edite ou apague a quantidade. Alterar a quantidade nas frases GBM retoma o cálculo automático.';
      if(needsPhrase)missing.push(field);
    }
    warning.textContent = missing.length ? 'Tempo sem frase no preenchimento · '+missing.join(', ') : '';
  }
  let editing=null;
  function checkpoint(field){
    if(editing===field)return;
    editing=field;
    const key=currentKey,value=overrides[key]?.[field];
    window.dispatchEvent(new CustomEvent('vos-before-cell-edit',{detail:{key,field,value}}));
  }
  function restoreCell({key,field,value}){
    const row=overrides[key]??={};
    if(value===undefined)delete row[field];else row[field]=value;
    persist(rowKey,overrides);
  }
  for(const field of fields){
    if(field==='_')continue;
    const cells=field==='GUT'?panel.querySelector('.excel-protected'):fields.indexOf(field)<7?movementCells:delayCells;
    const label=document.createElement('label');label.textContent=field;
    label.className=timeFields.has(field)?'excel-time':counts.has(field)?'excel-count':field==='GUT'?'excel-locked-cell':'';
    const input=document.createElement('input');
    input.setAttribute('aria-label',field+(counts.has(field)?' quantidade':' tempo em HH:MM'));
    input.pattern=counts.has(field)?'[0-9]+':'[0-9]+(?:[:hH.,][0-5]?[0-9]?)?';
    input.setCustomValidity('');
    if(field==='GUT'){input.disabled=true;input.className='excel-locked';input.title='Sem valor para esta operação';}
    if(counts.has(field))input.inputMode='numeric';
    input.oninput=()=>{
      if(input.readOnly)return;
      checkpoint(field);
      if(timeFields.has(field))input.value=input.value.replace(/[^0-9:hH.,]/g,'');
      status.textContent='';
      const row=overrides[currentKey] ||= {};
      if(input.value||field==='GBM'&&activeTotal.gbm)row[field]=input.value;else delete row[field];
      if(field==='GBM'&&!input.value)input.placeholder='—';
      basis(activeContext,currentKey,true);persist(rowKey,overrides);updateOrigins();
      updatePhraseWarnings();
      window.dispatchEvent(new Event('vos-excel-edited'));
    };
    input.addEventListener('blur',()=>{
      editing=null;
      if(!timeFields.has(field)||!input.value.trim()||input.value===normalizeTime(input.value))return;
      input.value=normalizeTime(input.value);
      const row=overrides[currentKey] ||= {};
      if(input.value)row[field]=input.value;else delete row[field];
      persist(rowKey,overrides);updateOrigins();
      updatePhraseWarnings();
    });
    const description = document.createElement('small');
    description.className = 'excel-description';
    description.textContent = ({HCM:'Mov. de tampas',WCY:'Fila no terminal',CBR:'Quebra STS / MHC'})[field]||descriptions[field];
    description.title = descriptions[field];
    const origin=document.createElement('small');origin.className='excel-origin';origins[field]=origin;
    const reset=document.createElement('button');reset.type='button';reset.className='excel-reset';reset.textContent='↺';reset.title='Voltar ao automático: '+field;reset.setAttribute('aria-label',reset.title);reset.hidden=true;resets[field]=reset;
    reset.onclick=()=>{delete (overrides[currentKey]||{})[field];persist(rowKey,overrides);render(activeContext,currentKey,'',activeText,activeTotal,panel.parentElement);window.dispatchEvent(new Event('vos-excel-edited'));};
    reset.addEventListener('click',()=>{editing=null;checkpoint(field);editing=null;},true);
    label.append(description,input,origin,reset);cells.append(label);inputs[field]=input;
  }
  function updateOrigins(){
    for(const [field,input] of Object.entries(inputs)){
      const manual=Object.hasOwn(overrides[currentKey]||{},field)&&!input.readOnly;
      origins[field].textContent=field==='GUT'?'Protegido':manual?(isSource(currentKey,field)?(input.dataset.continued?'Excel + novos':'Do Excel'):'Manual'):input.dataset.auto?'Automático':'';
      resets[field].hidden=!manual;
      const from=input.value&&field!=='GUT'?originOf(currentKey,field):'';
      if((input.parentElement.dataset.origin||'')!==from)input.parentElement.dataset.origin=from;
    }
  }
  const recalcNote=document.createElement('div');recalcNote.className='excel-recalculate';
  recalcNote.innerHTML='<span>Cálculo com as regras salvas nesta hora.</span><button type="button">Recalcular hora</button><span class="excel-recalculate-confirm" hidden>Usar os tempos e o equipamento atuais? Os ajustes manuais serão mantidos. <button type="button">Recalcular</button><button type="button">Cancelar</button></span>';
  content.append(recalcNote);
  const recalcConfirm=recalcNote.querySelector('.excel-recalculate-confirm');
  recalcNote.querySelector('button').onclick=()=>{recalcConfirm.hidden=false;};
  recalcConfirm.querySelector('button').onclick=()=>{bases[currentKey]={...bases[currentKey],rates:{...rates},equipment:activeContext?.equipment||''};persist(basisKey,bases);recalcConfirm.hidden=true;window.dispatchEvent(new Event('vos-rates-updated'));};
  recalcConfirm.querySelector('button:last-child').onclick=()=>{recalcConfirm.hidden=true;};
  const copyRowButton=panel.querySelector('[data-copy-block="moves"]');
  const copyDelaysButton=panel.querySelector('[data-copy-block="stops"]');
  const copyIcon='<svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><rect x="7" y="7" width="10" height="10" rx="1.5" stroke="currentColor" stroke-width="1.3"/><path d="M12 7V3H3v9h4" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/></svg>';
  const groups=[
    {button:copyRowButton,fields:fields.slice(0,7),label:'Copiar movimentos',success:'Movimentos copiados',start:'LOAD',range:'K:Q'},
    {button:copyDelaysButton,fields:fields.slice(fields.indexOf('CMO')),label:'Copiar paradas',success:'Paradas copiadas',start:'CMO',range:'T:AE'}
  ];
  function resetCopyButton(group){
    group.button.innerHTML=copyIcon;const caption=document.createElement('span');caption.textContent=group.label;group.button.append(caption);
    group.button.classList.remove('copy-success');group.block.classList.remove('is-copied');
    group.button.title=group.label+' ('+group.fields[0]+' a '+group.fields.at(-1)+'). Cole em '+group.start+' no horário desejado · '+group.range;
    group.button.setAttribute('aria-label',group.button.title);
  }
  for(const group of groups){
    group.block=group.button.closest('.excel-block');
    resetCopyButton(group);
    group.button.onclick=()=>copyBlock(group);
  }
  async function copyBlock(group){
    const copiedKey=currentKey;
    for(const field of group.fields){const input=inputs[field];
      if(!timeFields.has(field)||!input.value.trim())continue;
      input.value=normalizeTime(input.value);
    }
    for(const field of group.fields)if(!inputs[field].reportValidity())return;
    const text=group.fields.map(f=>inputs[f]?.value||inputs[f]?.dataset.auto||'').join('\t');
    try{await navigator.clipboard.writeText(text);}
    catch{
      const temp=document.createElement('textarea');temp.value=text;panel.append(temp);temp.select();
      let ok=false;try{ok=document.execCommand('copy');}catch{}
      if(!ok){status.classList.add('copy-error');status.textContent='Pressione Ctrl+C e cole na célula '+group.start+'.';temp.setAttribute('aria-label',group.label+' — conteúdo para copiar');temp.onblur=()=>temp.remove();return;}
      temp.remove();
    }
    window.vosLaunch?.copied(copiedKey,group.button.dataset.copyBlock,text);
    if(currentKey!==copiedKey)return;
    status.classList.remove('copy-error');status.textContent=group.success+'. Cole na célula '+group.start+' do horário desejado.';
    clearTimeout(group.timer);
    group.button.textContent='✓ '+group.success;
    group.button.classList.add('copy-success');
    group.block.classList.add('is-copied');group.button.title=group.success+' — cole em '+group.start;
    group.button.setAttribute('aria-label','Bloco copiado — cole em '+group.start);
    group.timer=setTimeout(()=>{
      resetCopyButton(group);
    },2200);
  }
  function units(text,total){
    text=window.vosRecords.separateOccurrences(text);
    const canon=window.vosRecords.canonicalLine||(line=>line);
    const heavy=text.split('\n').map(canon).reduce((sum,line)=>{
      const m=/^\s*HLT\s*:\s*(?:descarga|desembarque|carregamento|embarque)\s+(?:(?:de|do|da)\s+)?(?:excesso\s+(?:de\s+)?)?(\d+)?/i.exec(line);
      if(!m)return sum;return sum+(m[1]?Number(m[1]):/\bd[oa]\s+excesso\b/i.test(line)?1:0);
    },0);
    return {...total.codes,GBM:total.gbm,HCM:total.opened+total.closed,HLL:heavy,
      HCT:total.opened+total.closed,CMO:total.moves,casaria:total.casaria,WCH:total.removed,HLT:heavy};
  }
  function importStart(text,total,values){
    return {units:units(text,total),values:{...values},text};
  }
  // Unidades já cobertas pela linha importada. Recalcula pelo texto da importação
  // (quando guardado), para que uma melhora na leitura das frases não seja cobrada
  // como movimento novo, e nunca fica abaixo da quantidade do próprio Excel.
  function startUnits(start){
    const R=window.vosRecords;
    const base=typeof start.text==='string'&&R?.summarizeOccurrences?units(start.text,R.summarizeOccurrences(start.text)):start.units||{};
    const result={...base},count=field=>Number(start.values?.[field])||0;
    for(const [field,source] of [['HCM','HCM'],['HCT','HCM'],['HLL','HLL'],['HLT','HLL'],['GBM','GBM']])
      result[field]=Math.max(result[field]||0,count(source));
    return result;
  }
  // De onde veio o valor da célula: digitado, do Excel ou calculado. Só para exibir.
  function originOf(key,field){return !Object.hasOwn(overrides[key]||{},field)?'auto':isSource(key,field)?'excel':'manual';}
  function isSource(key,field){
    const start=bases[key]?.importStart;
    return start&&Object.hasOwn(start.values,field)&&start.values[field]===overrides[key]?.[field];
  }
  function calculateValues(context,text,total,key,inspect=false,previewBasis){
    context={...context,equipment:equipmentFor(context,key)};
    const saved=previewBasis||(inspect?(bases[key]||{rates,equipment:context.equipment}):basis(context,key,Boolean(text.trim()||Object.keys(overrides[key]||{}).length)));
    const usedRates=saved.rates,usedContext={...context,equipment:saved.equipment};
    const near=!kind(usedContext)&&!kind(context)?nearbyEquipment(key):'';
    if(near)usedContext.equipment=near;
    const current=units(text,total);
    const values={GBM:current.GBM,HCM:current.HCM,HLL:current.HLL};
    const initial=saved.importStart&&startUnits(saved.importStart);
    // Never reprice the original spreadsheet. Price only the additional units.
    const added=field=>Math.max(0,(current[field]||0)-(initial?.[field]||0)-(saved.described?.[field]||0));
    const continued={};
    if(initial)for(const field of ['GBM','HCM','HLL']){
      if(isSource(key,field)&&added(field))continued[field]=Number(saved.importStart.values[field])+added(field);
    }
    for(const field of timeFields){
      const rate=field==='HCT'||field==='CMO'?usedRates[field+'_'+kind(usedContext)]:usedRates[field];
      const qty=current[field];
      if(qty&&rate!=null){
        let minutes=qty*rate;
        if(field==='CMO'&&kind(usedContext)==='STS'){
          minutes=(total.moves-total.casaria)*rate+total.casaria*(usedRates.CMO_STS_CASARIA??rate);
        }
        values[field]=format(minutes);
        if(initial&&isSource(key,field)&&added(field)){
          let extra=added(field)*rate;
          if(field==='CMO'&&kind(usedContext)==='STS'){
            extra+=Math.min(added(field),added('casaria'))*((usedRates.CMO_STS_CASARIA??rate)-rate);
          }
          continued[field]=format((timeMinutes(saved.importStart.values[field])||0)+extra);
        }
      }
    }
    Object.defineProperty(values,'continued',{value:continued});
    Object.defineProperty(values,'inferred',{value:near});
    return values;
  }
  function rowValue(field,key,automatic){
    if(bases[key]?.imported&&Object.hasOwn(overrides[key]||{},field))return automatic.continued[field]??overrides[key][field];
    if(field==='GBM'&&Object.hasOwn(overrides[key]||{},field))return overrides[key][field];
    return overrides[key]?.[field]||automatic[field]||'';
  }
  function snapshot(context,key,text,total,inspect=false,preview=null){
    const automatic=calculateValues(context,text,total,key,inspect,preview?.basis);
    const values={};
    const minutes={};
    const missingPhrases=[];
    const missingTimes=[];
    const invalid=[];
    for(const field of [...counts,...timeFields]){
      const value=String(preview?(preview.values[field]??''):rowValue(field,key,automatic)).trim();
      if(counts.has(field)){
        if(/^\d+$/.test(value)&&Number.isSafeInteger(Number(value))) values[field]=Number(value);
        else if(value)invalid.push(field);
        continue;
      }
      const duration=timeMinutes(value);
      if(value&&duration===null)invalid.push(field);
      if(duration!==null)minutes[field]=duration;
      if(duration>0&&!total.codes[field])missingPhrases.push(field);
      if(duration===null&&!value&&total.codes[field])missingTimes.push(field);
    }
    const divergences=['HCM','HLL'].filter(field=>overrides[key]?.[field]!==undefined&&Number(values[field])!==Number(automatic[field]||0)&&Number(automatic[field]||0)>0);
    const totalMinutes=Object.values(minutes).reduce((sum,value)=>sum+value,0);
    const equipment=preview?preview.basis.equipment:equipmentFor(context,key);
    const equipmentMismatch=Boolean(bases[key]?.equipment&&equipment&&bases[key].equipment!==equipment);
    const hasData=Boolean(text.trim()||Object.keys(preview?.values||overrides[key]||{}).length||(preview?.basis||bases[key])?.mph?.change);
    const issues=[];
    if(missingPhrases.length)issues.push('Falta frase: '+missingPhrases.join(', '));
    if(missingTimes.length)issues.push('Falta tempo: '+missingTimes.join(', '));
    if(invalid.length)issues.push('Valor inválido: '+invalid.join(', '));
    if(divergences.length)issues.push('Quantidade diferente das frases: '+divergences.join(', '));
    if(totalMinutes>60)issues.push('Tempos somam '+totalMinutes+' min nesta hora (limite de 60 min)');
    if(equipmentMismatch)issues.push('Equipamento alterado: confira o cálculo salvo');
    if(total.unknown)issues.push('Quantidade não reconhecida em HCT ou WCH');
    if(automatic.inferred&&hasData)issues.push('Hora sem guindaste · tempos calculados com o '+automatic.inferred.replace(/^([A-Z]+)(\d+)$/,'$1 $2')+' da hora vizinha. Escolha o guindaste.');
    const state=!hasData?'empty':issues.length?'review':!Object.keys(values).length&&!Object.keys(minutes).length?'draft':'ready';
    const details=inspect?{automatic,manual:{...overrides[key]},savedEquipment:bases[key]?.equipment,fromExcel:preview?Object.keys(preview.values||{}):[...counts,...timeFields].filter(field=>isSource(key,field))}:null;
    return {values,minutes,missingPhrases,missingTimes,invalid,divergences,totalMinutes,equipmentMismatch,equipment,hasData,issues,state,...details};
  }
  function render(context,key,hour,text,total,section){
    if(!context)return;
    if(currentKey===key&&activeTotal&&activeTotal.gbm!==total.gbm&&!bases[key]?.imported&&Object.hasOwn(overrides[key]||{},'GBM')){
      delete overrides[key].GBM;
      persist(rowKey,overrides);
    }
    if(currentKey!==key){clearFlashes();for(const group of groups){clearTimeout(group.timer);resetCopyButton(group);}panel.querySelectorAll('.excel-review-target').forEach(node=>node.classList.remove('excel-review-target'));}
    currentKey=key;
    activeContext={...context,equipment:equipmentFor(context,key)};activeText=text;activeTotal=total;
    phraseCodes = new Set(Object.keys(total.codes));
    if(!panel.isConnected)section.querySelector('#summary-drawer').before(panel);
    panel.querySelector('.excel-context-ship').textContent=context.name;
    panel.querySelector('.excel-context-gang').textContent=window.vosGangLabel?.(context.gang)||`${context.gang}° TERNO`;
    if(hour)panel.querySelector('.excel-context-hour').textContent=hour;
    let date='';try{date=JSON.parse(key)[2]?.split('-').reverse().join('/')||'';}catch{}
    const equipment=activeContext.equipment?.replace(/^([A-Z]+)(\d+)$/i,'$1 $2');
    panel.querySelector('.excel-context-hint').textContent=(equipment?'Equipamento '+equipment:'Sem equipamento')+(date?' · '+date:'');
    const values=calculateValues(context,text,total,key);
    for(const [field,input] of Object.entries(inputs)){
      input.dataset.auto=bases[key]?.imported&&overrides[key]?.[field]===''?'':String(values[field]||'');
      input.placeholder=input.dataset.auto||'—';
      if(field==='GBM'&&overrides[key]?.GBM==='')input.placeholder='—';
      input.dataset.continued=Object.hasOwn(values.continued,field)?'1':'';
      input.value=rowValue(field,key,values);
      if(timeFields.has(field))input.value=normalizeTime(input.value);
      if(field==='GUT'){input.value='';input.dataset.auto='';input.placeholder='';}
      input.setCustomValidity('');
    }
    status.textContent='';status.classList.remove('copy-error');
    updatePhraseWarnings();
    updateOrigins();recalcConfirm.hidden=true;
    const saved=bases[key];recalcNote.querySelector('span').textContent=saved?'Regras salvas nesta hora'+(saved.equipment?' · '+saved.equipment:''):'Regras atuais para novos registros';
  }
  function clearTimes(key) {
    const row = overrides[key] || {};
    const previous = {};
    for (const field of timeFields) {
      if (Object.hasOwn(row,field)) previous[field] = row[field];
      delete row[field];
    }
    overrides[key] = row;
    persist(rowKey,overrides);
    return previous;
  }
  function restoreTimes(key,previous) {
    Object.assign(overrides[key] ||= {},previous);
    persist(rowKey,overrides);
  }
  function focusField(code){
    const input=inputs[code];
    if(!input||input.disabled)return;
    panel.querySelectorAll('.excel-review-target').forEach(node=>node.classList.remove('excel-review-target'));
    input.classList.add('excel-review-target');
    input.focus({preventScroll:true});
    input.select();
    input.scrollIntoView?.({behavior:'smooth',block:'nearest',inline:'center'});
  }
  function clearReviewFocus(){panel.querySelectorAll('.excel-review-target').forEach(node=>node.classList.remove('excel-review-target'));}
  function flashFields(code){
    const fieldCodes=({HCT:['HCM','HCT'],HLT:['HLL','HLT']})[code]||[code];
    const cells=fieldCodes.map(field=>inputs[field]?.closest('label')).filter(Boolean);
    for(const cell of cells){
      clearTimeout(flashTimers.get(cell));cell.classList.add('excel-cell-flash');
      flashTimers.set(cell,setTimeout(()=>{cell.classList.remove('excel-cell-flash');flashTimers.delete(cell);},2000));
    }
    const key=currentKey;
    if(cells.length)window.requestAnimationFrame?.(()=>{
      if(currentKey===key&&!panel.closest('[hidden]'))(inputs[code]||cells[0]).scrollIntoView?.({behavior:'smooth',block:'nearest',inline:'center'});
    });
  }
  // Grava um campo de qualquer hora (colar bloco, apagar seleção). '' volta ao automático.
  function setCell(key,field,value){
    if(!fields.includes(field)||field==='_'||field==='GUT'||(!counts.has(field)&&!timeFields.has(field)))return false;
    let text=String(value??'').trim();
    if(timeFields.has(field)&&text){text=normalizeTime(text);if(timeMinutes(text)===null)return false;}
    if(counts.has(field)&&text&&!/^\d+$/.test(text))return false;
    const row=overrides[key]||={};
    if(text||field==='GBM'&&key===currentKey&&activeTotal?.gbm)row[field]=text;else delete row[field];
    if(!Object.keys(row).length)delete overrides[key];
    const ctx={...activeContext,equipment:equipmentFor(activeContext,key)};
    if(text)basis(ctx,key,true);
    return true;
  }
  function commitCells(){
    persist(rowKey,overrides);
    if(currentKey&&activeContext)render(activeContext,currentKey,'',activeText,activeTotal,panel.parentElement);
    window.dispatchEvent(new Event('vos-excel-edited'));
  }
  window.vosExcel={originOf,render,setCell,commitCells,timeMinutes,normalizeTime,sheetColumns:fields.slice(),hatchRate,clearTimes,restoreTimes,snapshot,descriptions,format,focusField,clearReviewFocus,flashFields,equipmentFor,shownEquipment,setEquipment,equipmentOptions,currentRow:()=>Object.fromEntries([...counts,...timeFields].map(field=>[field,inputs[field].value||inputs[field].dataset.auto||'']))};
  window.vosExcel.importStart=importStart;
  // A description added in review can refer to moves already in the workbook.
  // Keep the imported baseline intact. Only subsequent new moves add to it.
  window.vosExcel.describeImport=(key,code,text,total)=>{
    const base=bases[key];
    if(!base?.importStart||currentKey!==key)return;
    const previous=base.described,described={...previous};
    const after=units(text,total),before=units(activeText,activeTotal);
    const count=({HCT:'HCM',HLT:'HLL',GBM:'GBM'})[code];
    for(const field of new Set([code,count])){
      if(!field||!isSource(key,field))continue;
      const amount=field===count?Number(overrides[key][field]):timeMinutes(overrides[key][field]);
      const delta=(after[field]||0)-(before[field]||0);
      if(!(amount>0&&delta>0))continue;
      const covered=(startUnits(base.importStart)[field]||0)+(previous?.[field]||0);
      const extra=Math.max(0,after[field]-Math.max(covered,before[field]||0));
      if(extra)described[field]=(previous?.[field]||0)+extra;
    }
    if(code==='CMO'&&described.CMO>0)described.casaria=Math.max(0,total.casaria-(startUnits(base.importStart).casaria||0));
    if(!Object.keys(described).length||same(previous,described))return;
    base.described=described;
    if(!persist(basisKey,bases)){
      accept(basisKey,read(basisKey));
      throw Error('Não foi possível vincular a frase ao lançamento. Confira os dados e tente novamente.');
    }
    return {key,previous,described};
  };
  window.vosExcel.undoDescription=({key,previous,described})=>{
    const base=bases[key];
    if(!base||!same(base.described,described))return;
    if(previous)base.described=previous;else delete base.described;
    if(!persist(basisKey,bases))accept(basisKey,read(basisKey));
  };
  window.vosExcel.restoreCell=restoreCell;
  window.vosExcel.configuredRates=()=>({...rates});
  window.vosExcel.previewOperations=(context,key,text,total)=>{
    const saved={...bases[key],equipment:context.equipment,rates:bases[key]?.rates||rates};
    const automatic=calculateValues(context,text,total,key,true,saved);
    return Object.fromEntries(['HCM','HCT','CMO'].map(field=>[field,rowValue(field,key,automatic)]));
  };
  window.vosExcel.prepareImports=summarize=>{
    let changed=false;
    for(const [key,b] of Object.entries(bases)){
      if(!b.imported||b.importStart)continue;
      const text=texts[key]||'';
      b.importStart=importStart(text,summarize(text),overrides[key]||{});
      changed=true;
    }
    if(changed)persist(basisKey,bases);
  };
  window.vosExcel.importBasis=equipment=>({equipment,rates:{...rates},imported:true});
  window.vosExcel.mphData=key=>bases[key]?.mph;
  window.vosExcel.saveMph=(key,mph)=>{
    if(key!==currentKey)return false;
    bases[key]={...basis(activeContext,key,true),mph};
    const ok=persist(basisKey,bases);
    if(!ok)accept(basisKey,read(basisKey));
    window.dispatchEvent(new Event('vos-rates-updated'));
    return ok;
  };
  // Grava TROCA/SAIU/ENTROU em outra hora ou terno (par da alteração registrada).
  window.vosExcel.saveMphFor=(context,key,mph)=>{
    const ctx={...context,equipment:equipmentFor(context,key)};
    bases[key]={...basis(ctx,key,true),mph};
    const ok=persist(basisKey,bases);
    if(!ok)accept(basisKey,read(basisKey));
    window.dispatchEvent(new Event('vos-rates-updated'));
    return ok;
  };
  window.vosExcel.nextHourKey=nextHourKey;
  window.vosExcel.isImported=key=>Boolean(bases[key]?.imported);
  window.vosExcel.copyFields=Object.fromEntries(groups.map(g=>[g.button.dataset.copyBlock,g.fields]));
  window.vosExcel.applyImport=(values,history,timelines)=>{
    accept(rowKey,values);accept(basisKey,history);accept(equipmentKey,timelines);
  };
})();
