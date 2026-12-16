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
  let activeContext=null,activeText='',activeTotal=null;
  function persist(key,value){
    try{localStorage.setItem(key,JSON.stringify(value));return true;}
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
    basis({equipment:ship?.equipment?.[parts[1]-1]||''},key,true);
  }
  const kind = context => /^(STS|MHC)/i.exec(context?.equipment || '')?.[1].toUpperCase();
  const hatchRate = context => rates['HCT_'+kind(context)];
  const format = minutes => String(Math.floor(minutes/60)).padStart(2,'0')+':'+String(minutes%60).padStart(2,'0');
  function normalizeTime(value) {
    const text = String(value).trim();
    if (/^\d+$/.test(text)) return format(Number(text));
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
  panel.innerHTML='<header><h3></h3><button type="button" title="Copiar linha para o Excel" aria-label="Copiar linha para o Excel">⧉</button></header><div class="excel-scroll"><div class="excel-cells"></div></div><div role="status"></div>';
  const cells=panel.querySelector('.excel-cells'), status=panel.querySelector('[role=status]');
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
  panel.append(warning);
  function updatePhraseWarnings() {
    const missing = [];
    for (const [field,input] of Object.entries(inputs)) {
      const hasTime = timeMinutes(input.value || input.dataset.auto || '') > 0;
      const needsPhrase = timeFields.has(field) && hasTime && !phraseCodes.has(field);
      input.classList.toggle('needs-phrase',needsPhrase);
      input.title = needsPhrase ? 'Adicione uma frase de '+field+' no preenchimento desta hora' : descriptions[field];
      if(field==='GBM'&&input.readOnly)input.title='Quantidade de gearboxes movimentadas nas frases GBM desta hora';
      if(needsPhrase)missing.push(field);
    }
    warning.textContent = missing.length ? 'Tempo sem frase no preenchimento · '+missing.join(', ') : '';
  }
  for(const field of fields){
    if(field==='_'){cells.append(document.createElement('i'));continue;}
    const label=document.createElement('label');label.textContent=field;
    label.className=timeFields.has(field)?'excel-time':counts.has(field)?'excel-count':field==='GUT'?'excel-locked-cell':'';
    const input=document.createElement('input');
    input.setAttribute('aria-label',field+(counts.has(field)?' quantidade':' tempo em HH:MM'));
    input.pattern=counts.has(field)?'[0-9]+':'[0-9]+(?::[0-5][0-9])?';
    input.setCustomValidity('');
    if(field==='GUT'){input.disabled=true;input.className='excel-locked';input.title='Sem valor para esta operação';}
    if(counts.has(field))input.inputMode='numeric';
    input.oninput=()=>{
      if(input.readOnly)return;
      if(timeFields.has(field))input.value=input.value.replace(/[^0-9:]/g,'');
      status.textContent='';
      const row=overrides[currentKey] ||= {};
      if(input.value)row[field]=input.value;else delete row[field];
      basis(activeContext,currentKey,true);persist(rowKey,overrides);updateOrigins();
      updatePhraseWarnings();
      window.dispatchEvent(new Event('vos-excel-edited'));
    };
    input.addEventListener('blur',()=>{
      if(!timeFields.has(field)||!input.value.trim())return;
      input.value=normalizeTime(input.value);
      const row=overrides[currentKey] ||= {};
      if(input.value)row[field]=input.value;else delete row[field];
      persist(rowKey,overrides);updateOrigins();
      updatePhraseWarnings();
    });
    const description = document.createElement('small');
    description.className = 'excel-description';
    description.textContent = descriptions[field];
    const origin=document.createElement('small');origin.className='excel-origin';origins[field]=origin;
    const reset=document.createElement('button');reset.type='button';reset.className='excel-reset';reset.textContent='↺';reset.title='Voltar ao automático: '+field;reset.setAttribute('aria-label',reset.title);reset.hidden=true;resets[field]=reset;
    reset.onclick=()=>{delete (overrides[currentKey]||{})[field];persist(rowKey,overrides);render(activeContext,currentKey,'',activeText,activeTotal,panel.parentElement);window.dispatchEvent(new Event('vos-excel-edited'));};
    label.append(description,input,origin,reset);cells.append(label);inputs[field]=input;
  }
  function updateOrigins(){
    for(const [field,input] of Object.entries(inputs)){
      const manual=Object.hasOwn(overrides[currentKey]||{},field)&&!input.readOnly;
      origins[field].textContent=field==='GUT'?'Protegido':manual?'Manual':input.dataset.auto?'Automático':'';
      resets[field].hidden=!manual;
    }
  }
  const recalcNote=document.createElement('div');recalcNote.className='excel-recalculate';
  recalcNote.innerHTML='<span>Cálculo com as regras salvas nesta hora.</span><button type="button">Recalcular hora</button><span class="excel-recalculate-confirm" hidden>Usar os tempos e o equipamento atuais? Os ajustes manuais serão mantidos. <button type="button">Recalcular</button><button type="button">Cancelar</button></span>';
  panel.append(recalcNote);
  const recalcConfirm=recalcNote.querySelector('.excel-recalculate-confirm');
  recalcNote.querySelector('button').onclick=()=>{recalcConfirm.hidden=false;};
  recalcConfirm.querySelector('button').onclick=()=>{bases[currentKey]={rates:{...rates},equipment:activeContext?.equipment||''};persist(basisKey,bases);recalcConfirm.hidden=true;window.dispatchEvent(new Event('vos-rates-updated'));};
  recalcConfirm.querySelector('button:last-child').onclick=()=>{recalcConfirm.hidden=true;};
  const copyRowButton=panel.querySelector('button');
  const copyDelaysButton=document.createElement('button');copyDelaysButton.type='button';
  const copyActions=document.createElement('div');copyActions.className='excel-copy-actions';
  copyRowButton.before(copyActions);copyActions.append(copyRowButton,copyDelaysButton);
  const groups=[
    {button:copyRowButton,fields:fields.slice(0,7),label:'⧉ LOAD–HLT',start:'LOAD',range:'K:Q'},
    {button:copyDelaysButton,fields:fields.slice(fields.indexOf('CMO')),label:'⧉ CMO–OTH',start:'CMO',range:'T:AE'}
  ];
  for(const group of groups){
    group.button.textContent=group.label;
    group.button.title='Copiar '+group.range+' — cole na célula '+group.start;
    group.button.setAttribute('aria-label',group.button.title);
    group.button.onclick=()=>copyBlock(group);
  }
  async function copyBlock(group){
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
      if(!ok){status.textContent='Pressione Ctrl+C e cole na célula '+group.start+'.';temp.onblur=()=>temp.remove();return;}
      temp.remove();
    }
    status.textContent='Copiado. Cole na célula '+group.start+' do horário desejado.';
    clearTimeout(group.timer);
    group.button.textContent='✓ '+group.start;
    group.button.classList.add('copy-success');
    group.button.title='Copiado!';
    group.button.setAttribute('aria-label','Bloco copiado — cole em '+group.start);
    group.timer=setTimeout(()=>{
      group.button.textContent=group.label;
      group.button.classList.remove('copy-success');
      group.button.title='Copiar '+group.range+' — cole na célula '+group.start;
      group.button.setAttribute('aria-label',group.button.title);
    },2200);
  }
  function calculateValues(context,text,total,key){
    const saved=basis(context,key,Boolean(text.trim()||Object.keys(overrides[key]||{}).length));
    const usedRates=saved.rates,usedContext={...context,equipment:saved.equipment};
    const heavy=[...text.matchAll(/^\s*HLT:\s*(?:Descarga excesso de|Carregamento de)\s+(\d+)/gim)].reduce((sum,m)=>sum+Number(m[1]),0);
    const values={GBM:total.gbm,HCM:total.opened+total.closed,HLL:heavy};
    for(const field of timeFields){
      const rate=field==='HCT'||field==='CMO'?usedRates[field+'_'+kind(usedContext)]:usedRates[field];
      const qty=({HCT:values.HCM,CMO:total.moves,WCH:total.removed,HLT:heavy})[field]??total.codes[field];
      if(qty&&rate!=null){
        let minutes=qty*rate;
        if(field==='CMO'&&kind(usedContext)==='STS'){
          minutes=(total.moves-total.casaria)*rate+total.casaria*(usedRates.CMO_STS_CASARIA??rate);
        }
        values[field]=format(minutes);
      }
    }
    return values;
  }
  function rowValue(field,key,automatic){
    if(field==='GBM'&&automatic.GBM>0)return automatic.GBM;
    return overrides[key]?.[field]||automatic[field]||'';
  }
  function snapshot(context,key,text,total){
    const automatic=calculateValues(context,text,total,key);
    const values={};
    const minutes={};
    const missingPhrases=[];
    const missingTimes=[];
    const invalid=[];
    for(const field of [...counts,...timeFields]){
      const value=String(rowValue(field,key,automatic)).trim();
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
    const divergences=['HCM','HLL'].filter(field=>overrides[key]?.[field]!==undefined&&Number(overrides[key][field])!==Number(automatic[field]||0)&&Number(automatic[field]||0)>0);
    const totalMinutes=Object.values(minutes).reduce((sum,value)=>sum+value,0);
    const equipmentMismatch=Boolean(bases[key]?.equipment&&context?.equipment&&bases[key].equipment!==context.equipment);
    const hasData=Boolean(text.trim()||Object.keys(overrides[key]||{}).length);
    const issues=[];
    if(missingPhrases.length)issues.push('Falta frase: '+missingPhrases.join(', '));
    if(missingTimes.length)issues.push('Falta tempo: '+missingTimes.join(', '));
    if(invalid.length)issues.push('Valor inválido: '+invalid.join(', '));
    if(divergences.length)issues.push('Quantidade diferente das frases: '+divergences.join(', '));
    if(totalMinutes>60)issues.push('Tempos somam '+totalMinutes+' min nesta hora (limite de 60 min)');
    if(equipmentMismatch)issues.push('Equipamento alterado: confira o cálculo salvo');
    if(total.unknown)issues.push('Quantidade não reconhecida em HCT ou WCH');
    const state=!hasData?'empty':issues.length?'review':!Object.keys(values).length&&!Object.keys(minutes).length?'draft':'ready';
    return {values,minutes,missingPhrases,missingTimes,invalid,divergences,totalMinutes,equipmentMismatch,hasData,issues,state};
  }
  function render(context,key,hour,text,total,section){
    if(!context)return;
    if(currentKey!==key){clearFlashes();panel.querySelectorAll('.excel-review-target').forEach(node=>node.classList.remove('excel-review-target'));}
    currentKey=key;
    activeContext=context;activeText=text;activeTotal=total;
    phraseCodes = new Set(Object.keys(total.codes));
    if(!panel.isConnected)section.querySelector('.occurrence-summary').before(panel);
    if(hour)panel.querySelector('h3').textContent='Linha para Excel · '+context.name+' · '+(window.vosGangLabel?.(context.gang)||`${context.gang}° TERNO`)+' · '+hour;
    const values=calculateValues(context,text,total,key);
    for(const [field,input] of Object.entries(inputs)){
      input.dataset.auto=String(values[field]||'');
      input.placeholder=input.dataset.auto||'—';
      if(field==='GBM')input.readOnly=values.GBM>0;
      input.value=rowValue(field,key,values);
      if(timeFields.has(field))input.value=normalizeTime(input.value);
      if(field==='GUT'){input.value='';input.dataset.auto='';input.placeholder='';}
      input.setCustomValidity('');
    }
    status.textContent='';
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
    localStorage.setItem(rowKey,JSON.stringify(overrides));
    return previous;
  }
  function restoreTimes(key,previous) {
    Object.assign(overrides[key] ||= {},previous);
    localStorage.setItem(rowKey,JSON.stringify(overrides));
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
  window.vosExcel={render,hatchRate,clearTimes,restoreTimes,snapshot,descriptions,format,focusField,clearReviewFocus,flashFields,currentRow:()=>Object.fromEntries([...counts,...timeFields].map(field=>[field,inputs[field].value||inputs[field].dataset.auto||'']))};
})();
