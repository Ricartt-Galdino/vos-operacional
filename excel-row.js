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
  const defaults = {HCT_STS:4,HCT_MHC:7,CMO_STS:3,CMO_MHC:6,WCH:2,HSC:11,HLT:15,CBR:1,WCY:1,WCB:1,SFT:1,WTH:1,JDL:1,UNS:1,WR:1,OTH:1};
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
        <p id="rates-help">Informe os tempos em minutos ou deixe em branco para lançar manualmente.</p>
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
    for(const key of editableRates)rates[key]=form.elements[key].value===''?null:Number(form.elements[key].value);
    localStorage.setItem(ratesKey,JSON.stringify(rates));
    dialog.close();window.dispatchEvent(new Event('vos-rates-updated'));
  };
  const stoppageButton=document.getElementById('nav-stoppages');
  const stoppageKeys=rateGroups.find(group=>group.stoppages).keys;
  const stoppageDialog=document.createElement('dialog');
  stoppageDialog.id='stoppage-dialog';
  stoppageDialog.className='rates-dialog stoppage-dialog';
  stoppageDialog.setAttribute('aria-labelledby','stoppage-heading');
  stoppageDialog.setAttribute('aria-describedby','stoppage-help');
  stoppageDialog.innerHTML=`<form>
    <div class="rates-header">
      <div>
        <h2 id="stoppage-heading">Configurar paralisações</h2>
        <p id="stoppage-help">Defina quantos minutos cada ocorrência representa na linha para o Excel.</p>
      </div>
      <button class="rates-close" type="button" data-stoppage-close aria-label="Fechar configuração de paralisações">×</button>
    </div>
    <div class="rates-content"><section class="rates-stoppages"><h3>Minutos por ocorrência</h3><div class="rates-grid"></div></section></div>
    <footer class="rates-actions"><button type="button" data-stoppage-close>Cancelar</button><button class="primary" type="submit">Salvar paralisações</button></footer>
  </form>`;
  document.body.append(stoppageDialog);
  const stoppageForm=stoppageDialog.querySelector('form');
  const stoppageGrid=stoppageDialog.querySelector('.rates-grid');
  stoppageGrid.append(...stoppageKeys.map(rateField));
  stoppageButton.onclick=()=>{
    for(const key of stoppageKeys)stoppageForm.elements[key].value=rates[key]??'';
    stoppageDialog.showModal();
  };
  for(const closeButton of stoppageForm.querySelectorAll('[data-stoppage-close]'))closeButton.onclick=()=>stoppageDialog.close();
  stoppageForm.onsubmit=event=>{
    event.preventDefault();
    for(const key of stoppageKeys)rates[key]=stoppageForm.elements[key].value===''?null:Number(stoppageForm.elements[key].value);
    localStorage.setItem(ratesKey,JSON.stringify(rates));
    stoppageDialog.close();
    window.dispatchEvent(new Event('vos-rates-updated'));
  };
  const panel=document.createElement('section');
  panel.className='excel-panel';
  panel.innerHTML='<header><h3></h3><button type="button" title="Copiar linha para o Excel" aria-label="Copiar linha para o Excel">⧉</button></header><div class="excel-scroll"><div class="excel-cells"></div></div><div role="status"></div>';
  const cells=panel.querySelector('.excel-cells'), status=panel.querySelector('[role=status]');
  const inputs={};
  let currentKey;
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
      localStorage.setItem(rowKey,JSON.stringify(overrides));
      updatePhraseWarnings();
      window.dispatchEvent(new Event('vos-excel-edited'));
    };
    input.addEventListener('blur',()=>{
      if(!timeFields.has(field)||!input.value.trim())return;
      input.value=normalizeTime(input.value);
      const row=overrides[currentKey] ||= {};
      if(input.value)row[field]=input.value;else delete row[field];
      localStorage.setItem(rowKey,JSON.stringify(overrides));
      updatePhraseWarnings();
    });
    const description = document.createElement('small');
    description.className = 'excel-description';
    description.textContent = descriptions[field];
    label.append(description,input);cells.append(label);inputs[field]=input;
  }
  const copyRowButton=panel.querySelector('button');
  const copyDelaysButton=document.createElement('button');copyDelaysButton.type='button';
  const copyActions=document.createElement('div');copyActions.className='excel-copy-actions';
  copyRowButton.before(copyActions);copyActions.append(copyRowButton,copyDelaysButton);
  const groups=[
    {button:copyRowButton,fields:fields.slice(0,7),label:'⧉ LOAD–HLT · Alt+1',start:'LOAD',range:'K:Q',shortcut:'Alt+1'},
    {button:copyDelaysButton,fields:fields.slice(fields.indexOf('CMO')),label:'⧉ CMO–OTH · Alt+2',start:'CMO',range:'T:AE',shortcut:'Alt+2'}
  ];
  for(const group of groups){
    group.button.textContent=group.label;
    group.button.title=group.shortcut+' — copiar '+group.range+' e colar na célula '+group.start;
    group.button.setAttribute('aria-label',group.button.title);
    group.button.setAttribute('aria-keyshortcuts',group.shortcut);
    group.button.onclick=()=>copyBlock(group);
  }
  document.addEventListener('keydown',event=>{
    if(!event.altKey||event.ctrlKey||event.metaKey||event.shiftKey||event.repeat||event.isComposing||event.getModifierState?.('AltGraph'))return;
    const number=/^(?:Digit|Numpad)([12])$/.exec(event.code)?.[1]||event.key;
    if(!['1','2'].includes(number)||!panel.isConnected||panel.closest('[hidden]')||document.querySelector('dialog[open]'))return;
    event.preventDefault();
    void copyBlock(groups[Number(number)-1]);
  });
  async function copyBlock(group){
    for(const [field,input] of Object.entries(inputs)){
      if(!timeFields.has(field)||!input.value.trim())continue;
      input.value=normalizeTime(input.value);
    }
    for(const input of Object.values(inputs))if(!input.reportValidity())return;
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
      group.button.title=group.shortcut+' — copiar '+group.range+' e colar na célula '+group.start;
      group.button.setAttribute('aria-label',group.button.title);
    },2200);
  }
  function calculateValues(context,text,total){
    const heavy=[...text.matchAll(/^\s*HLT:\s*(?:Descarga excesso de|Carregamento de)\s+(\d+)/gim)].reduce((sum,m)=>sum+Number(m[1]),0);
    const values={GBM:total.gbm,HCM:total.opened+total.closed,HLL:heavy};
    for(const field of timeFields){
      const rate=field==='HCT'||field==='CMO'?rates[field+'_'+kind(context)]:rates[field];
      const qty=({HCT:values.HCM,CMO:total.moves,WCH:total.removed,HLT:heavy})[field]??total.codes[field];
      if(qty&&rate!=null){
        let minutes=qty*rate;
        if(field==='CMO'&&kind(context)==='STS'){
          minutes=(total.moves-total.casaria)*rate+total.casaria*rates.CMO_STS_CASARIA;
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
    const automatic=calculateValues(context,text,total);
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
    return {values,minutes,missingPhrases,missingTimes,invalid};
  }
  function render(context,key,hour,text,total,section){
    if(!context)return;
    if(currentKey!==key)panel.querySelectorAll('.excel-review-target').forEach(node=>node.classList.remove('excel-review-target'));
    currentKey=key;
    phraseCodes = new Set(Object.keys(total.codes));
    if(!panel.isConnected)section.querySelector('.occurrence-summary').before(panel);
    panel.querySelector('h3').textContent='Linha para Excel · '+context.name+' · '+(window.vosGangLabel?.(context.gang)||`${context.gang}° TERNO`)+' · '+hour;
    const values=calculateValues(context,text,total);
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
  window.vosExcel={render,hatchRate,clearTimes,restoreTimes,snapshot,descriptions,format,focusField,clearReviewFocus,currentRow:()=>Object.fromEntries([...counts,...timeFields].map(field=>[field,inputs[field].value||inputs[field].dataset.auto||'']))};
})();
