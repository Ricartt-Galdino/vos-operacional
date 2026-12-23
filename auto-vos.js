(() => {
  'use strict';
  const gangLabel=gang=>window.vosGangLabel?.(gang)||`${Number(gang)||gang}° TERNO`;
  const host=document.getElementById('ships-view');
  const key='vos-auto-ships-v1';
  let state={count:1,ships:Array.from({length:3},()=>({name:'',gangs:1}))};
  try{const saved=JSON.parse(localStorage.getItem(key));if(saved&&[1,2,3].includes(saved.count)&&Array.isArray(saved.ships)&&saved.ships.length===3){state={count:saved.count,ships:saved.ships.map(s=>({vos:s?.vos,predicted:s?.predicted,imported:s?.imported===true,side:typeof s?.side==='string'?s.side:'',loa:typeof s?.loa==='string'?s.loa:'',berth:typeof s?.berth==='string'?s.berth:'',id:typeof s?.id==='string'?s.id:'',name:typeof s?.name==='string'?s.name.slice(0,100):'',gangs:[1,2,3,4,5].includes(s?.gangs)?s.gangs:1,equipment:Array.isArray(s?.equipment)?s.equipment.slice(0,5).map(v=>['STS01','STS02','MHC03','MHC05','MHC06'].includes(v)?v:'') : []}))};}}catch{}
  state.ships.forEach((ship,index)=>{ship.id=ship.id||('navio-'+index+'-'+(globalThis.crypto?.randomUUID?.()||Date.now().toString(36)));});
  const expandedShips=new Set();
  try{const saved=JSON.parse(localStorage.getItem('vos-expanded-ships-v1'));if(Array.isArray(saved))saved.forEach(id=>expandedShips.add(id));else if(state.ships[0]?.name.trim())expandedShips.add(state.ships[0].id);}catch{if(state.ships[0]?.name.trim())expandedShips.add(state.ships[0].id);}
  const confirmedNames=new Set(state.ships.filter(ship=>ship.name.trim()).map(ship=>ship.id));
  function saveExpansion(){try{localStorage.setItem('vos-expanded-ships-v1',JSON.stringify([...expandedShips]));}catch{}}
  function closeMenus(focus=false){
    for(const popup of host.querySelectorAll('.ship-menu-pop:not([hidden])')){popup.hidden=true;const trigger=popup.parentElement.querySelector('.ship-menu-trigger');trigger.setAttribute('aria-expanded','false');if(focus)trigger.focus();}
  }
  let fleetVersion=JSON.stringify(state);
  try{localStorage.setItem(key,fleetVersion);}catch{}
  host.innerHTML='<div class="fleet-title"><div><h1>Navios</h1><div class="subtitle">Escolha um horário ou importe os movimentos do N4.</div></div><div class="ship-source"><span></span><div id="ship-counts"></div></div></div><div class="fleet-toolbar"><button id="fleet-resume" hidden></button><span id="fleet-save" role="status"></span></div><datalist id="ship-suggestions"></datalist><div id="ship-cards"></div><div class="fleet-bottom"><div class="fleet-key"><span>Sem registro</span><span>Com dados</span><span>Revisar</span></div><a href="https://praticoszp21.com.br/movimentacao-de-navios/" target="_blank" rel="noopener">Praticagem JBS ↗</a></div>';
  const $=id=>document.getElementById(id);
  const scope=document.createElement('p');scope.id='fleet-scope';scope.className='fleet-scope';host.querySelector('.fleet-toolbar').before(scope);
  // Praticagem ZP21, consulta em 15/12/2026. Dados podem ser corrigidos no cartão.
  const vesselData={
    'CAPE ALTIUS':{berth:'04',side:'BB',loa:'185,96'},
    'XIN WEI HAI':{berth:'02',side:'BB',loa:'263,23'},
    'CMA CGM MISSISSIPPI':{berth:'02',side:'BB',loa:'299,90'},
    'COSTA DIADEMA':{berth:'04',side:'BE',loa:'305,70'},
    'JAZAN':{loa:'306,10'},'MAERSK PANGANI':{loa:'237,80'},
    'MARIA H':{loa:'299,90'},'MSC JAGUAR IX':{loa:'332,00'},
    'GSL NINGBO':{loa:'322,97'},'TENO':{berth:'01',side:'BE',loa:'299,96'},
    'MSC LICIA X':{loa:'299,95'},'ACASTOS':{loa:'185,97'}
  };
  function vesselDetails(ship,input,berthInput){
    const known=vesselData[ship.name.trim().toUpperCase()];
    if(known&&!ship.imported){
      ship.loa=ship.loa||known.loa||'';
    }
    const details=document.createElement('details');details.className='vessel-details';
    const summary=document.createElement('summary');summary.textContent='Dados do navio para Excel';
    const fields=document.createElement('div');fields.className='vessel-data-fields';
    const source=document.createElement('small');source.textContent='Confira o berço, o bordo e o comprimento antes de copiar.';
    if(ship.imported)source.textContent='Dados da operação importada. Confira o bordo e o comprimento.';
    const controls={};
    for(const [key,labelText] of [['side','Berthing Side · Bordo'],['loa','LOA · Comprimento (m)']]){
      const label=document.createElement('label');label.textContent=labelText;
      const control=document.createElement('input');control.value=ship[key]||'';
      control.maxLength=30;control.setAttribute('aria-label',labelText);
      control.oninput=()=>{ship[key]=control.value;save();};
      controls[key]=control;label.append(control);fields.append(label);
    }
    input.addEventListener('change',()=>{
      const name=input.value.trim().toUpperCase();
      const data=window.vosJbs?.find(name);
      ship.side=data?.side||'';ship.loa=data?.loa||vesselData[name]?.loa||'';
      ship.berth=data?.berth||'';berthInput.value=ship.berth;
      for(const key of ['side','loa'])controls[key].value=ship[key];
      save();
    });
    const copy=document.createElement('button');copy.type='button';copy.className='copy-vessel';
    copy.textContent='⧉ Copiar dados do navio';
    const status=document.createElement('small');status.setAttribute('role','status');
    copy.onclick=async()=>{
      const clean=value=>String(value||'').replace(/[\t\r\n]+/g,' ').trim();
      const berth=clean(ship.berth);
      const pier=/^(?:JBS\s*)?0*([1-4])$/i.exec(berth);
      const values=[ship.name,ship.vos?.line||'',ship.vos?.voyage||'',ship.vos?.service||'',pier?'JBS '+pier[1]:berth,ship.side,ship.loa].map(clean);
      if(!values[0]){input.focus();input.reportValidity();return;}
      const plainValues=[...values];
      // A fórmula retorna texto mesmo quando a célula de destino está formatada como data.
      if(/^\d+$/.test(values[4]))plainValues[4]='="'+values[4]+'"';
      if(/^\d+(?:[,.]\d+)?$/.test(values[6]))plainValues[6]='="'+values[6]+'"';
      const plain=plainValues.join('\n');
      const table=document.createElement('table');
      table.setAttribute('border','0');
      table.style.borderCollapse='collapse';
      values.forEach((value,index)=>{
        const row=table.insertRow();
        row.style.height='20px';
        const cell=row.insertCell();
        cell.textContent=value||'\u00a0';
        cell.style.cssText='mso-number-format:"\\@";';
        if(index===6&&/^\d+(?:[,.]\d+)?$/.test(value)){
          cell.setAttribute('x:num',value.replace(',','.'));
          cell.setAttribute('style','mso-number-format:"0.00";');
        }
      });
      const html='<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body>'+table.outerHTML+'</body></html>';
      let copied=false;
      try{
        if(navigator.clipboard?.write&&typeof ClipboardItem!=='undefined'){
          await navigator.clipboard.write([new ClipboardItem({'text/plain':new Blob([plain],{type:'text/plain'}),'text/html':new Blob([html],{type:'text/html'})})]);
        }else await navigator.clipboard.writeText(plain);
        copied=true;
      }catch{
        const temp=document.createElement('textarea');
        temp.value=plain;
        temp.style.cssText='position:fixed;left:-9999px;top:0';
        document.body.append(temp);temp.focus();temp.select();
        const listener=e=>{e.clipboardData?.setData('text/plain',plain);e.clipboardData?.setData('text/html',html);e.preventDefault();};
        document.addEventListener('copy',listener);
        try{copied=document.execCommand('copy');}catch{}
        document.removeEventListener('copy',listener);temp.remove();
      }
      status.textContent=copied?'Copiado. Cole na célula ao lado de Vessel Name.':'Não foi possível copiar. Tente novamente.';
    };
    status.className='ship-copy-status';details.append(summary,fields,source);
    return {details,copy,status};
  }
  const addShip=document.createElement('button');
  addShip.id='ship-add';addShip.type='button';addShip.className='primary';
  addShip.textContent='+ Adicionar navio';
  $('ship-counts').replaceChildren(addShip);
  function updateAddButton(){addShip.disabled=state.count>=3;addShip.title=addShip.disabled?'Limite de 3 navios em operação':'Adicionar navio';}
  function syncFleet(raw){
    if(!raw||raw===fleetVersion)return;
    const latest=JSON.parse(raw);
    if(!Array.isArray(latest.ships)||latest.ships.length!==3)return;
    fleetVersion=raw;state=latest;
    for(const ship of state.ships)if(ship.name.trim())confirmedNames.add(ship.id);
    if(dialog.open)dialog.close();
    renderCards();updateAddButton();
    window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
    const ctx=window.getGangPhraseContext();
    if(ctx){
      const ship=state.ships.slice(0,state.count).find(s=>s.id===ctx.id);
      if(!ship)window.dispatchEvent(new CustomEvent('vos-ship-removed',{detail:{id:ctx.id}}));
      else if(!document.querySelector('.phrase-panel').hidden)window.setGangPhraseContext({...ctx,name:ship.name,equipment:ship.equipment?.[ctx.gang-1]||''});
    }
    $('fleet-save').textContent='Navios atualizados em outra aba. Confira os dados.';
  }
  window.addEventListener('storage',event=>{if(event.key===key)syncFleet(localStorage.getItem(key));});
  function save(){
    try{
      const current=localStorage.getItem(key);
      if(current&&current!==fleetVersion)return syncFleet(current);
      const next=JSON.stringify(state);
      localStorage.setItem(key,next);fleetVersion=next;
      $('fleet-save').textContent='Salvo neste navegador';
    }catch{$('fleet-save').textContent='Não foi possível salvar neste navegador.';}
    window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
  }
  const dialog=document.createElement('dialog');dialog.id='gang-dialog';dialog.setAttribute('aria-labelledby','gang-title');
  dialog.innerHTML='<div class="gang-heading"><div><p>CONFIGURAR OPERAÇÃO</p><h2 id="gang-title"></h2></div><button id="gang-close" aria-label="Fechar seleção de ternos">✕</button></div><fieldset><legend>Quantos ternos vão trabalhar neste navio?</legend><div id="gang-counts"></div></fieldset><div id="gang-preview"></div><div class="gang-actions"><button id="gang-cancel">Cancelar</button><button id="gang-confirm" class="primary">Confirmar ternos</button></div>';
  document.body.append(dialog);let activeShip=0,draftCount=1,opener;
  function renderGangChoices(){
    $('gang-counts').replaceChildren();for(let n=1;n<=5;n++){const button=document.createElement('button');button.type='button';button.textContent=String(n);button.setAttribute('aria-label',n+' '+(n===1?'terno':'ternos'));button.setAttribute('aria-pressed',String(n===draftCount));button.addEventListener('click',()=>{draftCount=n;renderGangChoices();$('gang-counts').children[n-1].focus();});$('gang-counts').append(button);}
    const closing=draftCount<state.ships[activeShip].gangs;
    $('gang-confirm').textContent=closing?'Encerrar e manter histórico':'Confirmar ternos';
    $('gang-preview').replaceChildren();
    if(closing){
      const note=document.createElement('small');
      note.textContent='Fechar '+Array.from({length:state.ships[activeShip].gangs-draftCount},(_,i)=>gangLabel(draftCount+i+1)).join(', ')+'? Os registros ficam salvos e reaparecem quando você reabrir os ternos.';
      $('gang-preview').append(note);return;
    }for(let n=1;n<=draftCount;n++){const badge=document.createElement('span');badge.textContent=gangLabel(n);$('gang-preview').append(badge);}
  }
  function openShip(index){const input=$('ship-name-'+index);if(!state.ships[index].name.trim()){input.setCustomValidity('Digite o nome do navio antes de escolher os ternos.');input.reportValidity();input.focus();return;}activeShip=index;draftCount=state.ships[index].gangs;opener=document.activeElement;$('gang-title').textContent=state.ships[index].name;renderGangChoices();dialog.showModal();}
  function close(){dialog.close();opener?.focus();}
  $('gang-close').addEventListener('click',close);$('gang-cancel').addEventListener('click',close);
  const configure=document.createElement('button');
  configure.type='button';configure.className='av-quiet';configure.textContent='Ajustar ternos';
  $('terno-selector').after(configure);
  window.adjustVosGangs=id=>{
    const i=state.ships.findIndex(s=>s.id===id);
    if(i>=0)openShip(i);
  };
  configure.onclick=()=>window.adjustVosGangs(window.getGangPhraseContext()?.id);
  $('gang-confirm').addEventListener('click',()=>{
    const ship=state.ships[activeShip];
    ship.gangs=draftCount;save();dialog.close();renderCards();
    const ctx=window.getGangPhraseContext();
    if(ctx?.id===ship.id){
      const gang=Math.min(ctx.gang,ship.gangs);
      window.setGangPhraseContext({...ctx,gang,equipment:ship.equipment?.[gang-1]||''});
      configure.focus();
    }
  });
  function refreshGangCards(){
    const context=window.getGangPhraseContext?.();
    const schedule=window.getVosSchedule?.();if(schedule)scope.textContent='Escala em exibição: '+schedule.date.split('-').reverse().join('/')+' · '+String(schedule.shift).padStart(2,'0')+'–'+String((schedule.shift+6)%24).padStart(2,'0');
    for(const card of host.querySelectorAll('.ship-card')){
      card.classList.toggle('ship-current',card.dataset.ship===context?.id);
      let registered=0,review=0;
      for(const row of card.querySelectorAll('.gang-row')){
        const gang=Number(row.dataset.number);
        const active=context?.id===card.dataset.ship&&context.gang===gang;
        row.classList.toggle('selected-terno',active);
        let heading=row.querySelector('.terno-heading');
        if(!heading){
          heading=document.createElement('strong');heading.className='terno-heading';
          row.prepend(heading);
          const equipmentLabel=document.createElement('label');equipmentLabel.className='terno-equipment';
          equipmentLabel.textContent='Equipamento';equipmentLabel.append(row.querySelector('select'));row.append(equipmentLabel);
          row.querySelector('select').addEventListener('change',event=>{
            const ship=state.ships.find(ship=>ship.id===card.dataset.ship);
            const context={id:ship.id,gang,equipment:ship.equipment?.[gang-1]||''};
            if(!window.setGangHourEquipment(context,event.target.value)){event.stopImmediatePropagation();refreshGangCards();}
          },true);
          const progress=document.createElement('div');progress.className='terno-progress';row.append(progress);
          const caption=document.createElement('small');caption.className='terno-progress-caption';row.append(caption);
        }
        heading.textContent=gangLabel(gang)+(active?' · Atual':'');
        const fill=row.querySelector('button[data-gang]');if(fill)fill.querySelector('small').textContent=active?'Retomar':'Preencher';
        const hours=window.getGangHourStates?.(card.dataset.ship,gang)||[];
        if(schedule&&hours[schedule.hour])row.querySelector('select').value=hours[schedule.hour].equipment||'';
        if(schedule)row.querySelector('select').title='Equipamento a partir de '+hours[schedule.hour]?.label+'; segue até nova troca.';
        const progress=row.querySelector('.terno-progress');progress.replaceChildren();
        hours.forEach(hour=>{const segment=document.createElement('button');segment.type='button';segment.dataset.state=hour.state;segment.textContent=hour.label;segment.classList.toggle('filled',hour.hasData);segment.title=hour.label+' · '+hour.statusLabel;segment.setAttribute('aria-label',gangLabel(gang)+' · '+segment.title);segment.onclick=()=>{let fleet;try{fleet=JSON.parse(localStorage.getItem(key));}catch{}const ship=fleet?.ships?.find(ship=>ship.id===card.dataset.ship);if(ship?.name.trim())window.openGangAtHour({id:ship.id,name:ship.name,gang,equipment:ship.equipment?.[gang-1]||''},hour.index);};progress.append(segment);});
        const pending=hours.filter(hour=>hour.state==='review').length;
        for(const hour of hours){
          const part=progress.children[hour.index];
          if(active&&schedule?.hour===hour.index)part.dataset.active='true';
          if(hour.hasData){
            const value=document.createElement('small');
            const {LOAD,DISCH}=hour.values;
            value.textContent=hour.state==='review'?'Revisar':LOAD!=null||DISCH!=null?((LOAD||0)+(DISCH||0))+' mov.':'Registro';
            part.append(value);
            part.title+=' · '+value.textContent;
            part.setAttribute('aria-label',gangLabel(gang)+' · '+part.title);
          }
        }
        registered+=hours.filter(hour=>hour.hasData).length;review+=pending;
        row.querySelector('.terno-progress-caption').textContent=hours.filter(hour=>hour.hasData).length+' de 6 horas com registros'+(pending?' · '+pending+' para revisar':'');
      }
      const progress=card.querySelector('.ship-progress');if(progress){progress.textContent=registered+'/'+(card.querySelectorAll('.gang-row').length*6)+' h';progress.title=registered+' horas com registros'+(review?' · '+review+' para revisar':'');progress.classList.toggle('has-records',registered>0);}
    }
  }
  $('nav-ships').addEventListener('click',refreshGangCards);
  window.addEventListener('vos-context',refreshGangCards);
  window.addEventListener('vos-progress-updated',refreshGangCards);
  window.addEventListener('vos-equipment-updated',refreshGangCards);
  function renderCards(){
    $('ship-cards').replaceChildren();
    for(let i=0;i<state.count;i++){
      const ship=state.ships[i],card=document.createElement('article');card.className='ship-card';card.dataset.ship=ship.id;
      const label=document.createElement('label');label.htmlFor='ship-name-'+i;label.textContent='NAVIO 0'+(i+1);
      const input=document.createElement('input');input.id=label.htmlFor;input.type='text';input.maxLength=100;input.placeholder='Digite ou escolha o navio';input.value=ship.name;input.autocomplete='off';input.setAttribute('list','ship-suggestions');input.required=true;
      input.className='ship-name-input';
      const summary=document.createElement('div');summary.className='ship-gangs';summary.innerHTML='<span>Terno</span><span>Equipamento</span><span>Registros por hora</span><span>VOS</span>';
      const tags=document.createElement('div');tags.className='ship-gang-tags';for(let n=1;n<=ship.gangs;n++){const tag=document.createElement('div');tag.className='gang-row';tag.dataset.number=n;const button=document.createElement('button');button.type='button';button.innerHTML='<span>'+gangLabel(n)+'</span><small>Preencher →</small>';button.setAttribute('aria-label','Preencher '+(ship.name||'Navio '+(i+1))+' · '+gangLabel(n));button.dataset.gang=n;button.addEventListener('click',()=>{if(!ship.name.trim()){input.reportValidity();input.focus();return;}window.openGangPhrases({id:ship.id,name:ship.name.trim(),gang:n,equipment:ship.equipment?.[n-1]||''});});const select=document.createElement('select');select.className='equipment-select';select.setAttribute('aria-label','Equipamento do '+gangLabel(n));for(const equipment of ['','STS01','STS02','MHC03','MHC05','MHC06']){const option=document.createElement('option');option.value=equipment;option.textContent=equipment||'Equipamento';select.append(option);}select.value=ship.equipment?.[n-1]||'';select.addEventListener('change',()=>{ship.equipment ||= [];ship.equipment[n-1]=select.value;save();});tag.append(button,select);tags.append(tag);}
      const button=document.createElement('button');button.id='ship-open-'+i;button.className='configure-ship';button.textContent='⚙ Ajustar quantidade de ternos';button.addEventListener('click',()=>openShip(i));
      input.addEventListener('input',()=>{input.setCustomValidity('');ship.name=input.value;tags.querySelectorAll('button[data-gang]').forEach(b=>b.setAttribute('aria-label','Preencher '+ship.name+' · '+gangLabel(b.dataset.gang)));save();});
      const head=document.createElement('div');head.className='ship-head';
      const remove=document.createElement('button');
      remove.type='button';remove.className='ship-remove';remove.textContent='Excluir';
      remove.setAttribute('aria-label','Excluir '+(ship.name||'navio '+(i+1)));
      const confirmation=document.createElement('div');
      confirmation.className='ship-remove-confirm';confirmation.hidden=true;
      const question=document.createElement('span');
      const cancel=document.createElement('button');cancel.type='button';cancel.textContent='Cancelar';
      const confirm=document.createElement('button');confirm.type='button';confirm.textContent='Sim, excluir';
      confirmation.append(question,cancel,confirm);
      remove.onclick=()=>{
        closeMenus();
        question.textContent='Excluir '+(ship.name.trim()||'este navio')+' da operação?';
        confirmation.hidden=false;cancel.focus();
      };
      cancel.onclick=()=>{confirmation.hidden=true;remove.focus();};
      confirm.onclick=()=>{
        expandedShips.delete(ship.id);confirmedNames.delete(ship.id);saveExpansion();
        state.ships.splice(i,1);
        state.ships.push({id:crypto.randomUUID(),name:'',gangs:1,equipment:[],berth:''});
        state.count=Math.max(1,state.count-1);
        save();renderCards();
        window.dispatchEvent(new CustomEvent('vos-ship-removed',{detail:{id:ship.id}}));
        addShip.focus();
      };
      const berth=document.createElement('input');
      berth.id='berth-'+i;
      berth.inputMode='numeric';
      berth.maxLength=3;
      berth.placeholder='—';
      berth.value=ship.berth||'';
      berth.setAttribute('aria-label','Berço do navio '+(i+1));
      const field=document.createElement('div');
      field.className='berth-field';
      const caption=document.createElement('label');
      caption.htmlFor=berth.id;
      caption.textContent='Berço';
      field.append(caption,berth);
      berth.addEventListener('input',()=>{
        berth.value=berth.value.replace(/\D/g,'');
        ship.berth=berth.value?berth.value.padStart(2,'0'):'';
        save();
      });
      berth.addEventListener('blur',()=>{berth.value=ship.berth||'';});
      const vessel=vesselDetails(ship,input,berth);
      const body=document.createElement('div');body.id='ship-body-'+ship.id;body.className='ship-body';body.append(vessel.details,summary,tags);
      const plan=document.createElement('div');plan.dataset.cpd=ship.id;
      const options=document.createElement('details');options.className='fleet-plan';
      const planLabel=document.createElement('summary');planLabel.textContent='Planejamento · CPD e Crane Work List';
      options.append(planLabel,plan);
      const actions=document.createElement('div');actions.className='fleet-actions';
      const auto=document.createElement('button');auto.type='button';auto.className='fleet-auto';
      auto.textContent='Importar MoveEvent';auto.onclick=()=>window.vosAutomatic.open(ship.id,true);
      actions.append(options,auto);body.append(actions);
      window.vosPlan?.mount(plan);
      const hint=document.createElement('small');hint.className='ship-draft-hint';hint.textContent='Digite o nome ou escolha uma sugestão da JBS.';
      const enter=document.createElement('button');enter.className='ship-enter';enter.textContent='Preencher →';
      enter.onclick=()=>{
        if(!input.value.trim()){input.reportValidity();return;}
        if(!confirmedNames.has(ship.id))input.dispatchEvent(new Event('change'));
        const ctx=window.getGangPhraseContext();
        const gang=ctx?.id===ship.id&&ctx.gang<=ship.gangs?ctx.gang:1;
        window.openGangPhrases({id:ship.id,name:ship.name.trim(),gang,equipment:ship.equipment?.[gang-1]||''});
      };
      const progress=document.createElement('span');progress.className='ship-progress';
      const toggle=document.createElement('button');toggle.type='button';toggle.className='ship-toggle';toggle.setAttribute('aria-controls',body.id);
      const menu=document.createElement('div');menu.className='ship-actions';
      const trigger=document.createElement('button');trigger.type='button';trigger.className='ship-menu-trigger';trigger.textContent='⋯';trigger.setAttribute('aria-label','Mais ações do navio');trigger.setAttribute('aria-haspopup','menu');trigger.setAttribute('aria-expanded','false');
      const popup=document.createElement('div');popup.className='ship-menu-pop';popup.hidden=true;popup.id='ship-menu-'+ship.id;popup.setAttribute('role','menu');trigger.setAttribute('aria-controls',popup.id);
      const excel=document.createElement('button');excel.type='button';excel.textContent='Dados do navio para Excel';
      vessel.copy.textContent='Copiar dados do navio';remove.textContent='Excluir navio';
      for(const item of [vessel.copy,excel,remove])item.setAttribute('role','menuitem');
      popup.append(vessel.copy,excel,remove);menu.append(trigger,popup);
      const planning=document.createElement('button');planning.textContent='Planejamento';planning.setAttribute('role','menuitem');
      planning.onclick=()=>{closeMenus();setExpanded(true);options.open=true;};
      popup.insertBefore(planning,remove);
      const draftCancel=document.createElement('button');draftCancel.type='button';draftCancel.className='ship-draft-cancel';draftCancel.textContent='×';draftCancel.setAttribute('aria-label','Cancelar novo navio');draftCancel.onclick=()=>remove.click();
      function updateCard(){
        const ready=Boolean(ship.name.trim()&&confirmedNames.has(ship.id));const expanded=ready&&expandedShips.has(ship.id);
        card.classList.toggle('is-draft',!ready);card.classList.toggle('is-collapsed',ready&&!expanded);body.hidden=!expanded;hint.hidden=ready;
        for(const element of [field,button,progress,toggle,menu])element.hidden=!ready;draftCancel.hidden=ready;
        toggle.textContent=expanded?'▴':'▾';toggle.setAttribute('aria-expanded',String(expanded));toggle.setAttribute('aria-label',(expanded?'Recolher ':'Expandir ')+ship.name);
      }
      const setExpanded=open=>{if(open)expandedShips.add(ship.id);else expandedShips.delete(ship.id);saveExpansion();updateCard();};
      toggle.onclick=()=>setExpanded(!expandedShips.has(ship.id));
      head.addEventListener('click',event=>{if(!event.target.closest('input,select,button,label,.ship-actions')&&confirmedNames.has(ship.id))setExpanded(!expandedShips.has(ship.id));});
      trigger.onclick=()=>{const opening=popup.hidden;closeMenus();popup.hidden=!opening;trigger.setAttribute('aria-expanded',String(opening));if(opening)popup.querySelector('button').focus();};
      const originalCopy=vessel.copy.onclick;vessel.copy.onclick=async()=>{closeMenus();await originalCopy();if(trigger.isConnected)trigger.focus();};
      excel.onclick=()=>{closeMenus();setExpanded(true);vessel.details.open=true;vessel.details.querySelector('input')?.focus();};
      input.addEventListener('change',()=>{if(ship.name.trim()){confirmedNames.add(ship.id);setExpanded(true);}else{confirmedNames.delete(ship.id);updateCard();}refreshGangCards();});
      input.addEventListener('keydown',event=>{if(event.key==='Enter'){event.preventDefault();input.blur();enter.click();}});
      button.textContent=ship.gangs+(ship.gangs===1?' terno':' ternos');button.title='Ajustar quantidade de ternos';
      vessel.details.querySelector('.vessel-data-fields').prepend(field);
      head.append(label,input,button,progress,enter,toggle,menu,draftCancel);card.append(head,hint,body,confirmation,vessel.status);updateCard();$('ship-cards').append(card);
    }
    refreshGangCards();
  }
  addShip.onclick=()=>{
    if(state.count>=3)return;
    expandedShips.clear();saveExpansion();
    state.count++;save();renderCards();
    $('ship-name-'+(state.count-1)).focus();
  };
  document.addEventListener('click',event=>{if(!event.target.closest?.('.ship-actions'))closeMenus();});
  document.addEventListener('keydown',event=>{
    const menu=event.target.closest?.('.ship-menu-pop');
    if(event.key==='Escape'){closeMenus(true);return;}
    if(!menu||!['ArrowDown','ArrowUp','Home','End'].includes(event.key))return;
    event.preventDefault();const items=[...menu.querySelectorAll('button')],index=items.indexOf(document.activeElement);
    const next=event.key==='Home'?0:event.key==='End'?items.length-1:(index+(event.key==='ArrowDown'?1:-1)+items.length)%items.length;items[next].focus();
  });
  window.addEventListener('vos-fleet-updated',updateAddButton);
  window.addEventListener('vos-context',event=>{for(const card of document.querySelectorAll('.ship-card')){card.classList.toggle('ship-current',card.dataset.ship===event.detail.id);for(const b of card.querySelectorAll('[data-gang]'))b.classList.toggle('gang-current',card.dataset.ship===event.detail.id&&Number(b.dataset.gang)===event.detail.gang);}});
  const suggestedShips=['CAPE ALTIUS','XIN WEI HAI','CMA CGM MISSISSIPPI','LOG-IN EVOLUTION','COSTA DIADEMA','JAZAN','LOG-IN RESILIENTE','MARIA H','MAERSK PANGANI','MSC JAGUAR IX','GSL NINGBO','TENO','MSC LICIA X','ACASTOS','LOG-IN EXPERIENCE','NC BREDA','LOG-IN JACARANDA'];
  const suggestionList=document.getElementById('ship-suggestions');suggestedShips.forEach(name=>{const option=document.createElement('option');option.value=name;suggestionList.append(option);});
  window.updateVosShip=(id,patch)=>{
    const ship=state.ships.find(s=>s.id===id);
    if(!ship)return false;
    const before={...ship};
    Object.assign(ship,patch);
    save();
    if(fleetVersion!==JSON.stringify(state)||!state.ships.includes(ship)){
      Object.assign(ship,before);return false;
    }
    if(patch.gangs||patch.name||patch.berth!==undefined)renderCards();
    return true;
  };
  window.applyImportedFleet=(fleet,id)=>{
    state=fleet;fleetVersion=JSON.stringify(fleet);
    confirmedNames.add(id);expandedShips.clear();expandedShips.add(id);saveExpansion();
    renderCards();
    window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
  };
  renderCards();
  refreshGangCards();
  updateAddButton();
  window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
})();

