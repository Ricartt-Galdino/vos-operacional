(() => {
  'use strict';
  const gangLabel=gang=>window.vosGangLabel?.(gang)||`${Number(gang)||gang}° TERNO`;
  const host=document.getElementById('ships-view');
  const key='vos-auto-ships-v1';
  let state={count:1,ships:Array.from({length:3},()=>({name:'',gangs:1}))};
  try{const saved=JSON.parse(localStorage.getItem(key));if(saved&&[1,2,3].includes(saved.count)&&Array.isArray(saved.ships)&&saved.ships.length===3){state={count:saved.count,ships:saved.ships.map(s=>({side:typeof s?.side==='string'?s.side:'',loa:typeof s?.loa==='string'?s.loa:'',berth:typeof s?.berth==='string'?s.berth:'',id:typeof s?.id==='string'?s.id:'',name:typeof s?.name==='string'?s.name.slice(0,100):'',gangs:[1,2,3,4,5].includes(s?.gangs)?s.gangs:1,equipment:Array.isArray(s?.equipment)?s.equipment.slice(0,5).map(v=>['STS01','STS02','MHC03','MHC05','MHC06'].includes(v)?v:'') : []}))};}}catch{}
  state.ships.forEach((ship,index)=>{ship.id=ship.id||('navio-'+index+'-'+(globalThis.crypto?.randomUUID?.()||Date.now().toString(36)));});
  try{localStorage.setItem(key,JSON.stringify(state));}catch{}
  host.innerHTML='<p>OPERAÇÃO PORTUÁRIA</p><h1>Navios</h1><div class="subtitle">Selecione um terno para registrar ocorrências.</div><div class="fleet-toolbar"><fieldset><legend>Navios em operação</legend><div id="ship-counts"></div></fieldset><span id="fleet-save" role="status"></span></div><datalist id="ship-suggestions"></datalist><div class="ship-source"><span>Berço JBS</span><a href="https://praticoszp21.com.br/movimentacao-de-navios/" target="_blank" rel="noopener">Ver movimentação atual ↗</a></div><div id="ship-cards"></div>';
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
    if(known){
      ship.side=ship.side||known.side||'';
      ship.loa=ship.loa||known.loa||'';
      if(!ship.berth&&known.berth){ship.berth=known.berth;berthInput.value=known.berth;}
    }
    const details=document.createElement('details');details.className='vessel-details';
    const summary=document.createElement('summary');summary.textContent='Dados do navio para Excel';
    const fields=document.createElement('div');fields.className='vessel-data-fields';
    const source=document.createElement('small');source.textContent='Referência Praticagem · 15/12/2026. Confira os dados da operação.';
    const controls={};
    for(const [key,labelText] of [['side','Berthing Side · Bordo'],['loa','LOA · Comprimento (m)']]){
      const label=document.createElement('label');label.textContent=labelText;
      const control=document.createElement('input');control.value=ship[key]||'';
      control.maxLength=30;control.setAttribute('aria-label',labelText);
      control.oninput=()=>{ship[key]=control.value;save();};
      controls[key]=control;label.append(control);fields.append(label);
    }
    input.addEventListener('change',()=>{
      const data=vesselData[input.value.trim().toUpperCase()];
      ship.side=data?.side||'';ship.loa=data?.loa||'';
      if(data?.berth){ship.berth=data.berth;berthInput.value=data.berth;}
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
      const values=[ship.name,'','','',pier?'JBS '+pier[1]:berth,ship.side,ship.loa].map(clean);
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
    details.append(summary,fields,source,status);
    return {details,copy};
  }
  const addShip=document.createElement('button');
  addShip.id='ship-add';addShip.type='button';addShip.className='primary';
  addShip.textContent='+ Adicionar navio';
  $('ship-counts').replaceChildren(addShip);
  function updateAddButton(){addShip.disabled=state.count>=3;addShip.title=addShip.disabled?'Limite de 3 navios em operação':'Adicionar navio';}
  function save(){window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));try{localStorage.setItem(key,JSON.stringify(state));$('fleet-save').textContent='Salvo neste navegador';}catch{$('fleet-save').textContent='Não foi possível salvar neste navegador.';}}
  const dialog=document.createElement('dialog');dialog.id='gang-dialog';dialog.setAttribute('aria-labelledby','gang-title');
  dialog.innerHTML='<div class="gang-heading"><div><p>CONFIGURAR OPERAÇÃO</p><h2 id="gang-title"></h2></div><button id="gang-close" aria-label="Fechar seleção de ternos">✕</button></div><fieldset><legend>Quantos ternos vão trabalhar neste navio?</legend><div id="gang-counts"></div></fieldset><div id="gang-preview"></div><div class="gang-actions"><button id="gang-cancel">Cancelar</button><button id="gang-confirm" class="primary">Confirmar ternos</button></div>';
  document.body.append(dialog);let activeShip=0,draftCount=1,opener;
  function renderGangChoices(){
    $('gang-counts').replaceChildren();for(let n=1;n<=5;n++){const button=document.createElement('button');button.type='button';button.textContent=String(n);button.setAttribute('aria-label',n+' '+(n===1?'terno':'ternos'));button.setAttribute('aria-pressed',String(n===draftCount));button.addEventListener('click',()=>{draftCount=n;renderGangChoices();$('gang-counts').children[n-1].focus();});$('gang-counts').append(button);}
    $('gang-preview').replaceChildren();for(let n=1;n<=draftCount;n++){const badge=document.createElement('span');badge.textContent=gangLabel(n);$('gang-preview').append(badge);}
  }
  function openShip(index){const input=$('ship-name-'+index);if(!state.ships[index].name.trim()){input.setCustomValidity('Digite o nome do navio antes de escolher os ternos.');input.reportValidity();input.focus();return;}activeShip=index;draftCount=state.ships[index].gangs;opener=document.activeElement;$('gang-title').textContent=state.ships[index].name;renderGangChoices();dialog.showModal();}
  function close(){dialog.close();opener?.focus();}
  $('gang-close').addEventListener('click',close);$('gang-cancel').addEventListener('click',close);
  $('gang-confirm').addEventListener('click',()=>{state.ships[activeShip].gangs=draftCount;save();dialog.close();renderCards();$('ship-open-'+activeShip).focus();});
  function refreshGangCards(){
    const context=window.getGangPhraseContext?.();
    const schedule=window.getVosSchedule?.();if(schedule)scope.textContent='Escala em exibição: '+schedule.date.split('-').reverse().join('/')+' · '+String(schedule.shift).padStart(2,'0')+'–'+String((schedule.shift+6)%24).padStart(2,'0');
    for(const card of host.querySelectorAll('.ship-card')){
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
          const progress=document.createElement('div');progress.className='terno-progress';row.append(progress);
          const caption=document.createElement('small');caption.className='terno-progress-caption';row.append(caption);
        }
        heading.textContent=gangLabel(gang)+(active?' · Atual':'');
        const hours=window.getGangHourStates?.(card.dataset.ship,gang)||[];
        const progress=row.querySelector('.terno-progress');progress.replaceChildren();
        hours.forEach(hour=>{const segment=document.createElement('button');segment.type='button';segment.dataset.state=hour.state;segment.textContent=hour.label;segment.classList.toggle('filled',hour.hasData);segment.title=hour.label+' · '+hour.statusLabel;segment.setAttribute('aria-label',gangLabel(gang)+' · '+segment.title);segment.onclick=()=>{let fleet;try{fleet=JSON.parse(localStorage.getItem(key));}catch{}const ship=fleet?.ships?.find(ship=>ship.id===card.dataset.ship);if(ship?.name.trim())window.openGangAtHour({id:ship.id,name:ship.name,gang,equipment:ship.equipment?.[gang-1]||''},hour.index);};progress.append(segment);});
        const pending=hours.filter(hour=>hour.state==='review').length;
        row.querySelector('.terno-progress-caption').textContent=hours.filter(hour=>hour.hasData).length+' de 6 horas com registros'+(pending?' · '+pending+' para revisar':'');
      }
    }
  }
  $('nav-ships').addEventListener('click',refreshGangCards);
  window.addEventListener('vos-context',refreshGangCards);
  window.addEventListener('vos-progress-updated',refreshGangCards);
  function renderCards(){
    $('ship-cards').replaceChildren();
    queueMicrotask(refreshGangCards);
    for(let i=0;i<state.count;i++){
      const ship=state.ships[i],card=document.createElement('article');card.className='ship-card';card.dataset.ship=ship.id;
      const label=document.createElement('label');label.htmlFor='ship-name-'+i;label.textContent='NAVIO 0'+(i+1);
      const input=document.createElement('input');input.id=label.htmlFor;input.type='text';input.maxLength=100;input.placeholder='Digite ou escolha o navio';input.value=ship.name;input.autocomplete='off';input.setAttribute('list','ship-suggestions');input.required=true;
      const summary=document.createElement('div');summary.className='ship-gangs';summary.innerHTML='<span>Terno</span><span>Equipamento</span>'; 
      const tags=document.createElement('div');tags.className='ship-gang-tags';for(let n=1;n<=ship.gangs;n++){const tag=document.createElement('div');tag.className='gang-row';tag.dataset.number=n;const button=document.createElement('button');button.type='button';button.innerHTML='<span>'+gangLabel(n)+'</span><small>Preencher →</small>';button.setAttribute('aria-label','Preencher '+(ship.name||'Navio '+(i+1))+' · '+gangLabel(n));button.dataset.gang=n;button.addEventListener('click',()=>{if(!ship.name.trim()){input.reportValidity();input.focus();return;}window.openGangPhrases({id:ship.id,name:ship.name.trim(),gang:n,equipment:ship.equipment?.[n-1]||''});});const select=document.createElement('select');select.className='equipment-select';select.setAttribute('aria-label','Equipamento do '+gangLabel(n));for(const equipment of ['','STS01','STS02','MHC03','MHC05','MHC06']){const option=document.createElement('option');option.value=equipment;option.textContent=equipment||'Equipamento';select.append(option);}select.value=ship.equipment?.[n-1]||'';select.addEventListener('change',()=>{ship.equipment ||= [];ship.equipment[n-1]=select.value;save();});tag.append(button,select);tags.append(tag);}
      const button=document.createElement('button');button.id='ship-open-'+i;button.className='configure-ship';button.textContent='⚙ Ajustar quantidade de ternos';button.addEventListener('click',()=>openShip(i));
      input.addEventListener('input',()=>{input.setCustomValidity('');ship.name=input.value;tags.querySelectorAll('button').forEach(b=>b.setAttribute('aria-label','Preencher '+ship.name+' · '+gangLabel(b.dataset.gang)));save();});input.addEventListener('keydown',event=>{if(event.key==='Enter')openShip(i);});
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
        question.textContent='Excluir '+(ship.name.trim()||'este navio')+' da operação?';
        confirmation.hidden=false;cancel.focus();
      };
      cancel.onclick=()=>{confirmation.hidden=true;remove.focus();};
      confirm.onclick=()=>{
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
      card.append(vessel.details);
      queueMicrotask(()=>input.after(vessel.details));
      head.append(vessel.copy);
      head.append(label,field,button,remove);button.textContent=ship.gangs+(ship.gangs===1?' terno':' ternos')+'  ▾';button.title='Ajustar quantidade de ternos';card.append(head,input,summary,tags,confirmation);$('ship-cards').append(card);
    }
  }
  addShip.onclick=()=>{
    if(state.count>=3)return;
    state.count++;save();renderCards();
    $('ship-name-'+(state.count-1)).focus();
  };
  window.addEventListener('vos-fleet-updated',updateAddButton);
  window.addEventListener('vos-context',event=>{for(const card of document.querySelectorAll('.ship-card')){card.classList.toggle('ship-current',card.dataset.ship===event.detail.id);for(const b of card.querySelectorAll('[data-gang]'))b.classList.toggle('gang-current',card.dataset.ship===event.detail.id&&Number(b.dataset.gang)===event.detail.gang);}});
  const suggestedShips=['CAPE ALTIUS','XIN WEI HAI','CMA CGM MISSISSIPPI','LOG-IN EVOLUTION','COSTA DIADEMA','JAZAN','LOG-IN RESILIENTE','MARIA H','MAERSK PANGANI','MSC JAGUAR IX','GSL NINGBO','TENO','MSC LICIA X','ACASTOS','LOG-IN EXPERIENCE','NC BREDA','LOG-IN JACARANDA'];
  const suggestionList=document.getElementById('ship-suggestions');suggestedShips.forEach(name=>{const option=document.createElement('option');option.value=name;suggestionList.append(option);});
  renderCards();
  refreshGangCards();
  updateAddButton();
  window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
})();

