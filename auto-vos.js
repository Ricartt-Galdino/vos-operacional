(() => {
  'use strict';

  const host=document.getElementById('ships-view');
  const key='vos-auto-ships-v1';
  let state={count:1,ships:Array.from({length:3},()=>({name:'',gangs:1}))};
  try{const saved=JSON.parse(localStorage.getItem(key));if(saved&&[1,2,3].includes(saved.count)&&Array.isArray(saved.ships)&&saved.ships.length===3){state={archive:Array.isArray(saved.archive)?saved.archive:[],count:saved.count,ships:saved.ships.map(s=>({...s,review:!!s?.review,vos:s?.vos,predicted:s?.predicted,imported:s?.imported===true,side:typeof s?.side==='string'?s.side:'',loa:typeof s?.loa==='string'?s.loa:'',berth:typeof s?.berth==='string'?window.vosBerth.code(s.berth):'',id:typeof s?.id==='string'?s.id:'',name:typeof s?.name==='string'?s.name.slice(0,100):'',gangs:[1,2,3,4,5].includes(s?.gangs)?s.gangs:1,equipment:Array.isArray(s?.equipment)?s.equipment.slice(0,5).map(v=>['STS01','STS02','MHC03','MHC05','MHC06'].includes(v)?v:'') : []}))};}}catch{}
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
  const icon=(path,size=18)=>'<svg width="'+size+'" height="'+size+'" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+path+'</svg>';
  const anchorIcon='<circle cx="12" cy="5" r="2.5"/><path d="M12 7.5V21M8 11h8M4 13c0 5 4 8 8 8s8-3 8-8M4 13l-1.5 2.5M4 13l2.5 1.5M20 13l1.5 2.5M20 13l-2.5 1.5"/>';
  const craneIcon='<path d="M3 8h18M7 8v12M17 8v12M4 20h6M14 20h6M7 8l5-4 5 4M12 8v4M10 12h4v3h-4z"/>';
  host.innerHTML='<div class="fleet-title"><span class="fleet-anchor">'+icon(anchorIcon,30)+'</span><div class="fleet-name"><div class="subtitle">VOS 2.0 / Controle operacional</div><h1>Navios</h1></div><div class="ship-source"><span></span><div id="ship-counts"></div></div><dl class="fleet-stats"></dl></div>'+
    '<button id="fleet-resume" hidden></button><div class="fleet-layout"><div class="fleet-main"><div class="fleet-heading"><h2>Operações atuais</h2><span id="fleet-save" role="status"></span><span id="fleet-total"></span></div><datalist id="ship-suggestions"></datalist><div id="ship-cards"></div></div></div>';
  const $=id=>document.getElementById(id);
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
      if(!name)return;
      ship.side=data?.side||ship.side||'';ship.loa=data?.loa||vesselData[name]?.loa||ship.loa||'';
      ship.berth=data?.berth||ship.berth||'';berthInput.value=window.vosBerth.label(ship.berth);
      if(data?.berth)ship.vos=window.vosBerth.mark(ship.vos,data.berth,'Praticagem');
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
  addShip.textContent='+ Novo navio';
  $('ship-counts').replaceChildren(addShip);
  function updateAddButton(){addShip.disabled=state.count>=3;addShip.title=addShip.disabled?'Limite de 3 navios em operação':'Adicionar navio';}
  function syncFleet(raw){
    if(!raw||raw===fleetVersion)return;
    const latest=JSON.parse(raw);
    if(!Array.isArray(latest.ships)||latest.ships.length!==3)return;
    fleetVersion=raw;state=latest;
    for(const ship of state.ships)if(ship.name.trim())confirmedNames.add(ship.id);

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

  // The archived vessel keeps its original ID. Hourly records stay in their usual stores.
  const history=document.createElement('details');
  history.className='port-history';
  $('ship-cards').after(history);
  function persistFleet(next){
    if(localStorage.getItem(key)!==fleetVersion){
      syncFleet(localStorage.getItem(key));return false;
    }
    try{
      const raw=JSON.stringify(next);
      localStorage.setItem(key,raw);fleetVersion=raw;state=next;
    }catch{$('fleet-save').textContent='Não foi possível salvar. Confira o espaço do navegador.';return false;}
    renderCards();
    window.dispatchEvent(new CustomEvent('vos-fleet-updated',{detail:state}));
    return true;
  }
  function removeShip(i,archive){
    const ship=state.ships[i],next=JSON.parse(JSON.stringify(state));
    if(archive)(next.archive??=[]).unshift({...next.ships[i],finished:new Date().toISOString()});
    next.ships.splice(i,1);
    next.ships.push({id:crypto.randomUUID(),name:'',gangs:1,equipment:[],berth:''});
    next.count=Math.max(1,next.count-1);
    if(!persistFleet(next))return;
    expandedShips.delete(ship.id);confirmedNames.delete(ship.id);saveExpansion();
    window.dispatchEvent(new CustomEvent('vos-ship-removed',{detail:{id:ship.id}}));
    addShip.focus();
  }
  function showArchive(){
    const list=state.archive||[];
    history.hidden=!list.length;
    const heading=document.createElement('summary');
    heading.textContent='Finalizados · '+list.length;
    history.replaceChildren(heading);
    list.forEach((ship,i)=>{
      const row=document.createElement('div'),name=document.createElement('strong'),date=document.createElement('span'),reopen=document.createElement('button');
      name.textContent=[ship.name,ship.vos?.voyage].filter(Boolean).join(' · ');
      date.textContent=new Date(ship.finished).toLocaleDateString('pt-BR');
      const free=state.count===1&&!state.ships[0].name.trim()&&!state.ships[0].vos&&!window.vosExport?.records(state.ships[0]).length;
      reopen.textContent='Reabrir';reopen.disabled=!free&&state.count>=3;
      if(reopen.disabled)reopen.title='Finalize um navio para liberar uma vaga';
      reopen.onclick=()=>{
        const next=JSON.parse(JSON.stringify(state)),[saved]=next.archive.splice(i,1);
        delete saved.finished;delete saved.review;
        const pos=free?0:next.count++;
        next.ships[pos]=saved;confirmedNames.add(saved.id);
        if(persistFleet(next))$('ship-name-'+pos).focus();
      };
      const detail=document.createElement('details'),label=document.createElement('summary');
      label.textContent='Consultar';
      detail.append(label);
      detail.ontoggle=()=>{
        if(!detail.open||detail.children.length>1)return;
        const rows=window.vosExport.records(ship).filter(r=>window.vosStatement.requested(r,true,ship));
        const A=window.vosAnalysis;
        if(!rows.length)detail.append('Sem horários requisitados com registros.');
        for(const r of rows){
          const p=document.createElement('p');
          p.textContent=[A.dateLabel(r.time),A.label(r.time),r.gang+'º terno',r.row.equipment,r.driver,'Carga '+((r.row.values.LOAD||0)+(r.mph.load2||0)),'Descarga '+((r.row.values.DISCH||0)+(r.mph.disch2||0))].filter(Boolean).join(' · ')+(r.text?'\n'+r.text:'');
          detail.append(p);
        }
      };
      row.append(name,date,reopen,detail);history.append(row);
    });
  }
  const pad2=n=>n<10?'0'+n:n.toLocaleString('pt-BR');
  const berthName=value=>value?'Berço '+window.vosBerth.label(value):'Berço a definir';
  // Bordo de atracação: o do navio e, se faltar, o da Praticagem. BB = proa à esquerda; BE = proa à direita.
  function bowOf(ship){
    const side=String(ship.side||(ship.name.trim()&&window.vosJbs?.lookup?.(ship.name)?.side)||'').trim().toUpperCase();
    return /^(BB|BOMBORDO|PORT|PS)/.test(side)?'BB':/^(BE|BORESTE|ESTIBORDO|STARBOARD|SB|STBD)/.test(side)?'BE':'';
  }
  function refreshBows(){
    for(const card of $('ship-cards').children){
      const ship=state.ships.find(s=>s.id===card.dataset.ship);if(!ship)continue;
      const side=bowOf(ship),chip=card.querySelector('.ship-side');
      card.querySelector('.ship-scene').dataset.side=side;
      chip.title='Dados do navio · '+(side?'Bordo '+side:'Bordo não informado');chip.hidden=!ship.name.trim();
    }
  }
  // O berço acompanha a Praticagem; o campo que você está editando não é trocado.
  function refreshBerths(){
    let changed=false;
    for(const [i,ship] of state.ships.slice(0,state.count).entries()){
      const field=$('berth-'+i),next=ship.name.trim()&&window.vosBerth.fromPilots(ship);
      if(!next||!field||field===document.activeElement)continue;
      ship.berth=next;ship.vos=window.vosBerth.mark(ship.vos,next,'Praticagem');changed=true;
      field.value=window.vosBerth.label(next);
      field.closest('.ship-card').querySelector('.port-pier').textContent=berthName(next);
    }
    if(changed)save();
  }
  let totals={gangs:0,moves:0};
  function refreshStats(){
    const active=state.ships.slice(0,state.count).filter(s=>s.name.trim()).length,next=window.vosJbs?.upcoming?.();
    const list=host.querySelector('.fleet-stats');list.replaceChildren();
    for(const [value,label] of [[pad2(active),active===1?'Navio operando':'Navios operando'],[pad2(totals.gangs),totals.gangs===1?'Terno com registro':'Ternos com registro'],[pad2(totals.moves),'Contêineres'],[next==null?'—':pad2(next),next===1?'Navio previsto':'Navios previstos']]){
      const item=document.createElement('div'),dt=document.createElement('dt'),dd=document.createElement('dd');
      dt.textContent=label;dd.textContent=value;item.append(dt,dd);list.append(item);
    }
    $('fleet-total').textContent=pad2(active)+(active===1?' navio':' navios');
  }
  function refreshGangCards(){
    if(host.hidden)return;
    showArchive();refreshBows();totals={gangs:0,moves:0};
    for(const card of $('ship-cards').children){
      const ship=state.ships.find(s=>s.id===card.dataset.ship);
      if(!ship?.name.trim()||!window.vosExport)continue;
      const records=window.vosExport.records(ship);
      const rows=records.filter(r=>window.vosStatement.requested(r,true,ship));
      const last=rows.at(-1),A=window.vosAnalysis;
      const cranes=new Map();
      let count=0;
      for(const r of rows){
        cranes.set(r.gang,r.mph.second||r.row.equipment);
        count+=(r.row.values.LOAD||0)+(r.row.values.DISCH||0)+(r.mph.load2||0)+(r.mph.disch2||0);
      }
      const status=card.querySelector('.port-status');
      status.textContent=ship.review?'Em conferência':last?'Operando':records.length?'Revisar REQ':'Aguardando';
      status.dataset.state=ship.review||(!last&&records.length)?'review':last?'active':'waiting';
      totals.gangs+=cranes.size;totals.moves+=count;
      card.querySelector('.port-pier').textContent=berthName(ship.berth);
      const info=card.querySelector('.port-info');
      info.replaceChildren();
      const add=(text,cls)=>{const span=document.createElement('span');span.className=cls;span.textContent=text;info.append(span);};
      const figure=(value,text,cls)=>{const box=document.createElement('span'),number=document.createElement('b'),unit=document.createElement('small');box.className='port-figure '+cls;number.textContent=value;unit.textContent=' '+text+' ';box.append(number,unit);info.append(box);};
      if(last){
        figure(cranes.size,cranes.size===1?'terno':'ternos','port-gangs');
        figure(count.toLocaleString('pt-BR'),'contêineres','port-moves');
        const gangs=document.createElement('div');gangs.className='port-cranes';
        for(const [gang,eq] of [...cranes].sort(([a],[b])=>a-b)){
          const row=document.createElement('button'),name=document.createElement('span'),crane=document.createElement('strong');
          row.type='button';row.title='Abrir o '+gang+'º terno de '+ship.name;row.innerHTML=icon(craneIcon,16);
          name.textContent=gang+'º terno ';crane.textContent=eq?eq.replace(/(\d+)/,' $1'):'Não definido';
          row.append(name,crane);
          row.onclick=()=>{window.resumeVosShip(ship);document.querySelector('#terno-selector [data-gang="'+gang+'"]')?.click();};
          gangs.append(row);
        }
        info.append(gangs);
        add('Último registro · '+A.dateLabel(last.time)+' · '+A.label(last.time),'port-last');
      }else add(records.length?'Há lançamentos em períodos não requisitados.':'Nenhum movimento registrado','port-empty');
      card.querySelector('.ship-enter').textContent=records.length?'Acessar operação →':'Iniciar operação →';
      const summary=card.querySelector('.port-summary');summary.hidden=false;summary.textContent=ship.review?'Conferir VOS':'Resumo';
      card.querySelector('.port-review').textContent=ship.review?'Retomar operação':'Enviar para conferência';
      card.querySelector('.port-finish').hidden=!ship.review;
    }
    refreshStats();
  }
  window.addEventListener('vos-fleet-updated',refreshBows);
  window.addEventListener('vos-jbs-updated',()=>{refreshBerths();refreshBows();refreshStats();});
  window.addEventListener('vos-view',e=>{if(e.detail==='ships')refreshGangCards();});
  window.addEventListener('DOMContentLoaded',refreshGangCards);

  function renderCards(){
    $('ship-cards').replaceChildren();
    for(let i=0;i<state.count;i++){
      const ship=state.ships[i],card=document.createElement('article');card.className='ship-card';card.dataset.ship=ship.id;
      const label=document.createElement('label');label.htmlFor='ship-name-'+i;label.textContent='NAVIO 0'+(i+1);
      const input=document.createElement('input');input.id=label.htmlFor;input.type='text';input.maxLength=100;input.placeholder='Digite ou escolha o navio';input.value=ship.name;input.autocomplete='off';input.setAttribute('list','ship-suggestions');input.required=true;
      input.className='ship-name-input';
      input.addEventListener('input',()=>{input.setCustomValidity('');ship.name=input.value;save();});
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
      cancel.onclick=()=>{confirmation.hidden=true;trigger.focus();};
      confirm.onclick=()=>removeShip(i,false);
      const berth=window.vosBerth.input(ship.berth);
      berth.id='berth-'+i;
      berth.setAttribute('aria-label','Berço do navio '+(i+1));
      const field=document.createElement('div');
      field.className='berth-field';
      const caption=document.createElement('label');
      caption.htmlFor=berth.id;
      caption.textContent='Berço';
      field.append(caption,berth);
      berth.addEventListener('input',()=>{
        ship.berth=window.vosBerth.code(berth.value);ship.vos=window.vosBerth.typed(ship.vos,ship.berth);pier.textContent=berthName(ship.berth);
        save();
      });
      const vessel=vesselDetails(ship,input,berth);
      const body=document.createElement('div');body.id='ship-body-'+ship.id;body.className='ship-body';body.append(vessel.details);
      const plan=document.createElement('div');plan.dataset.cpd=ship.id;
      const options=document.createElement('details');options.className='fleet-plan';
      const planLabel=document.createElement('summary');planLabel.textContent='Planejamento · CPD e Crane Work List';
      options.append(planLabel,plan);
      const actions=document.createElement('div');actions.className='fleet-actions';
      const auto=document.createElement('button');auto.type='button';auto.className='fleet-auto';
      auto.textContent='Importar N4 (MoveEvent)';auto.onclick=()=>{closeMenus();window.vosAutomatic.open(ship.id,true);};
      actions.append(options);body.append(actions);
      window.vosPlan?.mount(plan);
      const hint=document.createElement('small');hint.className='ship-draft-hint';hint.textContent='Digite o nome ou escolha uma sugestão da JBS.';
      const enter=document.createElement('button');enter.className='ship-enter';enter.textContent='Iniciar operação →';
      // Keep the button under the pointer while the draft becomes a card.
      enter.onmousedown=e=>{if(document.activeElement===input)e.preventDefault();};
      enter.onclick=()=>{
        input.blur();
        if(!input.value.trim()){input.focus();input.setCustomValidity('Informe o nome do navio.');input.reportValidity();return;}
        if(!confirmedNames.has(ship.id))input.dispatchEvent(new Event('change'));
        window.resumeVosShip(ship);
      };
      const progress=document.createElement('div');progress.className='port-info';
      const pier=document.createElement('span');pier.className='port-pier';
      const status=document.createElement('span');status.className='port-status';
      const summary=document.createElement('button');summary.className='port-summary';summary.textContent='Resumo';
      summary.onclick=()=>{enter.click();window.vosStatement.openMain();if(ship.review)window.vosStatement.status();};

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
      const workbook=document.createElement('button');workbook.type='button';workbook.setAttribute('role','menuitem');
      workbook.textContent='Planilha VOS do navio';
      workbook.onclick=()=>{closeMenus();enter.click();if(ship.name.trim())window.vosLink.manage(ship.id);};
      popup.insertBefore(workbook,planning);
      const draftCancel=document.createElement('button');draftCancel.type='button';draftCancel.className='ship-draft-cancel';draftCancel.textContent='×';draftCancel.setAttribute('aria-label','Cancelar novo navio');draftCancel.onclick=()=>remove.click();
      const review=document.createElement('button'),finish=document.createElement('button');
      review.className='port-review';finish.className='port-finish';finish.textContent='Finalizar e arquivar';
      review.setAttribute('role','menuitem');finish.setAttribute('role','menuitem');
      review.onclick=()=>{closeMenus();window.updateVosShip(ship.id,{review:!ship.review});refreshGangCards();};
      finish.onclick=()=>{
        closeMenus();question.textContent='Finalizar '+ship.name+'? Os registros ficarão em Finalizados.';
        confirm.textContent='Finalizar';confirm.onclick=()=>removeShip(i,true);
        confirmation.hidden=false;cancel.focus();
      };
      auto.setAttribute('role','menuitem');
      popup.insertBefore(auto,planning);popup.insertBefore(review,remove);popup.insertBefore(finish,remove);
      const erase=remove.onclick;
      remove.onclick=()=>{confirm.textContent='Sim, excluir';confirm.onclick=()=>removeShip(i,false);erase();};

      function updateCard(){
        const ready=Boolean(ship.name.trim()&&confirmedNames.has(ship.id));const expanded=ready&&expandedShips.has(ship.id);
        card.classList.toggle('is-draft',!ready);card.classList.toggle('is-collapsed',ready&&!expanded);body.hidden=!expanded;hint.hidden=ready;
        side.textContent=expanded?'Fechar detalhes':'Abrir detalhes';side.setAttribute('aria-expanded',String(expanded));
        for(const element of [field,pier,status,summary,progress,menu])element.hidden=!ready;draftCancel.hidden=ready||state.count===1;
      }
      const setExpanded=open=>{if(open)expandedShips.add(ship.id);else expandedShips.delete(ship.id);saveExpansion();updateCard();};


      trigger.onclick=()=>{const opening=popup.hidden;closeMenus();popup.hidden=!opening;trigger.setAttribute('aria-expanded',String(opening));if(opening)popup.querySelector('button').focus();};
      const originalCopy=vessel.copy.onclick;vessel.copy.onclick=async()=>{closeMenus();await originalCopy();if(trigger.isConnected)trigger.focus();};
      input.addEventListener('change',()=>{if(ship.name.trim()){confirmedNames.add(ship.id);setExpanded(false);}else{confirmedNames.delete(ship.id);updateCard();}refreshGangCards();});
      excel.onclick=()=>{closeMenus();setExpanded(true);vessel.details.open=true;vessel.details.querySelector('input')?.focus();};
      input.addEventListener('keydown',event=>{if(event.key==='Enter'){event.preventDefault();input.blur();enter.click();}});
      vessel.details.querySelector('.vessel-data-fields').prepend(field);
      const scene=document.createElement('div'),picture=document.createElement('img'),side=document.createElement('button');
      scene.className='ship-scene';picture.src='navio.png';picture.alt='';picture.width=1000;picture.height=307;picture.draggable=false;
      side.type='button';side.className='ship-side';side.setAttribute('aria-controls',body.id);
      side.onclick=()=>{const open=!expandedShips.has(ship.id);setExpanded(open);if(open)vessel.details.open=true;};
      scene.append(picture,side);
      const cta=document.createElement('div');cta.className='ship-cta';cta.append(summary,enter);
      head.append(label,pier,status,menu,input,progress,cta,draftCancel);card.append(scene,head,hint,body,confirmation,vessel.status);updateCard();$('ship-cards').append(card);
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
    event.preventDefault();const items=[...menu.querySelectorAll('button:not([hidden])')],index=items.indexOf(document.activeElement);
    const next=event.key==='Home'?0:event.key==='End'?items.length-1:(index+(event.key==='ArrowDown'?1:-1)+items.length)%items.length;items[next].focus();
  });
  window.addEventListener('vos-fleet-updated',updateAddButton);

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
    if(patch.name||patch.berth!==undefined)renderCards();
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

