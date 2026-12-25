(() => {
  'use strict';
  const engine=window.vosAnalysis,excel=window.vosExcel,records=window.vosRecords;
  const $=id=>document.getElementById(id),page=$('overview-view'),picker=$('global-ship-select');
  const schedule=window.getVosSchedule,context=window.getGangPhraseContext;
  const gang=window.vosGangLabel;
  const equipment=s=>s?s.replace(/^([A-Z]+)(\d+)$/,'$1 $2'):'Sem equipamento';
  const el=(name,cls='',text='')=>{
    const node=document.createElement(name);node.className=cls;node.textContent=text;return node;
  };
  const row=(cls,...nodes)=>{const item=el('div',cls);item.append(...nodes);return item;};
  const button=(cls,text,action)=>{
    const b=el('button',cls,text);b.type='button';b.onclick=action;return b;
  };
  const colors=['','#2f64c8','#23874f','#a8650c','#6d4fc2','#157f8f'];
  const stampLabel=time=>engine.dateLabel(time).slice(0,5)+' · '+engine.label(time);
  function destinations(ctx,bays,overview,from,work){
    const to=$('cmo-to'),resolve=engine.bayFor(ctx.id);
    const panel=el('section','bay-assist bay-destinations');
    const title=el('h3','','Destinos previstos'),list=el('div','bay-dest-list');
    title.append(el('span','',work?'Lista '+work.label+' · '+equipment(ctx.equipment):'N4'));
    const columns=row('bay-dest-grid bay-dest-head',...['Bay','Carga','Descarga','Área',''].map(s=>el('span','',s)));
    const buttons=[];
    const order=work?[...new Set(work.route)]:Object.keys(bays).sort((a,b)=>a-b);
    for(const bay of order){
      const b=bays[bay],open=overview.hatch.bays.find(h=>+h.bay===+bay)?.open;
      const area=b.hold?(b.deck?'Porão e deck':'Porão'):b.deck?'Deck':'—';
      const pick=button('bay-dest-grid bay-dest','',()=>{
        to.value=bay;to.dispatchEvent(new Event('input',{bubbles:true}));
        const question=$('operation-fields').querySelector('input[name=casaria]:checked, input[name=casaria]');
        (question||to).focus({preventScroll:true});
      });
      const name=el('strong','','Bay '+bay),zone=el('span','bay-zone',area),state=el('span','bay-dest-state');
      if(b.sources.length>1||+b.sources[0]!==+bay)name.append(el('small','','N4 · '+b.sources.join(' / ')));
      if(open)zone.append(el('small','',open+(open===1?' tampa aberta':' tampas abertas')));
      pick.dataset.destination=bay;
      pick.title='Posições N4 · '+b.sources.join(', ')+(work?' · Área conforme CPD':' — Porão '+b.hold+' · Deck '+b.deck);
      pick.append(name,el('span',b.LOAD?'':'bay-zero',b.LOAD||'—'),el('span',b.DISCH?'':'bay-zero',b.DISCH||'—'),zone,state);
      list.append(pick);buttons.push({pick,bay,state,b,area,open});
    }
    function mark(){
      const start=resolve(from.value),end=resolve(to.value);
      for(const {pick,bay,state,b,area,open} of buttons){
        const origin=!!start&&+bay===+start,selected=!origin&&!!end&&+bay===+end;
        pick.disabled=origin;
        pick.setAttribute('aria-pressed',String(selected));
        pick.setAttribute('aria-label','Bay '+bay+' · carga '+b.LOAD+' · descarga '+b.DISCH+' · '+area+(open?' · tampas abertas '+open:'')+(origin?' · origem':''));
        state.textContent=origin?'Origem':selected?'✓':'›';
      }
    }
    panel.append(title,columns,list);to.closest('label').after(panel);
    from.addEventListener('input',mark);to.addEventListener('input',mark);mark();
  }
  function suggest(code){
    const ids={HCT:'hct-bay',CMO:'cmo-from',GBM:'gbm-bay',HLT:'hlt-bay'};
    const field=$(ids[code]),ctx=context();
    if(!field||!ctx)return;
    const form=field.form;
    form.querySelectorAll('.bay-assist').forEach(n=>n.remove());
    const ship=engine.fleet().find(s=>s.id===ctx.id);
    if(!ship)return;
    const {overview}=engine.throughHour(ship,schedule());
    const pos=overview.lastKnown.get(ctx.equipment);
    field.oninput=null;
    if(overview.uncertain.has(ctx.equipment)){
      field.value='';
      const warning=el('small','bay-assist bay-uncertain','Posição incerta de '+equipment(ctx.equipment)+'. Confira a bay antes de continuar.');
      (field.closest('.hct-pair')||field.parentElement).after(warning);
    }else if(pos){
      const source=equipment(ctx.equipment)+' · '+(pos.record?'última bay em '+stampLabel(pos.record.time):'bay inicial');
      const hint=el('small','bay-assist bay-origin');
      if(code==='HCT'||code==='CMO'){
        field.value=pos.bay;hint.textContent=equipment(ctx.equipment)+' · bay '+pos.bay+' · '+(pos.record?'registro de '+stampLabel(pos.record.time):'posição inicial');
        field.oninput=()=>{hint.hidden=field.value!==pos.bay;};
      }else{
        hint.append(button('bay-choice','Usar bay '+pos.bay,()=>{
          field.value=pos.bay;field.dispatchEvent(new Event('input',{bubbles:true}));
        }),document.createTextNode(source));
      }
      (field.closest('.hct-pair')||field.parentElement).after(hint);
    }
    let bays=window.vosPlan?.bays(ctx.id);
    const work=code==='CMO'&&window.vosWorkList?.byCrane(ctx.id,ctx.equipment);
    if(work)bays=Object.fromEntries(Object.entries(work.bays).map(([bay,b])=>[bay,{...b,hold:bays?.[bay]?.hold,deck:bays?.[bay]?.deck}]));
    if(code==='CMO'&&bays&&Object.keys(bays).length){
      destinations(ctx,bays,overview,field,work);
    }else if(bays){
      const target=field;
      const choices=el('div','bay-assist bay-hatches');
      choices.append(el('small','',code==='HCT'?'Bays com porão previsto · N4':'Bays previstas · N4'));
      for(const bay of Object.keys(bays).sort((a,b)=>a-b)){
        const b=bays[bay];
        if(code==='HCT'&&!b.hold)continue;
        const pick=button('bay-choice','Bay '+bay,()=>{
          target.value=bay;target.dispatchEvent(new Event('input',{bubbles:true}));target.focus();
        });
        pick.title=b.LOAD+' cargas · '+b.DISCH+' descargas · '+b.hold+' no porão';
        choices.append(pick);
      }
      if(choices.children.length>1)(target.closest('.hct-pair')||target.closest('label')).after(choices);
    }
    if(code!=='HCT')return;
    const {hatch}=overview;
    const open=hatch.bays.filter(b=>b.open>0).sort((a,b)=>Number(b.bay===pos?.bay)-Number(a.bay===pos?.bay));
    const assist=el('div','bay-assist bay-hatches');
    const label=el('small','',open.length?'Fechar tampas abertas · todos os ternos':'Nenhuma tampa em aberto nos registros');
    assist.append(label);
    for(const item of open){
      const b=button('bay-choice','Bay '+item.bay+' · '+item.open+(item.open===1?' aberta':' abertas'),()=>{
        form.querySelector('[value="Fechamento"]').checked=true;
        field.value=item.bay;$('hct-quantity').value=item.open;
        field.dispatchEvent(new Event('input',{bubbles:true}));
        $('hct-quantity').focus();$('hct-quantity').select();
      });
      b.dataset.bay=item.bay;b.title='Preparar fechamento na bay '+item.bay+'. Ajuste a quantidade antes de adicionar.';
      const sources=hatch.events.filter(e=>e.bay===item.bay&&e.action==='opened'&&e.time>=(item.since||0));
      b.append(el('small','',[...new Set(sources.map(e=>e.gang+'º · '+stampLabel(e.time)))].join(' / ')||'Saldo inicial'));
      assist.append(b);
    }
    if(hatch.unknown||hatch.shortages.length){
      if(!open.length)label.textContent='Saldo de tampas a conferir';
      assist.append(el('small','bay-uncertain','Histórico incompleto. Confira a bay e a quantidade.'));
    }
    form.querySelector('fieldset').after(assist);
  }

  // Track the exact three clipboard payloads independently. Only a user action
  // confirms a paste. Store fingerprints instead of duplicating remarks.
  const storageKey='vos-lancamentos-v1';
  const titles={moves:'Movimentos',stops:'Paradas',phrases:'Frases'};
  const parts=Object.keys(titles);
  let tracking={},storageError=false;
  function load(){
    try{tracking=JSON.parse(localStorage.getItem(storageKey)||'{}')||{};storageError=false;}
    catch{storageError=true;}
  }
  load();
  function digest(text){
    if(!text.trim())return '';
    let a=2166136261,b=5381;
    for(let i=0;i<text.length;i++){const c=text.charCodeAt(i);a=Math.imul(a^c,16777619);b=Math.imul(b,33)^c;}
    return (a>>>0).toString(36)+'-'+(b>>>0).toString(36);
  }
  function fingerprint(part,text){
    if(part==='phrases')return digest(text.replace(/\r\n?/g,'\n'));
    return digest(text.split('\t').map(v=>/^\d+$/.test(v)?String(+v):v).join('\t'));
  }
  function payload(record,part){
    if(part==='phrases')return record.text;
    const {values,minutes}=record.row;
    return excel.copyFields[part].map(c=>values[c]??(minutes[c]!=null?excel.format(minutes[c]):'')).join('\t');
  }
  function save(changes){
    load();
    if(storageError)return;
    const next={...tracking};
    for(const {key,part,value} of changes){
      next[key]={...next[key]};
      if(value)next[key][part]=value;else delete next[key][part];
      if(!Object.keys(next[key]).length)delete next[key];
    }
    try{localStorage.setItem(storageKey,JSON.stringify(next));tracking=next;window.dispatchEvent(new Event('vos-launch-updated'));}
    catch{storageError=true;}
  }
  function copied(key,part,text){
    load();
    const hash=fingerprint(part,text),previous=tracking[key]?.[part];
    if(!hash&&!previous)return;
    if(previous?.done!==hash)save([{key,part,value:{...previous,copy:hash}}]);
    refreshTracking();
  }
  function imported(rows){
    const changes=[];
    for(const r of rows){
      if(r.skip)continue;
      for(const part of parts){
        const text=part==='phrases'?r.text:excel.copyFields[part].map(c=>r.values[c]??'').join('\t');
        const hash=fingerprint(part,text);
        if(hash)changes.push({key:r.key,part,value:{done:hash,source:true}});
      }
    }
    if(changes.length)save(changes);
  }
  function state(r,part){
    const saved=tracking[r.key]?.[part],hash=fingerprint(part,payload(r,part));
    if(part!=='phrases'&&r.row.invalid.some(c=>excel.copyFields[part].includes(c)))return {kind:'invalid',label:'Corrigir'};
    if(saved?.done===hash)return {kind:'done',label:hash?(saved.source?'Do Excel':'Lançado'):'Limpo'};
    if(saved?.copy===hash&&hash)return {kind:'copied',label:'Copiado'};
    if(!hash&&!saved?.done)return {kind:'empty',label:'—'};
    if(saved&&(saved.done||saved.copy))return {kind:'changed',label:hash?'Atualizar':'Limpar no Excel'};
    return hash?{kind:'pending',label:'Pendente'}:{kind:'empty',label:'—'};
  }
  function statusControl(r,part,open){
    const {kind,label}=state(r,part),hash=fingerprint(part,payload(r,part));
    const heading=gang(r.gang)+' · '+engine.label(r.time)+' · '+titles[part];
    const confirm=kind==='copied'||(kind==='changed'&&!hash);
    const undo=kind==='done';
    const cls='xl-status xl-'+kind;
    let node;
    if(confirm||undo){
      const caption=undo?label+' ✓':label+' · Confirmar';
      node=button(cls,caption,()=>{
        const previous=tracking[r.key]?.[part];
        const value=undo?(previous?.source||!hash?null:{copy:hash}):{done:hash};
        save([{key:r.key,part,value}]);
        refreshTracking();
      });
      node.title=heading+' · '+(undo?'Desfazer confirmação':hash?'Confirmar que colei no Excel':'Confirmar que limpei no Excel');
      node.setAttribute('aria-label',node.title);
    }else if(open&&kind!=='empty'){
      node=button(cls,label+' ↗',open);node.title=heading+' · Abrir preenchimento';
      node.setAttribute('aria-label',node.title);
    }else node=el('span',cls,label);
    node.dataset.part=part;return node;
  }
  let trackBar;
  function refreshTracking(){
    if(!page.hidden){render();return;}
    const ctx=context();
    if(!ctx||document.querySelector('.phrase-panel').hidden)return;
    const heading=document.querySelector('.excel-content>h3');
    if(!heading)return;
    if(!trackBar){
      trackBar=el('div','xl-tracking');heading.after(trackBar);
    }
    const r={...ctx,...schedule(),text:$('phrase-result').value};
    r.key=engine.keyOf(r);r.time=engine.stamp(r);
    r.row=excel.snapshot(ctx,r.key,r.text,records.summarizeOccurrences(r.text),true);
    const signature=JSON.stringify([r.key,storageError,...parts.map(p=>[state(r,p),fingerprint(p,payload(r,p))])]);
    if(trackBar.dataset.signature===signature)return;
    trackBar.dataset.signature=signature;trackBar.replaceChildren();
    if(storageError){trackBar.append(el('span','xl-status xl-invalid','Não foi possível salvar o controle do Excel.'));return;}
    for(const part of parts){
      if(state(r,part).kind==='empty')continue;
      trackBar.append(row('xl-item',el('span','',titles[part]),statusControl(r,part)));
    }
  }
  function checklist(rows){
    load();
    const groups=parts.map(part=>({part,title:titles[part],total:0,pending:[]}));
    for(const r of rows)for(const group of groups){
      const {kind,label}=state(r,group.part);
      if(kind==='empty')continue;
      group.total++;
      if(kind!=='done')group.pending.push({r,label});
    }
    return {groups,blocked:storageError||groups.some(g=>g.pending.length),storageError};
  }
  function written(rows){
    const changes=[];
    for(const row of rows)for(const part of parts){
      const done=fingerprint(part,payload(row,part));
      changes.push({key:row.key,part,value:done?{done}:null});
    }
    if(changes.length)save(changes);
    refreshTracking();
  }
  window.vosLaunch={suggest,copied,imported,written,checklist};

  let selected='',selectedGang=1,returning=false;
  const back=button('av-quiet','← Voltar à visão geral',()=>$('nav-overview').click());
  back.id='ov-back';back.hidden=true;$('hourly-save').before(back);
  function open(ship,r,part){
    returning=true;selectedGang=r.gang;
    records.open(ship,r);
    if(part){
      const target=part==='phrases'?$('phrase-copy'):document.querySelector('[data-copy-block="'+part+'"]');
      target?.scrollIntoView?.({block:'center'});target?.focus({preventScroll:true});
    }
  }
  function render(){
    if(page.hidden)return;
    const ships=engine.fleet(),ship=ships.find(s=>s.id===selected)||ships[0];
    if(!ship){
      page.replaceChildren(el('h1','','Visão geral'),el('p','','Cadastre um navio para acompanhar os ternos.'),button('ov-action','Ir para Navios',()=>$('nav-ships').click()));
      return;
    }
    selected=picker.value=ship.id;
    window.dispatchEvent(new CustomEvent('vos-analysis-ship',{detail:selected}));
    const sc=schedule(),time=engine.stamp(sc),now=engine.label(time);
    const full=engine.analyze(ship,sc);
    const {overview}=sc.hour===5?full:engine.throughHour(ship,sc);
    const {gear,hatch,lastKnown}=overview;
    const used=new Set(full.current.filter(r=>r.data||r.work||window.vosStatement.requested(r,!!r.equipment,ship)).map(r=>r.gang));
    if(!used.size)used.add(1);
    const rows=full.current.filter(r=>used.has(r.gang));
    const active=rows.filter(r=>r.hour===sc.hour);
    if(!active.some(r=>r.gang===selectedGang))selectedGang=active[0].gang;
    const title=row('ov-title',el('small','','VISÃO GERAL'),el('h1','',ship.name),
      el('span','',[ship.berth?'Berço '+ship.berth:'',engine.dateLabel(time),'Hora '+now].filter(Boolean).join(' · ')));
    const tools=button('ov-action','Conferência'+(full.pending.length?' ('+full.pending.length+')':''),()=>$('nav-analysis').click());
    const head=row('ov-between',title,tools);
    const slots=row('ov-slots');
    for(let i=0;i<6;i++){
      const list=rows.filter(r=>r.hour===i),count=list.filter(r=>r.data).length;
      const b=button('ov-slot','',()=>{
        records.switchHour(sc.date,sc.shift,i);
        render();
        page.querySelector('[data-ov-hour="'+i+'"]')?.focus({preventScroll:true});
      });
      b.dataset.ovHour=i;b.setAttribute('aria-pressed',String(i===sc.hour));
      b.append(el('strong','',engine.label(list[0].time)),el('small','',count?count+'/'+list.length+' com dados':'Sem dados'));
      slots.append(b);
    }
    const load=active.reduce((n,r)=>n+(r.row.values.LOAD||0),0);
    const disch=active.reduce((n,r)=>n+(r.row.values.DISCH||0),0);
    const openBays=hatch.bays.filter(b=>b.open);
    const total=openBays.reduce((n,b)=>n+b.open,0);
    const unknown=hatch.unknown||hatch.shortages.length||full.records.some(r=>r.data&&r.time<=time&&(r.row.values.HCM||0)!==r.total.opened+r.total.closed);
    const gearUnknown=gear[20].unmatched||gear[40].unmatched||full.records.some(r=>r.data&&r.time<=time&&(r.row.values.GBM||0)!==r.total.gbm);
    const metric=(name,value,detail,uncertain=false)=>{
      const box=row('ov-metric',el('small','',name),el('strong','',value),el('span','',detail));
      if(uncertain)box.append(el('small','ov-warn','Saldo parcial · conferir na análise'));
      return box;
    };
    const stats=row('ov-metrics',
      metric('Movimentos · '+now,load+disch,load+' de carga · '+disch+' de descarga'),
      metric('Tampas abertas até '+now,unknown&&!total?'—':total,openBays.map(b=>'Bay '+b.bay+' ('+b.open+')').join(' · ')||(unknown?'Verifique o histórico':'Nenhuma em aberto'),unknown),
      metric('Gearboxes em terra até '+now,gearUnknown&&!gear[20].balance&&!gear[40].balance?'—':gear[20].balance+gear[40].balance,
        '20 pés ('+gear[20].balance+') · 40 pés ('+gear[40].balance+')',gearUnknown));
    const pane=row('ov-pane',slots,stats);
    const list=row('ov-pane ov-crews');
    list.append(row('ov-between',el('h2','','Ternos · '+now),el('small','','Posições estimadas pelos registros do navio')));
    const table=row('ov-crew-table');
    const labels=['Terno','Equipamento','Última bay','Carga','Descarga','Movimentos','Situação',''];
    const thead=row('ov-line ov-labels',...labels.map(t=>el('span','',t)));table.append(thead);
    for(const r of active){

      const pos=lastKnown.get(r.equipment);
      const issues=full.pending.filter(i=>i.r.time===r.time&&i.refs.includes(r));
      const severity=issues.some(i=>i.level==='error')?'error':issues.length?'warn':r.data?'ok':'empty';
      const status={error:'Corrigir',warn:'Conferir',ok:'Sem alerta',empty:'Sem dados'}[severity];
      const line=button('ov-line ov-crew','',()=>open(ship,r));
      line.dataset.ovGang=r.gang;line.style.setProperty('--crew',colors[r.gang]);
      const bay=el('span','',overview.uncertain.has(r.equipment)?'Conferir':pos?'Bay '+pos.bay:'—');
      if(pos)bay.append(el('small','',pos.record?stampLabel(pos.record.time):'Inicial'));
      const state=el('span','ov-state ov-'+severity,status+(issues.length?' · '+issues.length:''));
      state.title=issues.map(i=>i.message).join('\n');
      line.append(el('strong','ov-gang',gang(r.gang)),el('span','',equipment(r.equipment)),bay,
        el('span','',r.row.values.LOAD??'—'),el('span','',r.row.values.DISCH??'—'),el('strong','',r.data?r.moves:'—'),
        state,el('span','ov-link','Preencher →'));
      [...line.children].forEach((c,i)=>c.dataset.label=labels[i]);
      table.append(line);
    }
    list.append(table);
    const tabs=row('ov-tabs');
    for(const n of new Set(rows.map(r=>r.gang))){
      const tab=button('ov-tab',gang(n),()=>{selectedGang=n;render();page.querySelector('[data-ov-tab="'+n+'"]')?.focus({preventScroll:true});});
      tab.dataset.ovTab=n;tab.setAttribute('aria-pressed',String(n===selectedGang));tab.style.setProperty('--crew',colors[n]);tabs.append(tab);
    }
    const log=row('ov-pane ov-log',row('ov-between',el('h2','','Lançamentos no Excel'),tabs));
    log.append(el('small','','Após colar no Excel, confirme cada bloco. Clique em um lançamento confirmado para desfazer a marcação.'));
    if(storageError)log.append(el('small','ov-warn','Não foi possível salvar o controle do Excel.'));
    const grid=row('ov-ledger');
    grid.append(row('ov-lane ov-labels',...['Hora',...Object.values(titles)].map(name=>el('span','',name))));
    for(const r of rows.filter(r=>r.gang===selectedGang)){
      const line=row('ov-lane'+(sc.hour===r.hour?' ov-selected':''));
      line.append(button('ov-hour',engine.label(r.time)+' ↗',()=>open(ship,r)));
      for(const part of parts)line.append(statusControl(r,part,()=>open(ship,r,part)));
      grid.append(line);
    }
    log.append(grid);
    page.replaceChildren(head,pane,list,log);
  }
  window.addEventListener('vos-view',e=>{
    if(e.detail==='overview'){
      selected=picker.value||context()?.id;
      selectedGang=context()?.id===selected?context().gang:1;
      render();
    }
    if(e.detail!=='phrases')returning=false;
    back.hidden=e.detail!=='phrases'||!returning;
    if(e.detail==='phrases')refreshTracking();
  });
  picker.addEventListener('change',()=>{if(!page.hidden){selected=picker.value;selectedGang=1;render();}});
  for(const id of ['phrase-date','phrase-shifts'])$(id).addEventListener(id==='phrase-date'?'change':'click',render);
  window.addEventListener('vos-progress-updated',()=>{if(page.hidden)refreshTracking();});
  window.addEventListener('vos-records-synced',render);
  window.addEventListener('vos-rates-updated',render);
  window.addEventListener('vos-fleet-updated',render);
  window.addEventListener('storage',event=>{if(event.key===storageKey){load();refreshTracking();window.dispatchEvent(new Event('vos-launch-updated'));}});
})();
