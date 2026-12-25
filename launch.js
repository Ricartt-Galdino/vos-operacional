// VOS · Sugestões de bay nas ocorrências e controle do que já foi lançado no Excel.
(() => {
  'use strict';
  const engine=window.vosAnalysis,excel=window.vosExcel,records=window.vosRecords;
  const $=id=>document.getElementById(id);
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
  function statusControl(r,part){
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
    }else node=el('span',cls,label);
    node.dataset.part=part;return node;
  }
  let trackBar;
  function refreshTracking(){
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

  window.addEventListener('vos-view',e=>{
    if(e.detail==='phrases')refreshTracking();
  });
  window.addEventListener('vos-progress-updated',refreshTracking);
  window.addEventListener('storage',event=>{if(event.key===storageKey){load();refreshTracking();window.dispatchEvent(new Event('vos-launch-updated'));}});
})();
