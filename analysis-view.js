(() => {
  'use strict';
  const engine=window.vosAnalysis, records=window.vosRecords, excel=window.vosExcel;
  const $=id=>document.getElementById(id), page=$('analysis-view'),badge=$('analysis-count');
  const picker=$('global-ship-select'),schedule=window.getVosSchedule;
  const tag=(type,cls='',text='')=>{
    const el=document.createElement(type);
    if(cls)el.className=cls;
    if(text!=='')el.textContent=text;
    return el;
  };
  const button=(text,cls,click)=>{
    const el=tag('button',cls,text);el.type='button';el.onclick=click;return el;
  };
  const select=(entries,value)=>{
    const el=tag('select');
    for(const [key,name] of entries)el.add(new Option(name,String(key)));
    el.value=String(value);return el;
  };
  const input=(value='',placeholder='',type='text')=>{
    const el=tag('input');el.type=type;el.value=value;el.placeholder=placeholder;
    if(type==='number'){el.min=0;el.step=1;el.max=9999;}
    return el;
  };
  const field=(title,el)=>{
    const label=tag('label','av-field');label.append(tag('span','',title),el);return label;
  };
  const heading=(title,note='')=>{
    const block=tag('div','av-heading');block.append(tag('h3','',title));
    if(note)block.append(tag('small','',note));
    return block;
  };
  const split=(...items)=>{const row=tag('div','av-split');row.append(...items);return row;};
  const desc=code=>code+' · '+excel.descriptions[code];
  const gang=window.vosGangLabel;
  const eq=value=>value?value.replace(/^([A-Z]+)(\d+)$/,'$1 $2'):'Sem equipamento';
  const keyName=r=>gang(r.gang)+' · '+engine.dateLabel(r.time)+' · '+engine.label(r.time);
  const timeCodes='HCT HLT CMO HSC CBR WCH WCY WCB SFT WTH JDL UNS WR OTH'.split(' ');
  const hourLabels=()=>Array.from({length:6},(_,hour)=>[hour,engine.label(engine.stamp({...schedule(),hour}))]);
  let selectedId='',final=false,filter='all',gangFilter=0,debounce,returning=null;
  const shipById=id=>engine.fleet().find(s=>s.id===id);
  const dialog=tag('dialog','av-dialog');dialog.id='av-dialog';dialog.setAttribute('aria-labelledby','av-dialog-title');document.body.append(dialog);
  function openForm(title,context,submitText,build){
    const form=tag('form'),head=tag('div','av-form-head'),body=tag('div','av-form-body');
    const heading=tag('h2','',title);heading.id='av-dialog-title';
    const close=button('×','av-close',()=>dialog.close());close.setAttribute('aria-label','Fechar');
    head.append(split(heading,close),tag('small','',context));
    const error=tag('span','av-error');error.setAttribute('role','alert');
    const submit=tag('button','av-primary',submitText);submit.type='submit';
    const actions=tag('div','av-actions');actions.append(error,button('Cancelar','',()=>dialog.close()),submit);
    form.append(head,body,actions);dialog.replaceChildren(form);
    const apply=build(body);
    form.onsubmit=event=>{
      event.preventDefault();
      try{
        const {id,next}=apply();
        if(!engine.save(id,next))throw Error('Não foi possível salvar neste navegador.');
        dialog.close();
        window.dispatchEvent(new Event('vos-analysis-settings'));
        refresh();
      }catch(e){error.textContent=e.message;}
    };
    dialog.showModal();body.scrollTop=0;
  }
  function listBays(raw){
    if(!raw.trim())return [];
    const list=raw.trim().split(/[,\s;]+/);
    if(list.some(n=>!/^\d{1,3}$/.test(n)))throw Error('Use bays de até 3 dígitos, separadas por vírgula.');
    return [...new Set(list.map(n=>String(Number(n))))];
  }
  function positionInputs(grid,p,active){
    const fields={};
    for(const name of excel.equipmentOptions.filter(Boolean)){
      const el=input(p.positions?.[name]??'','Bay');
      el.inputMode='numeric';el.maxLength=3;el.dataset.initialBay=name;
      const label=field(eq(name),el);
      if(name===active)label.classList.add('av-current-crane');
      fields[name]=el;grid.append(label);
    }
    return ()=>{
      const positions={};
      for(const [name,el] of Object.entries(fields)){
        const value=el.value.trim();
        if(!value)continue;
        if(!/^\d{1,3}$/.test(value)){
          el.focus();throw Error('Confira a bay de '+eq(name)+'.');
        }
        positions[name]=String(+value);
      }
      return positions;
    };
  }
  engine.openInitialBays=(ship,active)=>{
    const p=engine.prefs(ship.id);
    openForm('Bay inicial por equipamento',ship.name,'Salvar posições',body=>{
      body.append(tag('div','av-start-info','Informe onde cada guindaste começou neste navio, antes do primeiro movimento. Deixe em branco se não souber.'));
      const grid=tag('div','av-form-grid');grid.style.setProperty('--columns',5);
      const readPositions=positionInputs(grid,p,active);
      body.append(grid,tag('small','','A posição inicial vale para todos os ternos e escalas deste navio. Não gera translado, tempo nem lançamento no Excel.'));
      return ()=>{
        const latest=engine.prefs(ship.id);
        if(JSON.stringify(latest.positions)!==JSON.stringify(p.positions))throw Error('As posições foram alteradas em outra aba. Feche e abra novamente.');
        return {id:ship.id,next:{...latest,positions:readPositions()}};
      };
    });
    (dialog.querySelector('.av-current-crane input')||dialog.querySelector('[data-initial-bay]')).select();
  };
  engine.openBayGroups=(id,raw)=>{
    const original=engine.prefs(id).bayGroups;
    openForm('Agrupar bays',shipById(id)?.name||'Navio selecionado','Salvar agrupamento',body=>{
      const mode=select([['standard','Agrupar por bay de 40 pés'],['raw','Manter posições N4 separadas']],original?.separate?'raw':'standard');
      mode.id='bay-mode';
      const rows=tag('div','av-group-rows'),preview=tag('div','av-group-preview');
      const explain=tag('small','','Exemplo: 37, 38 e 39 ficam na bay 38. Para deixar uma posição isolada, repita o número nos dois campos.');
      const add=(source='',target='')=>{
        const line=tag('div','av-group-line'),a=input(source,'Ex. 39'),b=input(target,'Ex. 40');
        for(const node of [a,b]){node.maxLength=3;node.inputMode='numeric';}
        const remove=button('×','av-close',()=>{line.remove();update();});
        remove.setAttribute('aria-label','Remover exceção');
        line.append(field('Posição N4',a),field('Bay operacional',b),remove);
        rows.append(line);
        return a;
      };
      function read(){
        const overrides={},config={separate:mode.value==='raw',overrides};
        for(const row of rows.children){
          const [a,b]=[...row.querySelectorAll('input')].map(n=>n.value.trim());
          if(!a&&!b)continue;
          if(![a,b].every(v=>/^\d{1,3}$/.test(v)))throw Error('Preencha as duas bays de cada exceção.');
          if(Object.hasOwn(overrides,+a))throw Error('Posição N4 repetida · '+a);
          overrides[+a]=String(+b);
        }
        const resolve=engine.bayFor(id,config);
        for(const target of Object.values(overrides))if(resolve(target)!==target)
          throw Error('A bay '+target+' já pertence à bay '+resolve(target)+'. Para usá-la como destino, inclua também '+target+' → '+target+'.');
        return config;
      }
      function update(){
        preview.replaceChildren();
        try{
          const config=read(),resolve=engine.bayFor(id,config);
          const grouped=window.vosPlan.groupBays(raw,resolve);
          for(const bay of Object.keys(grouped).sort((a,b)=>a-b)){
            const b=grouped[bay];
            preview.append(split(tag('strong','','Bay '+bay),tag('span','','N4 · '+b.sources.join(' / ')),tag('span','','Carga '+b.LOAD+' · Descarga '+b.DISCH)));
          }
          if(!preview.children.length)preview.append(tag('small','','O agrupamento vale também para lançamentos sem CPD.'));
        }catch(e){preview.append(tag('small','av-error',e.message));}
      }
      body.append(field('Regra deste navio',mode),explain,rows,button('+ Adicionar exceção','av-quiet',()=>add().focus()),
        heading('Prévia do planejamento','O VOS recalcula as posições e os saldos de tampas em todas as escalas. As frases e os dados originais são preservados.'),preview);
      for(const [a,b] of Object.entries(original?.overrides||{}))add(a,b);
      body.oninput=update;mode.onchange=update;update();
      return ()=>{
        const latest=engine.prefs(id);
        if(JSON.stringify(latest.bayGroups)!==JSON.stringify(original))throw Error('Agrupamento alterado em outra aba. Abra novamente.');
        return {id,next:{...latest,bayGroups:read()}};
      };
    });
  };
  function settings(ship){
    const p=engine.prefs(ship.id),period=engine.shiftKey(schedule()),hours=hourLabels();
    openForm('Critérios da análise',ship.name+' · '+engine.dateLabel(engine.stamp({...schedule(),hour:0}))+' · '+hours[0][1]+' a '+hours[5][1],'Salvar critérios',body=>{
      const grid=(n=2)=>{const box=tag('div','av-form-grid');box.style.setProperty('--columns',n);body.append(box);return box;};
      body.append(heading('Período de trabalho','Somente nesta escala. Deixe em automático para conferir apenas lacunas entre registros.'));
      const windows=[];
      for(const g of new Set(engine.analyze(ship,schedule()).current.map(r=>r.gang))){
        const saved=p.windows?.[period]?.[g],choices=[['','Automático'],...hours];
        const start=select(choices,saved?.start??''),end=select(choices,saved?.end??'');
        grid().append(field(gang(g)+' · Primeira hora',start),field('Última hora · '+gang(g),end));
        windows.push({g,start,end});
      }
      body.append(heading('Saldo inicial do navio','Antes do primeiro registro de todos os ternos, inclusive nas escalas anteriores.'));
      const initial=input(Object.entries(p.initial||{}).map(([bay,n])=>bay+'='+n).join(', '),'18=2, 24=1');
      const allowed=input(p.allowed?.join(', '),'12, 14, 18, 24');
      grid().append(field('Tampas abertas · bay=quantidade',initial),field('Bays válidas do navio (opcional)',allowed));
      const g20=input(p.gear?.[20]||'','0','number'),g40=input(p.gear?.[40]||'','0','number');
      grid().append(field('Gearboxes em terra · 20 pés',g20),field('Gearboxes em terra · 40 pés',g40));
      const flags={};
      function check(key,text,checked){
        const el=input('','','checkbox');el.checked=!!checked;const line=tag('label','av-check');line.append(el,tag('span','',text));body.append(line);flags[key]=el;
      }
      check('historyComplete','Saldo inicial e histórico de tampas completos',p.historyComplete);
      body.append(heading('Bay inicial por equipamento','Deixe em branco se a posição inicial for desconhecida.'));
      const readPositions=positionInputs(grid(5),p);
      body.append(heading('Produtividade e ocorrências','Critérios para este navio. Limites em branco desativam o alerta de alta produção.'));
      const maxSTS=input(p.max?.STS||'','Opcional','number'),maxMHC=input(p.max?.MHC||'','Opcional','number');
      grid().append(field('STS · movimentos por hora',maxSTS),field('MHC · movimentos por hora',maxMHC));
      check('requireHsc','Conferir passagem de serviço no início de cada terno',p.requireHsc);
      check('details','Avisar quando uma parada só tiver a frase padrão',p.details);
      check('commonWeather','Conferir parada climática comum a todos os ternos',p.commonWeather);
      body.append(heading('Descontos para produtividade líquida','Selecione os tempos a descontar. Sem seleção, mostramos apenas a produtividade bruta.'));
      const discounts=grid(2),discount={};
      for(const code of timeCodes){
        const el=input('','','checkbox');el.checked=p.discount?.includes(code)||false;
        const lab=tag('label','av-check');lab.append(el,tag('span','',desc(code)));discounts.append(lab);discount[code]=el;
      }
      return ()=>{
        const next={...p,windows:{...p.windows},initial:{},positions:{},gear:{20:+g20.value,40:+g40.value},
          max:{STS:+maxSTS.value,MHC:+maxMHC.value},allowed:listBays(allowed.value),discount:timeCodes.filter(k=>discount[k].checked)};
        for(const [key,el] of Object.entries(flags))next[key]=el.checked;
        next.windows[period]={};
        for(const {g,start,end} of windows){
          if(!start.value&&!end.value)continue;
          if(!start.value||!end.value||+start.value>+end.value)throw Error('Confira os horários do '+gang(g)+'.');
          next.windows[period][g]={start:+start.value,end:+end.value};
        }
        for(const item of initial.value.split(/[,;]/).filter(s=>s.trim())){
          const m=/^\s*(\d{1,3})\s*=\s*(\d{1,3})\s*$/.exec(item);
          if(!m||Object.hasOwn(next.initial,+m[1]))throw Error('Informe cada bay uma vez. Exemplo 18=2, 24=1.');
          next.initial[+m[1]]=+m[2];
        }
        next.positions=readPositions();
        return {id:ship.id,next};
      };
    });
  }
  const back=button('← Voltar à análise','av-quiet',()=>{
    if(returning&&engine.shiftKey(returning)!==engine.shiftKey(schedule()))
      records.switchHour(returning.date,returning.shift,returning.hour);
    window.showVosView('analysis');window.scrollTo({top:0});
  });
  back.hidden=true;
  $('hourly-save').before(back);back.id='av-back';
  function openRow(ship,r,issue){
    returning=schedule();
    records.open(ship,r,issue?.field,issue?.code);
  }
  function renderOverview(model,final){
    const {overview,options}=model;
    const box=tag('section','av-card av-ops'),grid=tag('div','av-ops-grid');
    box.append(heading('Posição e saldos','Todos os ternos até o fim da escala selecionada, incluindo os registros anteriores.'),grid);
    function section(name){const item=tag('div','av-sub');item.append(tag('h4','',name));grid.append(item);return item;}
    const hatch=section('Tampas por bay');
    const open=overview.hatch.bays.filter(b=>b.open);
    if(!open.length)hatch.append(tag('small','',overview.hatch.unknown||overview.hatch.shortages.length?'Saldo a conferir':'Nenhuma abertura pendente nos registros'));
    for(const b of open)hatch.append(split(tag('strong','','Bay '+b.bay+' · '+b.open),tag('small','',b.since?'Desde '+engine.dateLabel(b.since).slice(0,5)+' · '+engine.label(b.since):'Saldo inicial')));
    if(overview.shared.length)hatch.append(tag('small','','Mais de um terno nas bays '+overview.shared.join(', ')));
    const locations=section('Última bay conhecida');
    if(!Object.keys(overview.places).length)locations.append(tag('small','','Sem posição identificada'));
    for(const [name,pos] of Object.entries(overview.places))
      locations.append(split(tag('strong','',eq(name)+' · bay '+pos.bay),tag('small','',pos.record?pos.record.gang+'° · '+engine.label(pos.record.time):'Inicial')));
    const gear=section('Gearboxes em terra');
    for(const [size,g] of Object.entries(overview.gear)){
      gear.append(split(tag('strong','',size+' pés · '+g.balance),tag('small','',g.down+' desceram · '+g.up+' embarcaram')));
    }
    if(overview.missingBoxes)gear.append(tag('small','','Boxes faltantes citadas no histórico · '+overview.missingBoxes));
    const efficiency=tag('details','av-more');
    efficiency.append(tag('summary','','Produtividade, trocas e remoções'));
    const stats=tag('div','av-ops-grid');
    for(const p of overview.productivity){
      const item=tag('div','av-sub');
      item.append(tag('h4','',gang(p.gang)+' · '+eq(p.equipment)),tag('div','',p.load+' carga · '+p.disch+' descarga · '+p.count+' h'),
        tag('strong','','Bruta '+p.gross.toFixed(1).replace('.',',')+' mov/h'+(p.net===null?'':' · Líquida '+p.net.toFixed(1).replace('.',',')+' mov/h')));
      stats.append(item);
    }
    efficiency.append(stats,tag('small','',(final?'Histórico até a escala selecionada. ':'Escala selecionada. ')+'Cada hora com lançamento conta como 1 h. '+(options.discount?.length?'Descontos estimados de '+options.discount.join(', ')+'. Intervalos informados em comum contam uma vez.':'Defina os descontos em Critérios para estimar a produtividade líquida.')));
    for(const {r,from,to} of overview.changes)efficiency.append(tag('div','',keyName(r)+' · '+eq(from)+' → '+eq(to)));
    for(const [yard,v] of overview.yards)efficiency.append(tag('div','','Praça '+yard+' · '+v.removed+' remoções para pegar '+v.picked+' und.'));
    box.append(efficiency);return box;
  }

  function render(ship,model){
    const {issues,pending,current,overview,options}=model;
    const end=engine.stamp({...schedule(),hour:5});
    page.replaceChildren();
    const title=tag('div','av-title');
    title.append(tag('div','av-kicker','CONFERÊNCIA'),tag('h1','',ship.name),
      tag('small','',[ship.berth?'Berço '+ship.berth:'',engine.dateLabel(end-5*3600000),'Escala '+hourLabels()[0][1].slice(0,2)+'–'+hourLabels()[5][1].slice(-2)].filter(Boolean).join(' · ')));
    const actions=tag('div','av-actions');
    actions.append(button('Critérios','av-quiet',()=>settings(ship)),button(final?'Voltar à escala':'Conferência final','av-primary',()=>{
      final=!final;filter='all';gangFilter=0;refresh();
    }));
    page.append(split(title,actions));
    const message=tag('div','av-message');message.setAttribute('role','status');page.append(message);
    const saveReview=next=>{
      if(!engine.save(ship.id,next)){message.textContent='Não foi possível salvar a conferência.';return;}
      refresh();
    };
    if(final){
      const bar=tag('div','av-final');
      const check=window.vosLaunch.checklist(model.records);
      const done=options.finished===model.finalId&&!check.blocked;
      const finish=button(done?'Reabrir conferência':'Concluir conferência','av-quiet',()=>{
        const latest=engine.analyze(ship,schedule(),true);
        if(latest.finalId!==model.finalId||(!done&&window.vosLaunch.checklist(latest.records).blocked))return refresh();
        saveReview({...options,finished:done?null:model.finalId});
      });
      const blocked=!model.records.some(r=>r.data)?'Ainda não há lançamentos para conferir.':model.later?'Existem registros posteriores. Selecione a última escala para concluir.':pending.length?'Resolva as pendências antes de concluir.':check.storageError?'Não foi possível consultar os lançamentos.':check.blocked?'Confirme os lançamentos no Excel antes de concluir.':'As alterações nos registros reabrem a conferência.';
      finish.disabled=!done&&(check.blocked||!!pending.length||model.later||!model.records.some(r=>r.data));
      bar.append(split(heading(done?'Conferência concluída':'Conferência final do navio',
        'Inclui registros anteriores até '+engine.dateLabel(end)+' · '+engine.label(end)+'. '+blocked),finish));
      const progress=tag('div','av-excel-progress');
      for(const {title,part,total,pending:items} of check.groups){
        const item=tag('div','av-excel-item');
        item.append(tag('strong','',title),tag('small','',total?(total-items.length)+' de '+total+' no Excel':'Sem lançamentos'));
        if(items.length){
          const {r,label}=items[0];
          const next=button(label+' · '+gang(r.gang)+' · '+engine.dateLabel(r.time)+' · '+engine.label(r.time)+' →','av-open',()=>{
            openRow(ship,r);
            const target=document.querySelector('.xl-tracking button[data-part="'+part+'"]')||
              (part==='phrases'?$('phrase-copy'):document.querySelector('[data-copy-block="'+part+'"]'));
            target?.scrollIntoView?.({block:'center'});target?.focus({preventScroll:true});
          });
          next.dataset.pending=part;
          item.append(next);
        }
        progress.append(item);
      }
      bar.append(progress);page.append(bar);
    }
    const stats=tag('div','av-stats'),matrix=tag('div','av-matrix');
    const warnings=pending.filter(i=>i.level==='warn').length,errors=pending.length-warnings;
    let clear=0;
    const column=tag('div','av-grid');
    column.append(tag('span','av-column','Terno'));
    for(const [,name] of hourLabels())column.append(tag('span','av-column',name));
    matrix.append(column);
    const tones=['','#2f64c8','#23874f','#a8650c','#6d4fc2','#157f8f'];
    const used=new Set(current.filter(r=>r.data||r.work||window.vosStatement.requested(r,!!r.equipment,ship)).map(r=>r.gang));
    const eligible=current.filter(r=>used.has(r.gang));
    for(const g of (used.size?used:new Set([window.getGangPhraseContext()?.id===ship.id?window.getGangPhraseContext().gang:1]))){
      const line=tag('div','av-grid'),rows=current.filter(r=>r.gang===g);
      const name=tag('div','av-crew');
      name.style.setProperty('--crew',tones[g]);
      const cranes=[...new Set(rows.map(r=>r.equipment).filter(Boolean))];
      name.append(tag('strong','',gang(g)),tag('small','',cranes.map(eq).join(' / ')||'Sem equipamento'));line.append(name);
      for(const r of rows){
        const linked=pending.filter(i=>i.refs.includes(r)&&r.time===i.r.time);
        const level=linked.some(i=>i.level==='error')?'error':linked.length?'warn':r.data?'ok':'empty';
        if(level==='ok'&&used.has(g))clear++;
        const status=({error:'Corrigir',warn:'Conferir',ok:'Sem alerta',empty:'Vazio'})[level];
        const cell=button('','av-cell av-'+level,()=>openRow(ship,r));
        
        cell.dataset.gang=g;cell.dataset.hour=r.hour;
        cell.append(tag('span','',status),tag('small','',eq(r.equipment)));
        cell.title=keyName(r)+' · '+eq(r.equipment)+' · '+(linked.map(i=>i.message).join(' / ')||status);
        cell.setAttribute('aria-label',cell.title);
        line.append(cell);
      }
      matrix.append(line);
    }
    for(const [name,value,tone] of [['Inconsistências',errors,'error'],['Atenções',warnings,'warn'],['Horas sem alerta na escala',clear+'/'+eligible.length,'ok'],['Tampas em aberto',overview.hatch.unknown||overview.hatch.shortages.length?'Conferir':overview.hatch.bays.reduce((n,b)=>n+b.open,0),'plain']]){
      const card=tag('div','av-stat av-'+tone);card.append(tag('small','',name),tag('strong','',value));stats.append(card);
    }
    const block=tag('section','av-card');
    block.append(heading('Ternos da escala','Clique em uma hora para abrir o preenchimento.'),matrix);
    page.append(stats,block);
    const panel=tag('section','av-card av-pending'),tabs=tag('div','av-tabs'),list=tag('div','av-list');
    const selectGang=select([['0','Todos os ternos'],...Array.from({length:5},(_,i)=>[i+1,gang(i+1)])],gangFilter);
    selectGang.setAttribute('aria-label','Filtrar terno');selectGang.onchange=()=>{gangFilter=+selectGang.value;draw();};
    panel.append(split(heading('Conferência',final?'Histórico do navio até a escala selecionada':'Escala selecionada e saldos pendentes'),selectGang),tabs,list);page.append(panel);
    // Correções de guindaste feitas no N4: mostra a última e permite desfazer.
    const n4Fixes=window.vosN4Fix?.fixes(ship.id)||[];
    if(n4Fixes.length){
      const last=n4Fixes.at(-1),note=tag('div','av-n4fix');
      note.append(tag('span','','N4 corrigido · '+last.ids.length+(last.ids.length>1?' movimentos':' movimento')+(last.bay?' da bay '+last.bay:'')+' passaram para '+String(last.toEq).replace(/^([A-Z]+)(\d+)$/,'$1 $2')+(n4Fixes.length>1?' · '+n4Fixes.length+' correções neste navio':'')),
        button('Desfazer','av-dismiss',()=>{try{window.vosN4Fix.undo(ship.id);refresh();}catch(e){alert(e.message);}}));
      tabs.before(note);
    }
    function draw(){
      list.replaceChildren();tabs.replaceChildren();
      const matches=issues.filter(i=>!gangFilter||i.refs.some(r=>r.id===ship.id&&r.gang===gangFilter&&r.time===i.r.time));
      for(const [id,name] of [['all','Pendentes'],['error','Corrigir'],['warn','Atenções'],['checked','Conferidos']]){
        const visible=matches.filter(i=>id==='checked'?i.checked:!i.checked&&(id==='all'||id===i.level));
        const tab=button(name+' · '+visible.length,'',()=>{filter=id;draw();});
        tab.setAttribute('aria-pressed',String(filter===id));tabs.append(tab);
        if(filter!==id)continue;
        if(!visible.length)list.append(tag('div','av-empty',filter==='all'&&!gangFilter?model.records.some(r=>r.data&&(r.current||final))?'Nenhuma pendência encontrada nos registros.':'Sem registros nesta escala.':'Nenhum item neste filtro.'));
        // O mesmo aviso em várias horas (ex.: operador faltando) vira um cartão só,
        // com as horas como atalhos e uma ação para conferir todas de uma vez.
        const groups=new Map();
        for(const issue of visible){const k=[issue.checked,issue.level,issue.rule,issue.message].join('|');if(!groups.has(k))groups.set(k,[]);groups.get(k).push(issue);}
        const drawn=new Set();
        for(const issue of visible){
          const same=groups.get([issue.checked,issue.level,issue.rule,issue.message].join('|'));
          if(same.length>=3){
            if(drawn.has(same))continue;drawn.add(same);
            const line=tag('div','av-item av-group av-'+(issue.checked?'ok':issue.level));line.dataset.rule=issue.rule;
            const copy=tag('div','av-copy'),info=tag('div','av-location');
            info.append(tag('b','',issue.checked?'Conferido':issue.level==='error'?'Corrigir':'Conferir'),tag('span','',same.length+' horas'));
            const hours=tag('div','av-hours');
            for(const item of same){
              const chip=button(item.r.gang+'° · '+engine.dateLabel(item.r.time).slice(0,5)+' '+engine.label(item.r.time),'av-hour',()=>openRow(ship,item.r,item));
              chip.title=keyName(item.r)+' · '+eq(item.r.equipment);hours.append(chip);
            }
            copy.append(info,tag('div','',issue.message),hours);
            const buttons=tag('div','av-actions');
            if(issue.level==='warn')buttons.append(button(issue.checked?'Reabrir todas':'Conferir todas','av-dismiss',()=>{
              const checked={...options.checked};
              for(const item of same){if(issue.checked)delete checked[item.id];else checked[item.id]=true;}
              saveReview({...options,checked});
            }));
            buttons.append(button(issue.level==='error'?'Corrigir a primeira →':'Abrir a primeira →','av-open',()=>openRow(ship,same[0].r,same[0])));
            line.append(copy,buttons);list.append(line);continue;
          }
          const r=issue.r,line=tag('div','av-item av-'+(issue.checked?'ok':issue.level));
          line.dataset.rule=issue.rule;
          const copy=tag('div','av-copy');
          const info=tag('div','av-location');info.append(tag('b','',issue.checked?'Conferido':issue.level==='error'?'Corrigir':'Conferir'),
            tag('span','',keyName(r)+' · '+eq(r.equipment)));
          copy.append(info,tag('div','',issue.message));
          if(issue.clues?.length||issue.hint){
            // Onde procurar a abertura que falta: cada pista abre a hora indicada.
            const where=tag('div','av-clues');where.append(tag('small','av-clues-title','Onde procurar'));
            for(const clue of issue.clues||[]){
              const chip=button('','av-clue',()=>openRow(ship,clue.r,issue));
              chip.append(tag('b','',clue.r.gang+'° · '+engine.dateLabel(clue.r.time).slice(0,5)+' '+engine.label(clue.r.time)),tag('span','',clue.text));
              chip.title=keyName(clue.r)+' · '+eq(clue.r.equipment);where.append(chip);
            }
            if(issue.hint)where.append(tag('small','av-clue-hint',issue.hint));
            copy.append(where);
          }
          const buttons=tag('div','av-actions');
          if(issue.level==='warn')buttons.append(button(issue.checked?'Reabrir':'Já conferido','av-dismiss',()=>{
            const checked={...options.checked};
            if(issue.checked)delete checked[issue.id];else checked[issue.id]=true;
            saveReview({...options,checked});
          }));
          if(issue.fix&&window.vosN4Fix)buttons.append(button('Passar para '+issue.fix.label,'av-fix',()=>{
            try{window.vosN4Fix.move(issue.fix);refresh();}catch(e){alert(e.message);}
          }));
          buttons.append(button(issue.level==='error'?'Corrigir →':'Abrir →','av-open',()=>openRow(ship,r,issue)));
          line.append(copy,buttons);list.append(line);
        }
      }
    }
    draw();page.append(renderOverview(model,final));
  }
  function refresh(){
    clearTimeout(debounce);
    const ctx=window.getGangPhraseContext(),ships=engine.fleet();
    const ship=shipById(!$('overview-view').hidden?picker.value:page.hidden?ctx?.id:selectedId)||shipById(picker.value)||ships[0];
    if(!ship){
      badge.hidden=true;
      if(!page.hidden)page.replaceChildren(heading('Conferência','Cadastre um navio para conferir a operação.'),button('Ir para Navios','av-primary',()=>$('nav-ships').click()));
      return;
    }
    const model=engine.analyze(ship,schedule(),final&&!page.hidden);
    badge.textContent=model.pending.length;badge.hidden=!model.pending.length;
    badge.title=ship.name+' · '+model.pending.length+' pendências';
    if(!page.hidden){
      picker.value=selectedId=ship.id;
      window.dispatchEvent(new CustomEvent('vos-analysis-ship',{detail:ship.id}));
      render(ship,model);
    }
  }
  window.addEventListener('vos-launch-updated',()=>{if(final&&!page.hidden)refresh();});
  const queue=()=>{clearTimeout(debounce);debounce=setTimeout(refresh,180);};
  for(const name of ['vos-progress-updated','vos-equipment-updated','vos-fleet-updated','vos-records-synced'])window.addEventListener(name,queue);
  window.addEventListener('vos-context',()=>{if(!page.hidden)refresh();});
  window.addEventListener('vos-view',event=>{
    const view=event.detail;
    back.hidden=view!=='phrases'||!returning;
    if(view==='analysis'){
      selectedId=picker.value||window.getGangPhraseContext()?.id;
      if(!returning){filter='all';gangFilter=0;final=false;}
      returning=null;
      refresh();
    }else{
      if(view==='ships'||view==='overview')returning=null;
      if(view==='ships')picker.value=window.getGangPhraseContext()?.id||picker.value;
      queue();
    }
  });
  picker.addEventListener('change',()=>{
    if(page.hidden){if(!$('overview-view').hidden)queue();return;}
    selectedId=picker.value;filter='all';gangFilter=0;final=false;refresh();
  });
  $('phrase-date').addEventListener('change',()=>{if(!page.hidden)refresh();});
  $('phrase-shifts').addEventListener('click',()=>{if(!page.hidden)refresh();});
  refresh();
})();
