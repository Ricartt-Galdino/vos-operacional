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
  const icons={
    audit:'<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V3h6v1M9 13l2 2 4-4"/>',
    error:'<path d="M8.2 3h7.6L21 8.2v7.6L15.8 21H8.2L3 15.8V8.2zM12 8v5M12 16.2v.1"/>',
    warn:'<path d="M12 4 2.8 20h18.4zM12 10v4.5M12 17.2v.1"/>',
    ok:'<circle cx="12" cy="12" r="9"/><path d="m8.2 12.2 2.6 2.6 5-5.2"/>',
    list:'<path d="M9 6h11M9 12h11M9 18h11M4.5 6v.1M4.5 12v.1M4.5 18v.1"/>',
    hatch:'<path d="M3 9h18v10H3zM3 9l3-4h12l3 4M9 9v10M15 9v10"/>',
    place:'<path d="M12 21s7-6.2 7-11.5a7 7 0 0 0-14 0C5 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.3"/>',
    box:'<path d="m12 3 8 4.5v9L12 21l-8-4.5v-9zM4 7.5l8 4.5 8-4.5M12 12v9"/>',
    trace:'<circle cx="6" cy="6" r="2.5"/><circle cx="18" cy="18" r="2.5"/><path d="M6 8.5V14a4 4 0 0 0 4 4h5.5"/>'
  };
  const icon=name=>{
    const el=tag('span','av-icon');el.setAttribute('aria-hidden','true');
    el.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">'+icons[name]+'</svg>';
    return el;
  };
  const plural=(n,um,varios)=>n+' '+(n===1?um:varios);
  // Só apresentação: a regra, o nível e a mensagem continuam vindo da análise.
  // [título, orientação]; sem orientação, a própria mensagem explica o que fazer.
  const guides={
    'missing-time':i=>[i.code+' sem tempo preenchido','Informe o tempo correspondente à paralisação.'],
    'missing-phrase':i=>[i.code+' sem frase'],'invalid':i=>[i.code+' com valor inválido','Corrija o valor lançado na hora.'],
    'duration':i=>[i.code+' acima de 60 minutos'],'zero':i=>[i.code+' com tempo zerado'],'manual':i=>[i.code+' ajustado manualmente'],
    'quantity':i=>['Quantidade divergente em '+i.field],'interval':i=>['Intervalos de '+i.code+' não fecham'],'detail':i=>[i.code+' sem detalhe do motivo'],
    'unfinished':i=>['Frase incompleta em '+i.code],'duplicate':i=>['Frase repetida em '+i.code],
    'not-requested':['Lançamento em período não requisitado'],'driver':['Operador não informado','Falta informar o operador (DRIVER).'],
    'saved':['Cálculo salvo com outro equipamento'],'equipment':['Lançamento sem guindaste'],'sum':['Paralisações passam de 60 minutos'],
    'idle-crane':['Guindaste sem movimento'],'stopped':['Movimentos em hora parada'],'future':['Lançamento em horário futuro'],
    'outside':['Fora do período do terno'],'casaria':['Passagem de casaria com MHC'],'code':['Sigla não cadastrada'],
    'hatch-info':['Tampa sem ação, quantidade ou bay'],'route':['Translado sem origem ou destino'],'same-bay':['Translado para a mesma bay'],
    'heavy':['Excesso incompleto'],'heavy-total':['Excesso maior que os movimentos'],
    'gear':['Gearbox sem ação ou quantidade'],'gear-size':['GBM sem tamanho definido','Informe 20 ou 40 pés para fechar o saldo de gearboxes em terra.'],
    'gear-bay':['Gearbox sem bay','Informe a bay de onde a gearbox desceu.'],'gear-missing':['Gearbox incompleta'],'gear-stock':['Saldo de gearbox insuficiente'],'gear-end':['Gearbox ainda em terra'],
    'dds':['Passagem de serviço sem DDS','Inclua o DDS na frase de passagem de serviço.'],'unlash':['Despeação sem bay','Informe a bay da despeação.'],
    'yard':['WCH incompleto'],'yard-load':['Carga menor que o previsto no WCH'],'overlap':['Intervalos sobrepostos'],
    'n4-crane':['Equipamento diferente do N4'],'n4-count':['Quantidade diferente do N4'],'n4-hold':['Porão sem abertura registrada'],'n4-wrong-crane':['N4 no guindaste errado'],
    'bay-map':['Bay fora da lista do navio'],'bay-share':['Bay com mais de um guindaste'],'productivity':['Produção acima da referência'],
    'shortage':i=>['Divergência de tampas'+(/^Bay \d+/.test(i.message)?' · '+i.message.match(/^Bay \d+/)[0]:'')],'open-end':['Tampa aberta no encerramento'],
    'crane-share':['Equipamento duplicado'],'continuity':['Sequência de translados inconsistente'],'missing-move':['Possível translado sem registro'],
    'weather':['Clima em parte dos ternos'],'shared-line':['Ocorrência repetida entre ternos'],'before-first':['Registro antes do primeiro contêiner'],
    'missing-hsc':['Sem passagem de serviço'],'repeat-hsc':['Passagem de serviço repetida'],'hsc-position':['Passagem de serviço na hora errada'],'hsc-no-move':['Passagem de serviço sem movimento'],
    'work-empty':['Hora ativa sem registro'],'gap':['Hora vazia entre registros'],'repeat':['Hora idêntica à anterior'],'drop':['Queda de produção sem ocorrência']
  };
  function guide(issue){
    const g=guides[issue.rule],[title,text]=typeof g==='function'?g(issue):g||[issue.message];
    return {title,text:text||(title===issue.message?'':issue.message)};
  }
  // Bays da hora até onde se sabe. A seta só aparece quando há ordem conhecida:
  // horários do N4 ou, sem eles, os translados lançados. O resto vem das frases.
  function baysOf(r){
    const bay=engine.bayFor(r.id),known=new Set();
    for(const e of r.n4.filter(e=>e.bay&&e.eq===r.equipment).sort((a,b)=>a.t-b.t))known.add(bay(e.bay));
    if(!known.size)for(const {from,to} of r.routes){known.add(from);known.add(to);}
    const rest=[...new Set([...r.places,...r.routes.flatMap(m=>[m.from,m.to])])].filter(b=>!known.has(b)).sort((a,b)=>a-b);
    const all=[...known,...rest];
    const write=n=>all.slice(0,n).map((b,i)=>(!i?'':i<known.size?' → ':' · ')+b).join('');
    return {full:write(all.length),short:write(3)+(all.length>3?' +'+(all.length-3):'')};
  }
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
    const box=tag('section','av-ops'),grid=tag('div','av-ops-grid');
    box.append(heading('Posição e saldos operacionais','Todos os ternos até o fim da escala selecionada, incluindo os registros anteriores.'),grid);
    function section(name,symbol,value=''){
      const item=tag('div','av-sub'),head=tag('h4');head.append(icon(symbol),tag('span','',name));
      if(value!=='')head.append(tag('b','',String(value)));
      item.append(head);grid.append(item);return item;
    }
    const unsure=overview.hatch.unknown||overview.hatch.shortages.length;
    const open=overview.hatch.bays.filter(b=>b.open),total=open.reduce((n,b)=>n+b.open,0),most=Math.max(1,...open.map(b=>b.open));
    const hatch=section('Tampas por bay','hatch',unsure?'Conferir':total+' em aberto');
    if(!open.length)hatch.append(tag('small','',unsure?'Saldo a conferir':'Nenhuma abertura pendente nos registros'));
    for(const b of open){
      const bar=tag('i');bar.style.setProperty('--part',b.open/most*100+'%');
      const line=split(tag('strong','','Bay '+b.bay),tag('small','',b.since?'Desde '+engine.dateLabel(b.since).slice(0,5)+' · '+engine.label(b.since):'Saldo inicial'),tag('b','',String(b.open)));
      line.classList.add('av-bay');line.append(bar);hatch.append(line);
    }
    if(overview.shared.length)hatch.append(tag('small','','Mais de um terno nas bays '+overview.shared.join(', ')));
    const locations=section('Última posição','place');
    if(!Object.keys(overview.places).length)locations.append(tag('small','','Sem posição identificada'));
    for(const [name,pos] of Object.entries(overview.places)){
      const line=split(tag('span','',eq(name)),tag('strong','','Bay '+pos.bay),tag('small','',pos.record?gang(pos.record.gang)+' · '+engine.label(pos.record.time):'Posição inicial'));
      line.classList.add('av-place');locations.append(line);
    }
    const gear=section('Gearboxes em terra','box');
    for(const [size,g] of Object.entries(overview.gear)){
      const line=split(tag('span','',size+' pés'),tag('strong','',String(g.balance)),tag('small','',plural(g.down,'desceu','desceram')+' · '+plural(g.up,'embarcou','embarcaram')));
      line.classList.add('av-place');gear.append(line);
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

  function render(ship,model,slots){
    const {issues,pending,current,overview,options}=model;
    const end=engine.stamp({...schedule(),hour:5});
    page.replaceChildren();
    const warnings=pending.filter(i=>i.level==='warn').length,errors=pending.length-warnings;
    const hero=tag('div','av-hero'),title=tag('div','av-title');
    title.append(tag('div','av-kicker','Auditoria operacional'),tag('h1','',ship.name),
      tag('small','',[ship.berth?'Berço '+window.vosBerth.label(ship.berth):'',engine.dateLabel(end-5*3600000),'Escala '+hourLabels()[0][1].slice(0,2)+'–'+hourLabels()[5][1].slice(-2)].filter(Boolean).join(' · ')));
    const actions=tag('div','av-actions');
    actions.append(button('Critérios','av-quiet',()=>settings(ship)),button(final?'Voltar à escala':'Conferência final','av-primary',()=>{
      final=!final;filter='all';gangFilter=0;refresh();
    }));
    const hasData=model.records.some(r=>r.data&&(r.current||final));
    const same=p=>engine.shiftKey(p)===engine.shiftKey(schedule());
    const span=p=>[p.shift,(p.shift+6)%24].map(h=>String(h).padStart(2,'0')).join('–');
    const goTo=p=>{filter='all';records.switchHour(p.date,p.shift,0);refresh();};
    const others=slots.filter(p=>!same(p)&&p.errors+p.warnings),target=others.find(p=>p.errors)||others[0];
    // Saldos vindos de outro período já estão na lista desta escala: não contam de novo.
    const more=Math.max(0,slots.reduce((n,p)=>n+p.errors+p.warnings,0)-pending.length),elsewhere=more&&!final?' · '+plural(more,'pendência em outro período','pendências em outros períodos'):'';
    const state=tag('div','av-state');state.dataset.tone=errors?'error':warnings?'warn':hasData?'ok':'empty';
    const where=final?'no histórico do navio':'nesta escala';
    state.append(icon(errors?'error':warnings?'warn':hasData?'ok':'list'),tag('span','',
      pending.length?[errors&&plural(errors,'inconsistência para corrigir','inconsistências para corrigir'),warnings&&plural(warnings,'atenção para conferir','atenções para conferir')].filter(Boolean).join(' e ')+' '+where+elsewhere:
      (hasData?'Tudo conferido '+where:'Ainda sem lançamentos '+where)+elsewhere));
    if(!pending.length&&target&&!final)state.append(button('Ver '+span(target)+' de '+engine.dateLabel(target.time).slice(0,5)+' →','av-next',()=>goTo(target)));
    if(pending.length)state.append(button(errors?'Corrigir a primeira →':'Abrir a primeira →','av-next',()=>openRow(ship,pending[0].r,pending[0])));
    // Uma varredura para o navio inteiro, em todos os períodos.
    if(window.vosIa&&(pending.length||more))actions.prepend(window.vosIa.varredura(ship));
    hero.append(icon('audit'),title,actions,state);
    page.append(hero);
    // Todos os períodos do navio, para achar a pendência sem procurar escala por escala.
    if(slots.length>1){
      const strip=tag('nav','av-periods');strip.setAttribute('aria-label','Períodos do navio');
      for(const p of slots){
        const n=p.errors+p.warnings,tab=button('','av-period av-'+(p.errors?'error':n?'warn':'ok'),()=>goTo(p));
        tab.append(tag('strong','',span(p)),tag('small','',engine.dateLabel(p.time).slice(0,5)));
        if(n)tab.append(tag('b','',String(n)));else tab.append(icon('ok'));
        tab.title=span(p)+' · '+engine.dateLabel(p.time)+' · '+(n?plural(n,'pendência','pendências'):'Sem pendências');
        tab.setAttribute('aria-label',tab.title);
        if(same(p))tab.setAttribute('aria-current','true');
        strip.append(tab);
      }
      page.append(strip);
      const now=strip.querySelector('[aria-current]');
      if(now)strip.scrollLeft=now.offsetLeft-strip.offsetLeft-(strip.clientWidth-now.offsetWidth)/2;
    }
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
    let clear=0;
    const column=tag('div','av-grid');
    column.append(tag('span','av-column','Terno'));
    for(const [,name] of hourLabels())column.append(tag('span','av-column',name));
    matrix.append(column);
    const tones=['','var(--terno-1)','var(--terno-2)','var(--terno-3)','var(--terno-4)','var(--terno-5)'];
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
        const cell=button('','av-cell av-'+level,()=>openRow(ship,r,linked.find(i=>i.r===r)));
        cell.dataset.row=r.key;
        cell.dataset.gang=g;cell.dataset.hour=r.hour;
        cell.append(tag('span','',status+(linked.length>1?' · '+linked.length:'')));
        const bays=baysOf(r);
        if(bays.full)cell.append(tag('small','','Bay '+bays.short));
        cell.title=keyName(r)+' · '+eq(r.equipment)+(bays.full?' · Bay '+bays.full:'')+' · '+(linked.map(i=>i.message).join(' / ')||status);
        cell.setAttribute('aria-label',cell.title);
        line.append(cell);
      }
      matrix.append(line);
    }
    // Os três contadores de pendência também filtram a lista.
    for(const [name,note,value,tone,to] of [['Inconsistências','Precisam de correção',errors,'error','error'],['Atenções','Pedem conferência',warnings,'warn','warn'],['Horas sem alerta','Na escala selecionada',clear+'/'+eligible.length,'ok',''],['Pendências','Total em aberto',pending.length,'plain','all']]){
      const card=to?button('','av-stat av-'+tone,()=>{filter=to;gangFilter=0;selectGang.value='0';draw();panel.scrollIntoView?.({block:'start',behavior:matchMedia('(prefers-reduced-motion: reduce)').matches?'auto':'smooth'});}):tag('div','av-stat av-'+tone);
      if(!value)card.classList.add('av-zero');
      card.append(icon({error:'error',warn:'warn',ok:'ok',plain:'list'}[tone]),tag('strong','',String(value)),tag('span','',name),tag('small','',note));
      stats.append(card);
    }
    const legend=tag('div','av-legend');
    for(const [tone,name] of [['error','Corrigir'],['warn','Conferir'],['ok','Sem alerta'],['empty','Vazio']])legend.append(tag('span','av-'+tone,name));
    const block=tag('section','av-card');
    block.append(split(heading('Mapa da escala','Selecione um horário para revisar o lançamento. As bays vêm do N4 e das frases.'),legend),matrix);
    page.append(stats,block);
    const panel=tag('section','av-card av-pending'),tabs=tag('div','av-tabs'),list=tag('div','av-list');
    const selectGang=select([['0','Todos os ternos'],...Array.from({length:5},(_,i)=>[i+1,gang(i+1)])],gangFilter);
    selectGang.setAttribute('aria-label','Filtrar terno');selectGang.onchange=()=>{gangFilter=+selectGang.value;draw();};
    const tools=tag('div','ia-filtros');tools.append(selectGang);
    panel.append(split(heading('Central de pendências',final?'Histórico do navio até a escala selecionada':'Escala selecionada e saldos pendentes'),tools),tabs,list);page.append(panel);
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
        const keyOf=issue=>[issue.checked,issue.level,issue.rule,issue.message].join('|');
        const groups=new Map();
        for(const issue of visible){const k=keyOf(issue);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(issue);}
        const drawn=new Set();let last='';
        for(const issue of visible){
          const same=groups.get(keyOf(issue)),many=same.length>=3;
          if(many){if(drawn.has(same))continue;drawn.add(same);}
          const items=many?same:[issue],tone=issue.checked?'ok':issue.level;
          if(id==='all'&&tone!==last){
            last=tone;
            list.append(tag('h4','av-group-title av-'+tone,tone==='error'?'Corrigir primeiro':'Conferir depois'));
          }
          list.append(card(issue,items,many,tone));
        }
      }
    }
    // Passar por uma pendência destaca no mapa as horas de onde ela vem.
    const point=(rows,on)=>{
      const keys=new Set(rows.map(r=>r.key));
      for(const cell of matrix.querySelectorAll('.av-cell'))cell.classList.toggle('av-source',on&&keys.has(cell.dataset.row));
    };
    function card(issue,items,many,tone){
      const r=issue.r,{title,text}=guide(issue);
      const line=tag('article','av-item av-'+tone+(many?' av-group':''));line.dataset.rule=issue.rule;
      const rows=items.flatMap(i=>i.refs);
      line.onmouseenter=()=>point(rows,true);line.onmouseleave=()=>point(rows,false);
      line.addEventListener('focusin',()=>point(rows,true));line.addEventListener('focusout',()=>point(rows,false));
      const copy=tag('div','av-copy'),info=tag('div','av-location');
      info.append(icon(tone),tag('b','',issue.checked?'Conferido':issue.level==='error'?'Corrigir':'Conferir'),
        tag('span','',many?plural(items.length,'hora','horas'):gang(r.gang)+' · '+eq(r.equipment)+' · '+engine.dateLabel(r.time)));
      copy.append(info,tag('h5','',title));
      if(text)copy.append(tag('p','',text));
      if(many){
        const hours=tag('div','av-hours');
        for(const item of items){
          const chip=button(item.r.gang+'° · '+engine.dateLabel(item.r.time).slice(0,5)+' '+engine.label(item.r.time),'av-hour',()=>openRow(ship,item.r,item));
          chip.title=keyName(item.r)+' · '+eq(item.r.equipment);hours.append(chip);
        }
        copy.append(hours);
      }else if(issue.clues?.length||issue.hint){
        // Onde procurar a abertura que falta: cada pista abre a hora indicada.
        const trace=tag('details','av-trace'),summary=tag('summary');trace.open=!issue.checked;
        summary.append(icon('trace'),tag('span','','Rastrear origem da divergência'));trace.append(summary);
        const steps=tag('ol','av-clues');
        for(const clue of issue.clues||[]){
          const step=tag('li'),chip=button('','av-clue',()=>openRow(ship,clue.r,issue));
          chip.append(tag('b','',gang(clue.r.gang)+' · '+engine.dateLabel(clue.r.time).slice(0,5)+' · '+engine.label(clue.r.time)),tag('span','',clue.text));
          chip.title=keyName(clue.r)+' · '+eq(clue.r.equipment);step.append(chip);steps.append(step);
        }
        if(steps.children.length)trace.append(steps);
        if(issue.hint){
          const hint=tag('div','av-hint');
          hint.append(tag('small','av-clue-hint',issue.hint),button('Informar saldo inicial','av-dismiss',()=>{settings(ship);dialog.querySelector('input[placeholder="18=2, 24=1"]')?.focus();}));
          trace.append(hint);
        }
        copy.append(trace);
      }
      const side=tag('div','av-side'),buttons=tag('div','av-actions');
      if(!many)side.append(tag('time','',engine.label(r.time)));
      if(issue.level==='warn')buttons.append(button(many?(issue.checked?'Reabrir todas':'Marcar todas como conferidas'):issue.checked?'Reabrir':'Marcar como conferido','av-dismiss',()=>{
        const checked={...options.checked};
        for(const item of items){if(issue.checked)delete checked[item.id];else checked[item.id]=true;}
        saveReview({...options,checked});
      }));
      if(!many&&issue.fix&&window.vosN4Fix)buttons.append(button('Passar para '+issue.fix.label,'av-fix',()=>{
        try{window.vosN4Fix.move(issue.fix);refresh();}catch(e){alert(e.message);}
      }));
      const ai=window.vosIa?.acao(ship,items);if(ai)buttons.append(ai);
      buttons.append(button(issue.level==='error'?(many?'Corrigir a primeira →':'Corrigir lançamento →'):many?'Abrir a primeira →':'Abrir lançamento →','av-open',()=>openRow(ship,r,issue)));
      side.append(buttons);line.append(copy,side);return line;
    }
    draw();page.append(renderOverview(model,final));
  }
  function refresh(){
    clearTimeout(debounce);
    const ctx=window.getGangPhraseContext(),ships=engine.fleet();
    const ship=shipById(page.hidden?ctx?.id:selectedId)||shipById(picker.value)||ships[0];
    if(!ship){
      badge.hidden=true;
      if(!page.hidden)page.replaceChildren(heading('Conferência','Cadastre um navio para conferir a operação.'),button('Ir para Navios','av-primary',()=>$('nav-ships').click()));
      return;
    }
    const model=engine.analyze(ship,schedule(),final&&!page.hidden);
    // O contador do menu soma todos os períodos: não some ao trocar de escala.
    const slots=engine.periods(ship,schedule()),total=slots.reduce((n,p)=>n+p.errors+p.warnings,0);
    badge.textContent=total;badge.hidden=!total;
    badge.title=ship.name+' · '+plural(total,'pendência','pendências')+' em todos os períodos';
    if(!page.hidden){
      picker.value=selectedId=ship.id;
      window.dispatchEvent(new CustomEvent('vos-analysis-ship',{detail:ship.id}));
      render(ship,model,slots);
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
      if(view==='ships')returning=null;
      if(view==='ships')picker.value=window.getGangPhraseContext()?.id||picker.value;
      queue();
    }
  });
  picker.addEventListener('change',()=>{
    if(page.hidden)return;
    selectedId=picker.value;filter='all';gangFilter=0;final=false;refresh();
  });
  $('phrase-date').addEventListener('change',()=>{if(!page.hidden)refresh();});
  $('phrase-shifts').addEventListener('click',()=>{if(!page.hidden)refresh();});
  // A primeira análise roda antes de gang-hours.js carregar; refaz com os operadores.
  window.addEventListener('load',()=>{engine.invalidate();refresh();});
  refresh();
})();
