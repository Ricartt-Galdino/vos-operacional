(()=>{
  'use strict';
  const {el}=window.vosAssistant,E=window.vosExcel,R=window.vosRecords;
  const schedule=document.querySelector('.phrase-schedule');
  const list=el('div','','period-list');
  list.setAttribute('role','group');
  list.setAttribute('aria-label','Períodos do terno');
  const total=el('strong'),notice=el('span');
  notice.setAttribute('role','status');
  total.className='period-aggregate';
  document.querySelector('.occurrence-summary').before(total);
  const pad=n=>String(n%24).padStart(2,'0');
  const label=p=>p.date.split('-').reverse().join('/')+' · '+pad(p.shift)+'00 x '+pad(p.shift+6)+'00';
  const stamp=p=>Date.parse(p.date+'T00:00:00Z')+p.shift*3600000;
  const period=t=>({date:new Date(t).toISOString().slice(0,10),shift:new Date(t).getUTCHours()});
  const storage='vos-periods-v1:';
  function read(k){try{return JSON.parse(localStorage.getItem(k)||'{}')||{};}catch{return {};}}
  function sum(rows){
    const stats={load:0,disch:0,delay:0,hours:0};
    for(const row of rows){
      stats.load+=row.values.LOAD||0;stats.disch+=row.values.DISCH||0;
      for(const code of E.copyFields.stops)stats.delay+=row.minutes[code]||0;
      if(row.hasData)stats.hours++;
    }
    stats.mph=rows;
    return stats;
  }
  const amount=s=>'Carga '+s.load+' · Descarga '+s.disch+' · Paradas '+E.format(s.delay);
  let cache;
  function previous(ctx,time,key){
    const sources=[key,'vos-hourly-phrases-v1','vos-valores-excel-v1','vos-n4-moves-v1','vos-calculation-basis-v1','vos-minutos-v1','vos-equipment-timeline-v1','vos-auto-ships-v1','vos-gang-hours-v1:'+JSON.stringify([ctx.id,ctx.gang])];
    const raw=sources.map(k=>localStorage.getItem(k));
    if(cache?.key===key&&cache.time===time&&raw.every((v,i)=>v===cache.raw[i]))return cache;
    const others=[],ship=window.vosAssistant.ship();
    const slots=new Set(Object.keys(read(key)).map(Number).filter(t=>Number.isFinite(t)&&Math.abs(t)<8640000000000000));
    const texts=R.texts(),values=read(sources[2]),events=read(sources[3]);
    const changes=Object.entries(read(sources[4])).filter(([,b])=>b?.mph?.change).map(([k])=>k);
    for(const k of new Set([...Object.keys(texts),...Object.keys(values),...Object.keys(events),...changes])){
      if(!texts[k]?.trim?.()&&!Object.keys(values[k]||{}).length&&!events[k]?.length&&!E.mphData(k)?.change)continue;
      let tuple;
      try{tuple=JSON.parse(k);}catch{continue;}
      if(!Array.isArray(tuple))continue;
      const [id,gang,date,shift]=tuple;
      if(id!==ctx.id||!window.vosAnalysis.decodeKey(k))continue;
      if(gang!==ctx.gang){
        const text=texts[k]||'',base={id,gang,equipment:ship?.equipment?.[gang-1]||''};
        const row=E.snapshot(base,k,text,R.summarizeOccurrences(text),true);
        if(row.hasData)others.push({row,key:k,date,shift,gang});
        continue;
      }
      const t=stamp({date,shift});
      if(Number.isFinite(t))slots.add(t);
    }
    for(const t of window.vosStatement.slots(ship,ctx.gang))slots.add(t);
    slots.delete(time);
    const items=new Map();
    for(const t of slots){
      const {date,shift}=period(t);
      const rows=Array.from({length:6},(_,i)=>{
        const k=JSON.stringify([ctx.id,ctx.gang,date,shift,i]),text=texts[k]||'';
        return E.snapshot(ctx,k,text,R.summarizeOccurrences(text),true);
      });
      items.set(t,sum(rows));
    }
    cache={key,time,raw,items,others};return cache;
  }
  const before=el('div'),after=el('div'),live=el('section','','period-active'),title=el('div');
  const back=el('button','↑ Voltar à grade','period-jump');
  back.type='button';
  back.onclick=()=>{
    if(live.classList.contains('period-closed'))live.querySelector('.period-fold').click();
    live.scrollIntoView?.({block:'center'});
    document.querySelector('#phrase-hours [aria-pressed=true]')?.focus({preventScroll:true});
  };
  const footer=el('button','','period-plus'),collapsed=new Map(),remember=new Map();
  // Só o período em edição abre sozinho: a grade fica à vista sem rolar. O botão
  // "Mostrar todos" abre os demais e a escolha vale para as próximas visitas.
  const showPast=()=>!!window.vosUi?.get('past');
  const isClosed=(id,active)=>collapsed.has(id)?collapsed.get(id):!active&&!showPast();
  const tools=el('div','','period-tools-bar'),sumText=el('span'),key=el('span','','sheet-key'),toggleAll=el('button');
  toggleAll.type='button';
  toggleAll.onclick=()=>morph(()=>{collapsed.clear();window.vosUi?.set('past',!showPast());signature='';render(lastStates);});
  for(const [cls,text] of [['key-manual','Digitado'],['key-calc','Calculado']]){const item=el('span');item.append(el('i','',cls),document.createTextNode(text));key.append(item);}
  tools.append(sumText,key,toggleAll);
  footer.type='button';
  let signature='',last='',editing='',lastStates=null;
  function open(t,index,field){
    const p=period(t);
    R.switchHour(p.date,p.shift,index??remember.get(editing+'@'+t)??0);
    if(!field)return;
    const hour=window.getVosSchedule().hour;
    const control=field==='REQ'?live.querySelector('.req-select'):live.querySelector('.sheet-value[data-row="'+hour+'"][data-field="'+field+'"] :is(select,input)');
    if(control){control.focus({preventScroll:true});control.select?.();}
    else if(field==='CHANGE')window.vosStatement.change();
    else window.vosPeriodSheet.select(hour,field);
  }
  function preview(t,slot,states,req,{lines,summary}){
    const frame=el('div','','period-preview'),grid=el('div','','period-matrix');
    const fields=Array.from(live.querySelectorAll('.sheet-label'),n=>n.dataset.field);
    const number=k=>['LOAD','DISCH','HCM','GBM','HLL'].includes(k);
    const fmt=(k,v)=>v==null?'':number(k)?v:E.format(v);
    for(const k of fields)grid.append(el('b',k));
    states.forEach((r,hour)=>{
      const {adjust,qty,gut}=lines[hour],row=el('button','','period-hour');
      row.type='button';row.style.gridRow=String(hour+2);
      const hh=pad(slot.shift+hour)+'×'+pad(slot.shift+hour+1);
      row.setAttribute('aria-label','Editar '+hh+' · '+label(slot));
      const text={HORA:hh,REQ:'',CRANE:E.shownEquipment(window.vosAnalysis.keyOf({...slot,hour}),r).replace(/(\d+)$/,' $1')||'—',DRIVER:window.gangHours.driverAt({...slot,hour})||'—',
        CHANGE:adjust.change||'',GUT:gut?E.format(gut):'',TOTAL:r.hasData?E.format(qty):''};
      for(const k of fields){
        const missing=r.invalid.includes(k)||r.missingTimes.includes(k);
        const cell=el('span',text[k]??(missing?'!':fmt(k,r.values[k]??r.minutes[k])));
        cell.dataset.col=k;cell.title=hh+' · '+(E.descriptions[k]||k)+' · '+cell.textContent;
        row.append(cell);
      }
      row.onclick=e=>open(t,hour,e.target.dataset.col||'HORA');
      grid.append(row);
    });
    const request=el('button',req?'REQUESTED':'NOT REQUESTED','period-req');
    request.type='button';request.onclick=()=>open(t,0,'REQ');grid.append(request);
    const sum=el('strong','Total da escala');sum.style.gridColumn='1 / 5';grid.append(sum);
    for(const k of fields.slice(4))grid.append(el('strong',req?fmt(k,summary[k])||'—':'—'));
    frame.append(grid);
    return frame;
  }
  const hourMs=3600000;
  function removal(ctx,t){
    const ship=window.vosAssistant.ship(),p=period(t),group=JSON.stringify([ctx.id,ctx.gang]);
    const requestKey=ctx.gang+'/'+p.date+'/'+p.shift;
    const stores=new Map();
    function get(key){
      const raw=localStorage.getItem(key),value=JSON.parse(raw||'{}');
      stores.set(key,{raw,value,original:JSON.stringify(value)});
      return value;
    }
    const slots=get(storage+group),texts=get('vos-hourly-phrases-v1'),values=get('vos-valores-excel-v1');
    const bases=get('vos-calculation-basis-v1'),events=get('vos-n4-moves-v1'),tracking=get('vos-lancamentos-v1');
    const times=get('vos-equipment-timeline-v1'),gang=get('vos-gang-hours-v1:'+group);
    const analysis=get('vos-analysis-v1')[ctx.id],windows=analysis?.windows?.[p.date+'@'+p.shift];
    const requests={...ship.vos?.requests},hasRequest=Object.hasOwn(requests,requestKey);
    let filled=!!requests[requestKey]||!!windows?.[ctx.gang];
    delete requests[requestKey];
    if(windows)delete windows[ctx.gang];
    delete slots[t];
    for(let hour=0;hour<6;hour++){
      const key=window.vosAnalysis.keyOf({...ctx,...p,hour});
      if(texts[key]?.trim()||Object.keys(values[key]||{}).length||events[key]?.length||
        bases[key]?.imported||Object.keys(bases[key]?.mph||{}).length||tracking[key]||
        gang.cells?.[key]||gang.drivers?.[key]||analysis?.extra?.[key])filled=true;
      for(const obj of [texts,values,bases,events,tracking,gang.cells,gang.drivers,analysis?.extra])if(obj)delete obj[key];
    }
    const end=t+6*hourMs,timeline=times[group];
    if(timeline?.changes){
      const inside=timeline.changes.filter(c=>c.time>=t&&c.time<end);
      if(inside.length){
        if(inside.some(c=>!c.carry))filled=true;
        timeline.changes=timeline.changes.filter(c=>c.time<t||c.time>=end);
        // Preserve the equipment inherited by later hours.
        if(!timeline.changes.some(c=>c.time===end)){
          const lastChange=inside.sort((a,b)=>a.time-b.time).at(-1);
          timeline.changes.push({time:end,equipment:lastChange.equipment,carry:true});
          timeline.changes.sort((a,b)=>a.time-b.time);
        }
      }
    }
    const fleetVersion=localStorage.getItem('vos-auto-ships-v1');
    function commit(){
      if(fleetVersion!==localStorage.getItem('vos-auto-ships-v1')||[...stores].some(([k,v])=>localStorage.getItem(k)!==v.raw))
        throw Error('Os dados mudaram. Confira o período novamente.');
      const written=[];
      try{
        for(const [k,v] of stores){
          const next=JSON.stringify(v.value);
          if(next===v.original)continue;
          localStorage.setItem(k,next);written.push(k);
        }
        if(hasRequest&&!window.updateVosShip(ctx.id,{vos:{...ship.vos,requests}}))throw Error();
      }catch{
        for(const k of written.reverse())localStorage.setItem(k,stores.get(k).raw);
        throw Error('Não foi possível excluir. Confira o armazenamento e tente novamente.');
      }
      E.applyImport(values,bases,times);R.applyImport(texts);window.vosAnalysis.reloadSettings();
      window.dispatchEvent(new StorageEvent('storage',{key:'vos-lancamentos-v1'}));
    }
    return {filled,commit};
  }
  let visibleTimes=[],asking,drawn=new Map();
  function requestRemoval(t,name,bar){
    asking?.remove();
    const ctx=window.getGangPhraseContext(),now=stamp(window.getVosSchedule()),id=editing+'@'+t;
    const P=window.vosAssistant;
    let plan;
    try{plan=removal(ctx,t);}catch{P.notify('Não foi possível verificar os registros deste período.');return;}
    const remaining=visibleTimes.filter(v=>v!==t);
    const remove=()=>{
      asking?.remove();
      try{plan.commit();}catch(e){P.notify(e.message);return;}
      collapsed.delete(id);remember.delete(id);cache=null;signature='';
      if(now===t){
        const dest=remaining.filter(v=>v<t).at(-1)??remaining[0]??t;
        open(dest);
      }else{
        const s=window.getVosSchedule();R.switchHour(s.date,s.shift,s.hour);
      }
      window.dispatchEvent(new Event('vos-records-synced'));
      P.refresh();
      P.notify(remaining.length?name+' excluído · '+ctx.gang+'º terno':'Período limpo. A grade vazia fica disponível para começar.');
    };
    if(!plan.filled)return remove();
    asking=el('div','','period-confirm');
    asking.setAttribute('role','alert');
    const cancel=P.btn('Cancelar',()=>{asking.remove();bar.querySelector('.period-delete').focus();});
    asking.append(el('span','Excluir '+name+' de '+P.ship().name+' · '+ctx.gang+'º terno · '+label(period(t))+'? Os registros dessas 6 horas serão apagados.'),
      cancel,P.btn('Excluir período',remove,'period-erase'));
    bar.append(asking);cancel.focus({preventScroll:true});
    asking.onkeydown=e=>{if(e.key==='Escape')cancel.click();};
  }
  // Mudar a data ou a escala: leva as 6 horas inteiras (period-move.js).
  function requestMove(t,name,bar){
    asking?.remove();
    const P=window.vosAssistant,M=window.vosPeriodMove,ctx=window.getGangPhraseContext(),ship=P.ship();
    const from=period(t),others=M.gangsAt(ship,t).filter(g=>g!==ctx.gang);
    asking=el('form','','period-confirm period-move-box');
    const date=el('input'),shift=el('select'),all=el('input'),info=el('small'),go=P.btn('Mudar data',()=>{},'period-go');
    date.type='date';date.value=from.date;date.required=true;
    for(const n of [7,13,19,1])shift.append(new Option(pad(n)+':00 – '+pad(n+6)+':00',n));
    shift.value=from.shift;all.type='checkbox';all.checked=others.length>0;go.type='submit';info.setAttribute('role','status');
    const fields=el('div','','period-move-fields');fields.append(P.label('Nova data',date),P.label('Escala',shift));
    if(others.length){const line=el('label','','period-move-all');line.append(all,'Levar também '+others.map(g=>g+'º').join(', ')+' terno'+(others.length>1?'s':''));fields.append(line);}
    const gangs=()=>all.checked?[ctx.gang,...others]:[ctx.gang],target=()=>stamp({date:date.value,shift:+shift.value});
    const check=()=>{
      const to=target(),stop=M.problem(ship,gangs(),t,to);
      go.disabled=!!stop;
      info.textContent=stop||'Leva valores, observações, guindaste e operador das 6 horas para '+label(period(to))+'.';
    };
    date.oninput=shift.onchange=all.onchange=check;
    const cancel=P.btn('Cancelar',()=>{asking.remove();bar.querySelector('.period-move').focus();});
    asking.append(el('strong','Mudar a data do '+name),fields,info,cancel,go);
    asking.onkeydown=e=>{if(e.key==='Escape'){e.preventDefault();cancel.click();}};
    asking.onsubmit=e=>{
      e.preventDefault();
      const to=target(),list=gangs(),hour=window.getVosSchedule().hour,id=editing+'@'+t;
      try{M.move(ship.id,list,t,to);}catch(error){info.textContent=error.message;return;}
      asking.remove();collapsed.delete(id);remember.delete(id);cache=null;signature='';
      const p=period(to);R.switchHour(p.date,p.shift,hour);
      window.dispatchEvent(new Event('vos-records-synced'));window.dispatchEvent(new Event('vos-equipment-updated'));P.refresh();
      const done=list.map(g=>g+'º').join(', ')+' terno'+(list.length>1?'s':'')+' · agora em '+label(p)+' · Ctrl+Z desfaz';
      P.notify(done);
      window.vosLink?.describe?.(ship.id).then(link=>{if(link)P.notify(done+'. A planilha '+link.name+' foi guardada com a data antiga: confira em Planilha VOS antes de salvar.');}).catch(()=>{});
    };
    bar.append(asking);check();date.focus({preventScroll:true});
  }
  function header(section,t,active,stats,name){
    const id=editing+'@'+t,p=period(t);
    const bar=el('div','','period-head'),fold=el('button','','period-fold');
    const line=el(active?'div':'button','','period-line');
    if(active)line.setAttribute('aria-current','true');
    else{line.type='button';line.onclick=()=>open(t);}
    line.append(el('strong',name),el('b',pad(p.shift)+':00 – '+pad(p.shift+6)+':00'),
      el('time',p.date.split('-').reverse().join('/')),el('span',amount(stats)),
      el('small',stats.hours+'/6 h'),el('em',active?'Em edição':'Editar'));
    fold.type='button';
    function sync(){
      const closed=isClosed(id,active);
      section.classList.toggle('period-closed',closed);
      fold.textContent=closed?'+':'−';
      fold.title=(closed?'Expandir ':'Minimizar ')+name;
      fold.setAttribute('aria-label',fold.title);
      fold.setAttribute('aria-expanded',String(!closed));
    }
    fold.onclick=()=>morph(()=>{collapsed.set(id,!isClosed(id,active));sync();});
    sync();bar.sync=sync;bar.append(fold,line);
    if(active&&!back.hidden){
      const jump=el('button','Observações ↓','period-jump');
      jump.type='button';
      jump.onclick=()=>{
        const editor=document.getElementById('phrase-result');
        editor.focus({preventScroll:true});editor.scrollIntoView?.({block:'center'});
      };
      bar.append(jump);
    }
    if(stats.hours){
      const shift=window.vosAssistant.btn('',()=>requestMove(t,name,bar),'period-move');
      shift.title='Mudar a data do '+name+' · '+label(p);shift.setAttribute('aria-label',shift.title);
      shift.innerHTML='<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 2v4M16 2v4M3 10h18M21 11V6a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h7M15 18h7m-3-3 3 3-3 3"/></svg>';
      bar.append(shift);
    }
    const trash=window.vosAssistant.btn('',()=>requestRemoval(t,name,bar),'period-delete');
    trash.title='Excluir '+name+' · '+label(p);
    trash.setAttribute('aria-label',trash.title);
    trash.innerHTML='<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7m4-7v7"/></svg>';
    bar.append(trash);
    return bar;
  }
  // O navio, as ferramentas e os indicadores ficam presos no topo (interface.css, seção 5).
  // Cada faixa para logo abaixo da anterior, com a altura que ela tem de verdade.
  function pinTop(strip){
    const panel=strip.closest('.phrase-panel');
    if(!panel||typeof ResizeObserver!=='function')return;
    const nav=panel.querySelector('.book-nav'),bar=window.gangHours.bar;
    const measure=()=>{
      for(const [name,n] of [['--pin-nav',nav],['--pin-bar',bar],['--pin-strip',strip]])if(n?.offsetHeight)panel.style.setProperty(name,n.offsetHeight+'px');
    };
    const watch=new ResizeObserver(measure);
    for(const n of [nav,bar,strip])if(n)watch.observe(n);
    measure();
  }
  function render(states){
    const ctx=window.getGangPhraseContext(),panel=document.querySelector('.phrase-panel .excel-panel');
    if(!ctx||!states||!panel)return;
    lastStates=states;
    if(!list.isConnected){
      const strip=el('div','','period-strip');
      schedule.after(strip);strip.append(window.vosMph.panel);
      const scroll=panel.querySelector('.sheet-scroll'),copy=panel.querySelector('.sheet-copy-bar');
      (copy||scroll).before(list);
      list.className='period-stack';
      list.append(tools,before,live,after,footer,notice);
      document.querySelector('.sheet-remarks strong').after(back);
      live.append(title);if(copy)live.append(copy);live.append(scroll);
      strip.after(window.gangHours.bar);
      pinTop(strip);
    }
    const key=storage+JSON.stringify([ctx.id,ctx.gang]),now=stamp(window.getVosSchedule());
    const history=previous(ctx,now,key);
    const items=new Map(history.items);items.set(now,sum(states));
    const times=[...items.keys()].sort((a,b)=>a-b);
    window.gangHours.render(ctx);
    window.vosMph.render(ctx,times,items,now,history.others.map(p=>({...p,adjust:window.gangHours.adjust(p.key)})));
    const ship=window.vosAssistant.ship();
    visibleTimes=times;
    back.hidden=times.length<2;
    editing=key;
    remember.set(key+'@'+now,window.getVosSchedule().hour);
    if(last!==key+'@'+now){last=key+'@'+now;collapsed.delete(last);}
    const sig=JSON.stringify([key,now,history.raw.at(-1),[...history.items],ship?.vos?.requests,ship?.vos?.start,times.map(t=>{
      const {load,disch,delay,hours}=items.get(t);
      return [t,load,disch,delay,hours];
    })]);
    if(sig===signature)return;
    signature=sig;
    const all={load:0,disch:0,delay:0};
    const offsets=new Map([...list.querySelectorAll('.period-preview')].map(e=>[e.dataset.time,e.scrollLeft]));
    asking?.remove();
    before.replaceChildren();after.replaceChildren();notice.textContent='';
    const pool=drawn;drawn=new Map();
    times.forEach(t=>{
      const stats=items.get(t),slot={...ctx,...period(t)};
      const req=window.vosStatement.requested(slot,!!stats.hours,ship);
      if(req)for(const k in all)all[k]+=stats[k];
      const num=1+(t-(ship?.vos?.start??times[0]))/21600000;
      const name=num>0&&num<=16?num+'º período':'Fora do VOS';
      if(t===now){title.replaceChildren(header(live,t,true,stats,name));return;}
      // Período sem mudança reaproveita o que já está desenhado.
      const data=window.vosPeriodSheet.sheetData(stats.mph,slot,req);
      const mark=JSON.stringify([key,name,req,stats,data,stats.mph.map((_,hour)=>window.gangHours.driverAt({...slot,hour})||'')]);
      let section=pool.get(t)?.mark===mark?pool.get(t).section:null;
      if(section)section.firstChild.sync();
      else{
        section=el('section','','period-past');
        section.append(header(section,t,false,stats,name),preview(t,slot,stats.mph,req,data));
      }
      drawn.set(t,{mark,section});
      (t<now?before:after).append(section);
      const frame=section.lastChild;frame.dataset.time=t;
      frame.scrollLeft=offsets.get(String(t))||0;
    });
    total.textContent='Total do '+ctx.gang+'º terno · '+amount(all);
    sumText.textContent=times.length+(times.length===1?' período':' períodos')+' · '+amount(all);
    toggleAll.hidden=times.length<2;
    toggleAll.textContent=showPast()?'Recolher os outros períodos':'Mostrar todos os períodos';
    toggleAll.setAttribute('aria-pressed',String(showPast()));
    const next=times.at(-1)+6*3600000;
    footer.title='Adicionar '+label(period(next));
    footer.textContent='+ Adicionar período · '+label(period(next));
    footer.onclick=()=>{
      const saved=read(key);
      saved[now]=true;saved[next]=true;
      try{localStorage.setItem(key,JSON.stringify(saved));}
      catch{notice.textContent='Não foi possível salvar o período.';return;}
      open(next);
    };
  }
  // O gráfico de MPH e o histórico de períodos são redesenhados logo depois de a
  // tela mostrar a nova linha, para o clique responder na hora. Cliques seguidos
  // desenham só o último estado. A primeira montagem continua imediata.
  const deferPaint=typeof requestAnimationFrame==='function'&&!/jsdom/i.test(navigator.userAgent||'');
  let pendingStates=null,frame=0;
  // ---- Movimento contínuo ao trocar de período, de terno ou ao recolher ----
  // O layout novo é aplicado de uma vez; cada bloco parte de onde estava na tela e
  // desliza até o lugar novo (transform), enquanto o período que abre se revela e o
  // que fecha se recolhe (clip-path) no mesmo ritmo. Nada salta e nada é digitável
  // com atraso: os campos já estão prontos desde o primeiro quadro.
  const calm=window.matchMedia?.('(prefers-reduced-motion: reduce)');
  const EASE='cubic-bezier(.3,.75,.25,1)',TIME=280;
  const fluid=()=>deferPaint&&!calm?.matches&&typeof live.animate==='function';
  const shown=n=>n.offsetHeight>0;
  const timeOf=sec=>sec===live?last.split('@')[1]:sec.querySelector('.period-preview')?.dataset.time;
  const sections=()=>[...before.children,...(live.isConnected?[live]:[]),...after.children];
  // Blocos que podem mudar de lugar: os do painel, os da lista e cada período.
  function movers(){
    const map=new Map(),panel=list.closest('.phrase-panel');
    if(!panel)return map;
    for(const n of [...panel.children,...list.parentElement.children,tools,footer])if(!n.contains(list)&&shown(n))map.set(n,n);
    for(const sec of sections()){const t=timeOf(sec);if(t)map.set('t'+t,sec);}
    return map;
  }
  const headOf=sec=>sec.firstElementChild?.offsetHeight||0;
  // Quanto do corpo do período está à mostra agora, inclusive no meio de um recolhimento.
  function bodyOf(n){
    const open=!n.classList.contains('period-closed'),full=open?n.offsetHeight-headOf(n):0;
    const inset=/^inset\(([^)]*)\)/.exec(getComputedStyle(n).clipPath||'')?.[1].split(' ').map(parseFloat);
    const bottom=inset?inset[2]??inset[0]:0;
    return open?Math.max(0,full-Math.max(0,bottom)):Math.max(0,-bottom>2?-bottom:0);
  }
  // Lê a posição visível agora, inclusive no meio de outro movimento.
  function snapshot(){
    const spots=new Map();
    for(const [k,n] of movers())spots.set(k,{top:n.getBoundingClientRect().top,body:typeof k==='string'?bodyOf(n):0});
    return {spots,live:'t'+last.split('@')[1],at:performance.now()};
  }
  let playing=[];
  function halt(){
    const old=playing;playing=[];
    for(const {a,end} of old){a.cancel();end?.();}
  }
  // Faixa livre da tela: abaixo do topo fixo e acima da borda de baixo.
  function viewTop(){
    const panel=list.closest('.phrase-panel');let end=0;
    for(const n of panel?.querySelectorAll(':scope>:is(.book-nav,.period-strip)')||[]){
      const css=getComputedStyle(n);
      if(css.position==='sticky')end=Math.max(end,(parseFloat(css.top)||0)+n.offsetHeight);
    }
    return end+8;
  }
  function settleScroll(was,row){
    const top=viewTop(),old=was.spots.get(was.live),box=live.getBoundingClientRect();
    let delta=0;
    if(old&&old.top+old.body<top){
      // A grade estava acima da vista (ex.: digitando nas observações): o que está à vista não se mexe.
      for(const [k,n] of movers()){
        const w=was.spots.get(k);
        if(w&&w.top>=top){delta=n.getBoundingClientRect().top-w.top;break;}
      }
    }else{
      if(row!=null){const now=document.querySelector('#phrase-hours [aria-pressed=true]');if(now)delta=now.getBoundingClientRect().top-row;}
      const a=box.top-delta,b=box.bottom-delta,end=innerHeight-10;
      if(b>end)delta+=Math.min(b-end,a-top);else if(a<top)delta-=top-a;
    }
    if(Math.abs(delta)>=1)window.scrollBy({top:delta,behavior:'instant'});
  }
  function morph(change,was=null,row=null,scroll=false){
    if(!fluid()||!list.isConnected){change();return;}
    was??=snapshot();
    const root=document.documentElement,anchor=root.style.overflowAnchor;root.style.overflowAnchor='none';
    halt();change();
    // Libera as alturas reservadas da escala anterior antes de medir (motion.js).
    window.vosStableLayout?.check();
    if(scroll)window.vosAssistant.settle?.(TIME+40);
    if(scroll)settleScroll(was,row);
    const next=[];
    for(const [k,n] of movers()){
      const top=n.getBoundingClientRect().top,w=was.spots.get(k);
      const open=!n.classList.contains('period-closed'),head=typeof k==='string'?headOf(n):0;
      next.push({k,n,w,dy:w?w.top-top:0,open,head,body:head&&open?n.offsetHeight-head:0});
    }
    const place=layoutTop();
    // Daqui em diante só escreve: nada volta a medir a página neste clique.
    const timing={duration:TIME,easing:EASE};
    for(const {k,n,w,dy,open,head,body} of next){
      const from={},to={};
      if(Math.abs(dy)>=1&&Math.abs(dy)<innerHeight*1.5){from.transform='translateY('+dy+'px)';to.transform='none';}
      let closing=false;
      if(typeof k==='string'){
        if(!w){from.opacity=0;to.opacity=1;}
        else if(open&&!(was.live===k&&k==='t'+last.split('@')[1])&&w.body<body-2){from.clipPath='inset(-2px -2px '+(body-w.body)+'px -2px)';to.clipPath='inset(-2px)';}
        else if(!open&&w.body){
          // Conteúdo do período que fecha: continua visível fora do fluxo até terminar de recolher.
          closing=true;n.style.setProperty('--corpo',w.body+'px');n.style.height=head+'px';n.classList.add('period-closing');
          from.clipPath='inset(-2px -2px '+(-w.body)+'px -2px)';to.clipPath='inset(-2px)';
        }
      }
      if(!Object.keys(from).length)continue;
      const a=n.animate([from,to],timing),end=closing?()=>{n.classList.remove('period-closing');n.style.height='';n.style.removeProperty('--corpo');}:null;
      if(end)a.onfinish=end;
      playing.push({a,end});
    }
    root.style.overflowAnchor=anchor;
    holdAt(place);
  }
  // Blocos acima (MPH, faixas de status) ainda podem mudar de altura nos quadros
  // seguintes: mantém a grade no lugar por meio segundo, corrigindo antes de pintar.
  // Usa a posição do layout, que não inclui o deslizamento em andamento.
  const layoutTop=()=>{let y=-window.scrollY;for(let n=live;n;n=n.offsetParent)y+=n.offsetTop;return y;};
  let holds=0;
  window.vosPeriodView={top:viewTop,release(){holds++;document.documentElement.style.overflowAnchor='';}};
  function holdAt(anchor){
    const until=performance.now()+500;let stop=false,frames=0;
    // A ancoragem de rolagem do navegador brigaria com esta correção: fica desligada só agora.
    const root=document.documentElement;root.style.overflowAnchor='none';const mine=++holds;
    const cancel=()=>{stop=true;};
    const events=['wheel','touchstart','keydown','mousedown'];
    for(const ev of events)window.addEventListener(ev,cancel,{once:true,passive:true});
    requestAnimationFrame(function hold(){
      // Meio segundo e pelo menos 20 quadros (em aba lenta os quadros espaçam).
      if(stop||mine!==holds||performance.now()>until&&++frames>20){
        for(const ev of events)window.removeEventListener(ev,cancel);
        if(mine===holds)root.style.overflowAnchor='';
        return;
      }
      const drift=layoutTop()-anchor;
      if(Math.abs(drift)>=1)window.scrollBy({top:drift,behavior:'instant'});
      requestAnimationFrame(hold);
    });
  }
  // Posições lidas no clique ou na tecla, antes de a troca mexer no layout.
  let pressed=null;
  const press=row=>{pressed=fluid()&&list.isConnected&&live.offsetParent?{...snapshot(),row}:null;};
  document.addEventListener('pointerdown',e=>{
    const hour=e.target.closest?.('.period-hour');
    press(hour?hour.getBoundingClientRect().top:null);
  },true);
  document.addEventListener('keydown',e=>{if(e.altKey)press(null);},true);
  function settle(states){
    const was=pressed&&performance.now()-pressed.at<1500?pressed:null;pressed=null;
    const gang=last.split('@')[0]!==gangKey();
    morph(()=>render(states),was,was?.row,true);
    // Terno novo: os valores mudam no lugar, com uma passagem curta.
    if(gang&&fluid())playing.push({a:live.querySelector('.sheet-scroll').animate([{opacity:.6},{opacity:1}],{duration:160,easing:'ease-out'})});
  }
  const gangKey=()=>{const ctx=window.getGangPhraseContext();return ctx?storage+JSON.stringify([ctx.id,ctx.gang]):'';};
  function queueRender(states){
    const nowKey=gangKey()&&gangKey()+'@'+stamp(window.getVosSchedule());
    if(list.isConnected&&live.offsetParent&&last&&nowKey&&nowKey!==last){
      if(frame&&typeof cancelAnimationFrame==='function')cancelAnimationFrame(frame);frame=0;pendingStates=null;
      settle(states);return;
    }
    if(!deferPaint||!list.isConnected||document.hidden){render(states);return;}
    pendingStates=states;
    if(frame)return;
    frame=requestAnimationFrame(()=>setTimeout(()=>{frame=0;const next=pendingStates;pendingStates=null;render(next);},0));
  }
  window.addEventListener('vos-progress-updated',e=>queueRender(e.detail?.states));
})();
