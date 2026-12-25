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
  const footer=el('button','','period-plus'),collapsed=new Set(),remember=new Map();
  footer.type='button';
  let signature='',last='',editing='',jumpTo='';
  function open(t,index,field){
    const p=period(t);
    jumpTo=String(t);
    R.switchHour(p.date,p.shift,index??remember.get(editing+'@'+t)??0);
    jumpTo='';
    if(!field)return;
    const hour=window.getVosSchedule().hour;
    const control=field==='REQ'?live.querySelector('.req-select'):live.querySelector('.sheet-value[data-row="'+hour+'"][data-field="'+field+'"] :is(select,input)');
    if(control){control.focus({preventScroll:true});control.select?.();}
    else if(field==='CHANGE')window.vosStatement.change();
    else window.vosPeriodSheet.select(hour,field);
  }
  function preview(t,slot,states,req){
    const frame=el('div','','period-preview'),grid=el('div','','period-matrix');
    const {lines,summary}=window.vosPeriodSheet.sheetData(states,slot,req);
    const fields=Array.from(live.querySelectorAll('.sheet-label'),n=>n.dataset.field);
    const number=k=>['LOAD','DISCH','HCM','GBM','HLL'].includes(k);
    const fmt=(k,v)=>v==null?'':number(k)?v:E.format(v);
    for(const k of fields)grid.append(el('b',k));
    states.forEach((r,hour)=>{
      const {adjust,qty,gut}=lines[hour],row=el('button','','period-hour');
      row.type='button';row.style.gridRow=String(hour+2);
      const hh=pad(slot.shift+hour)+'×'+pad(slot.shift+hour+1);
      row.setAttribute('aria-label','Editar '+hh+' · '+label(slot));
      const text={HORA:hh,REQ:'',CRANE:r.equipment?.replace(/(\d+)$/,' $1')||'—',DRIVER:window.gangHours.driverAt({...slot,hour})||'—',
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
  let visibleTimes=[],asking;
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
      const closed=collapsed.has(id);
      section.classList.toggle('period-closed',closed);
      fold.textContent=closed?'+':'−';
      fold.title=(closed?'Expandir ':'Minimizar ')+name;
      fold.setAttribute('aria-label',fold.title);
      fold.setAttribute('aria-expanded',String(!closed));
    }
    fold.onclick=()=>{if(collapsed.has(id))collapsed.delete(id);else collapsed.add(id);sync();};
    sync();bar.append(fold,line);
    if(active&&!back.hidden){
      const jump=el('button','Observações ↓','period-jump');
      jump.type='button';
      jump.onclick=()=>{
        const editor=document.getElementById('phrase-result');
        editor.focus({preventScroll:true});editor.scrollIntoView?.({block:'center'});
      };
      bar.append(jump);
    }
    const trash=window.vosAssistant.btn('',()=>requestRemoval(t,name,bar),'period-delete');
    trash.title='Excluir '+name+' · '+label(p);
    trash.setAttribute('aria-label',trash.title);
    trash.innerHTML='<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7m4-7v7"/></svg>';
    bar.append(trash);
    return bar;
  }
  function render(states){
    const ctx=window.getGangPhraseContext(),panel=document.querySelector('.phrase-panel .excel-panel');
    if(!ctx||!states||!panel)return;
    if(!list.isConnected){
      const strip=el('div','','period-strip');
      schedule.after(strip);strip.append(window.vosMph.panel);
      const scroll=panel.querySelector('.sheet-scroll'),copy=panel.querySelector('.sheet-copy-bar');
      (copy||scroll).before(list);
      list.className='period-stack';
      list.append(before,live,after,footer,notice);
      document.querySelector('.sheet-remarks strong').after(back);
      live.append(title);if(copy)live.append(copy);live.append(scroll);
      strip.after(window.gangHours.bar);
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
    before.replaceChildren();after.replaceChildren();notice.textContent='';
    times.forEach(t=>{
      const stats=items.get(t),slot={...ctx,...period(t)};
      const req=window.vosStatement.requested(slot,!!stats.hours,ship);
      if(req)for(const k in all)all[k]+=stats[k];
      const num=1+(t-(ship?.vos?.start??times[0]))/21600000;
      const name=num>0&&num<=16?num+'º período':'Fora do VOS';
      if(t===now){title.replaceChildren(header(live,t,true,stats,name));return;}
      const section=el('section','','period-past');
      section.append(header(section,t,false,stats,name),preview(t,slot,stats.mph,req));
      (t<now?before:after).append(section);
      const frame=section.lastChild;frame.dataset.time=t;
      frame.scrollLeft=offsets.get(String(t))||0;
    });
    total.textContent='Total do '+ctx.gang+'º terno · '+amount(all);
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
  // Troca de período: a grade e a lista de períodos mudam no mesmo quadro. A grade
  // aparece onde estava o período clicado (ou fica onde estava) e os outros
  // períodos deslizam até a nova posição, sem salto.
  function positions(){
    const map=new Map();
    for(const sec of list.querySelectorAll('.period-past')){
      const t=sec.querySelector('.period-preview')?.dataset.time;
      if(t)map.set(t,sec.getBoundingClientRect().top);
    }
    const old=last.split('@')[1];
    if(old)map.set('live:'+old,live.getBoundingClientRect().top);
    return map;
  }
  // Blocos acima (MPH, faixas de status) ainda podem mudar de altura nos quadros
  // seguintes: mantém a grade no lugar por meio segundo, corrigindo antes de pintar.
  const calm=window.matchMedia?.('(prefers-reduced-motion: reduce)');
  let holds=0;
  function holdAt(anchor){
    if(!deferPaint)return;
    const until=performance.now()+500;let stop=false,frames=0;
    // A ancoragem de rolagem do navegador brigaria com esta correção: fica desligada só agora.
    const root=document.documentElement;root.style.overflowAnchor='none';holds++;
    const cancel=()=>{stop=true;};
    for(const ev of ['wheel','touchstart','keydown','mousedown'])window.addEventListener(ev,cancel,{once:true,passive:true});
    (function hold(){
      // Meio segundo e pelo menos 20 quadros (em aba lenta os quadros espaçam).
      if(stop||performance.now()>until&&++frames>20){if(!--holds)root.style.overflowAnchor='';return;}
      const drift=live.getBoundingClientRect().top-anchor;
      if(Math.abs(drift)>0.5)window.scrollBy(0,drift);
      requestAnimationFrame(hold);
    })();
  }
  // Troca de terno: a grade fica onde está enquanto o conteúdo acima se ajusta.
  // A posição é lida no clique (antes de a troca mexer no layout) e usada no evento.
  let pressed=null;
  document.addEventListener('pointerdown',()=>{if(list.isConnected&&live.offsetParent)pressed={top:live.getBoundingClientRect().top,at:performance.now()};},true);
  document.addEventListener('keydown',e=>{if(e.altKey&&list.isConnected&&live.offsetParent)pressed={top:live.getBoundingClientRect().top,at:performance.now()};},true);
  window.addEventListener('vos-context',()=>{
    if(!list.isConnected||!live.offsetParent)return;
    const top=pressed&&performance.now()-pressed.at<1500?pressed.top:live.getBoundingClientRect().top;pressed=null;
    if(top>-200&&top<innerHeight)holdAt(top);
    if(deferPaint&&!calm?.matches&&typeof live.animate==='function')
      for(const n of [live.querySelector('.sheet-scroll'),before,after])n?.animate([{opacity:.45},{opacity:1}],{duration:180,easing:'cubic-bezier(.2,.7,.2,1)'});
  });
  function settle(before,states){
    const now=String(stamp(window.getVosSchedule()));
    // Clique num período: a grade aparece onde ele estava. Teclado ou escala: fica onde está.
    const anchor=(jumpTo===now?before.get(now):null)??before.get('live:'+last.split('@')[1]);
    const oldLive=last.split('@')[1];
    render(states);
    // Libera as alturas reservadas da escala anterior antes de medir (motion.js).
    window.vosStableLayout?.check();
    if(!deferPaint||anchor==null)return;
    const delta=live.getBoundingClientRect().top-anchor;
    if(Math.abs(delta)>1)window.scrollBy(0,delta);
    holdAt(anchor);
    if(calm?.matches||typeof live.animate!=='function')return;
    const ease='cubic-bezier(.2,.7,.2,1)';
    for(const sec of list.querySelectorAll('.period-past')){
      const t=sec.querySelector('.period-preview')?.dataset.time;
      const from=t===oldLive?before.get('live:'+oldLive):before.get(t);
      if(from==null)continue;
      const dy=from-sec.getBoundingClientRect().top;
      if(Math.abs(dy)<2)continue;
      sec.animate([{transform:'translateY('+dy+'px)',opacity:t===oldLive?.4:1},{transform:'none',opacity:1}],{duration:220,easing:ease});
    }
    live.querySelector('.sheet-scroll')?.animate([{opacity:.35},{opacity:1}],{duration:200,easing:ease});
    live.querySelector('.period-head')?.animate([{opacity:.5},{opacity:1}],{duration:160,easing:ease});
  }
  function queueRender(states){
    const ctx=window.getGangPhraseContext();
    const nowKey=ctx&&storage+JSON.stringify([ctx.id,ctx.gang])+'@'+stamp(window.getVosSchedule());
    if(list.isConnected&&last&&nowKey&&nowKey!==last&&last.split('@')[0]===nowKey.split('@')[0]){
      if(frame&&typeof cancelAnimationFrame==='function')cancelAnimationFrame(frame);frame=0;pendingStates=null;
      settle(positions(),states);return;
    }
    if(!deferPaint||!list.isConnected||document.hidden){render(states);return;}
    pendingStates=states;
    if(frame)return;
    frame=requestAnimationFrame(()=>setTimeout(()=>{frame=0;const next=pendingStates;pendingStates=null;render(next);},0));
  }
  window.addEventListener('vos-progress-updated',e=>queueRender(e.detail?.states));
})();
