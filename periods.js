(()=>{
  'use strict';
  const {el}=window.vosAssistant,E=window.vosExcel,R=window.vosRecords;
  const schedule=document.querySelector('.phrase-schedule');
  const top=el('div','','period-tools'),list=el('div','','period-list');
  list.setAttribute('role','group');
  list.setAttribute('aria-label','Períodos do terno');
  const total=el('strong'),add=el('button','+ Adicionar período'),notice=el('span');
  add.type='button';notice.setAttribute('role','status');
  top.append(notice,add);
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
    const sources=[key,'vos-hourly-phrases-v1','vos-valores-excel-v1','vos-n4-moves-v1','vos-calculation-basis-v1','vos-minutos-v1','vos-equipment-timeline-v1','vos-auto-ships-v1'];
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
  function open(t){
    const p=period(t);
    R.switchHour(p.date,p.shift,0);
    top.scrollIntoView?.({block:'nearest'});
  }
  let signature='';
  function render(states){
    const ctx=window.getGangPhraseContext(),panel=document.querySelector('.phrase-panel .excel-panel');
    if(!ctx||!states||!panel)return;
    if(!top.isConnected){
      schedule.querySelector('.sheet-live').before(top);
      const strip=el('div','','period-strip');
      schedule.after(strip);strip.append(list,window.vosMph.panel);
      strip.after(window.gangHours.bar);
    }
    const key=storage+JSON.stringify([ctx.id,ctx.gang]),now=stamp(window.getVosSchedule());
    const history=previous(ctx,now,key);
    const items=new Map(history.items);items.set(now,sum(states));
    const times=[...items.keys()].sort((a,b)=>a-b);
    window.gangHours.render(ctx);
    window.vosMph.render(ctx,times,items,now,history.others.map(p=>({...p,adjust:window.gangHours.adjust(p.key)})));
    const ship=window.vosAssistant.ship();
    const sig=JSON.stringify([key,now,ship?.vos?.requests,ship?.vos?.start,times.map(t=>{
      const {load,disch,delay,hours}=items.get(t);
      return [t,load,disch,delay,hours];
    })]);
    if(sig===signature)return;
    signature=sig;
    const all={load:0,disch:0,delay:0};
    const changed=list.dataset.period!==String(now);
    list.dataset.period=now;
    const offset=list.scrollLeft;
    list.replaceChildren();notice.textContent='';
    times.forEach((t,i)=>{
      const stats=items.get(t);
      const req=window.vosStatement.requested({...ctx,...period(t)},!!stats.hours,ship);
      if(req)for(const k in all)all[k]+=stats[k];
      const current=t===now;
      const row=el(current?'div':'button','','period-line');
      const p=period(t),date=p.date.split('-').reverse().join('/');
      const range=pad(p.shift)+':00 – '+pad(p.shift+6)+':00';
      const progress=el('small',stats.hours+'/6 h');
      progress.style.setProperty('--filled',stats.hours/6*100+'%');
      const num=1+(t-(ship?.vos?.start??times[0]))/21600000;
      row.append(el('strong',num>0&&num<=16?num+'º período':'Fora do VOS'),el('time',date),el('b',range),progress,el('span',amount(stats)));
      row.classList.toggle('no-request',!req);
      row.title=label(p)+' · '+amount(stats);
      if(current)row.setAttribute('aria-current','true');
      else{row.type='button';row.onclick=()=>open(t);}
      list.append(row);
    });
    list.scrollLeft=offset;
    if(changed){
      const selected=list.querySelector('[aria-current]');
      const diff=selected.getBoundingClientRect().left-list.getBoundingClientRect().left;
      if(diff<0||diff+selected.offsetWidth>list.clientWidth)list.scrollLeft+=diff;
    }
    total.textContent='Total do '+ctx.gang+'º terno · '+amount(all);
    const next=times.at(-1)+6*3600000;
    add.title='Adicionar '+label(period(next));
    add.onclick=()=>{
      const saved=read(key);
      saved[now]=true;saved[next]=true;
      try{localStorage.setItem(key,JSON.stringify(saved));}
      catch{notice.textContent='Não foi possível salvar o período.';return;}
      open(next);
    };
  }
  window.addEventListener('vos-progress-updated',e=>render(e.detail?.states));
})();
