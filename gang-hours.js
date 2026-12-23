(()=>{
  'use strict';
  const A=window.vosAnalysis,E=window.vosExcel,{el,btn}=window.vosAssistant;
  const bar=el('div','','gang-hours'),drivers=el('datalist'),driver=el('input');
  drivers.id='gang-driver-options';
  driver.setAttribute('list',drivers.id);driver.placeholder='Selecionar ou digitar';driver.maxLength=64;
  driver.title='Desta hora até a próxima troca nesta escala';
  const field=(title,input)=>{const label=el('label',title);label.append(input);bar.append(label);};
  const DRIVERS = ['Anderson', 'André', 'Carlos', 'Denevaldo', 'Edemir', 'Edson', 'Evandro Toia', 'Gaya', 'Gilberto', 'Jefferson', 'João Augusto', 'João Odorico', 'Lisandro', 'Luciano Rocha', 'Mayckon', 'Paulo Teófilo', 'Pedro Paulo', 'Rodrigo', 'Ronan', 'Sidnei', 'Thiago', 'Valton', 'SINDICATO'];
  for(const name of DRIVERS)drivers.append(new Option(name,name));
  field('DRIVER',driver);bar.append(drivers);
  const first=el('input'),last=el('input');
  for(const input of [first,last])input.type='datetime-local';
  field('FIRST CNTR',first);field('LAST CNTR',last);
  const info=el('span');info.setAttribute('role','status');
  let active,dirty=false;
  first.oninput=last.oninput=()=>{dirty=true;info.textContent='Horários ainda não aplicados.';};
  const group=r=>JSON.stringify([r.id,r.gang]);
  const storage=r=>'vos-gang-hours-v1:'+group(r);
  const read=r=>{try{return JSON.parse(localStorage.getItem(storage(r)))||{};}catch{return {};}};
  const iso=t=>Number.isFinite(t)?new Date(t).toISOString().slice(0,16):'';
  const parse=input=>input.value?Date.parse(input.value+'Z'):null;
  function save(change){
    const r=active;
    try{localStorage.setItem(storage(r),JSON.stringify({...read(r),...change}));}
    catch{info.textContent='Erro ao salvar neste navegador.';return;}
    window.dispatchEvent(new Event('vos-rates-updated'));
    info.textContent='Salvo';
  }
  function adjust(key){
    const base=E.mphData(key)||{},r=A.decodeKey(key);
    if(!r)return base;
    const data=read(r);
    if(base.change&&Number.isFinite(base.changeMinute)){
      const time=A.stamp(r),when=base.changeMinute;
      const first=Object.hasOwn(data,'first')?data.first:base.first;
      const last=Object.hasOwn(data,'last')?data.last:base.last;
      const start=base.change==='ENTROU'?when:first>=time&&first<time+3600000?Math.round((first-time)/60000):0;
      const end=base.change==='SAIU'?when:base.change==='ENTROU'&&last>time&&last<=time+3600000?Math.round((last-time)/60000):60;
      return {...base,outside:start+60-end,share:base.change==='TROCA'?Math.max(0,when-start)/Math.max(1,60-start):1};
    }
    if(!Object.hasOwn(data,'first')||base.change||base.manualTime)return base;
    const start=A.stamp(r),end=start+3600000;
    const from=data.first>=start&&data.first<end?Math.round((data.first-start)/60000):0;
    const to=data.last>start&&data.last<=end?Math.round((end-data.last)/60000):0;
    const originalStart=base.first>=start&&base.first<end,originalEnd=base.last>start&&base.last<=end;
    if(!from&&!to&&!originalStart&&!originalEnd)return base;
    if((!originalStart||base.first===data.first)&&(!originalEnd||base.last===data.last)&&
      (!from||originalStart)&&(!to||originalEnd))return base;
    return {...base,outside:from+to};
  }
  function driverAt(r){
    const data=read(r);
    if(Object.hasOwn(data.cells||{},A.keyOf(r)))return data.cells[A.keyOf(r)];
    let name='',manual=false;
    for(let hour=0;hour<=r.hour;hour++){
      const k=A.keyOf({...r,hour});
      if(data.drivers?.[k]!=null){manual=true;name=data.drivers[k];}
      else if(!manual)name=E.mphData(k)?.driver??name;
    }
    return name;
  }
  function render(ctx){
    const r={id:ctx.id,gang:ctx.gang,...window.getVosSchedule()},key=A.keyOf(r);
    const same=active&&A.keyOf(active)===key;
    if(same&&bar.contains(document.activeElement))return;
    if(!same)dirty=false;
    active=r;
    const data=read(r);
    driver.value=driverAt(r);
    if(dirty)return;
    let imported=E.mphData(key);
    if(!imported?.first&&!imported?.last&&!Object.hasOwn(data,'first')){
      const bases=JSON.parse(localStorage.getItem('vos-calculation-basis-v1')||'{}');
      for(const [k,b] of Object.entries(bases)){
        const other=A.decodeKey(k);
        if(other&&group(other)===group(r)&&(b.mph?.first||b.mph?.last)){imported=b.mph;break;}
      }
    }
    for(const [input,k] of [[first,'first'],[last,'last']]){
      input.value=iso(Object.hasOwn(data,k)?data[k]:imported?.[k]);
      input.title='Horário do '+r.gang+'º terno. Aplique para salvar e atualizar o MPH.';
    }
    info.textContent='';
  }
  driver.onchange=()=>save({drivers:{...read(active).drivers,[A.keyOf(active)]:driver.value.trim()}});
  function apply(){
    const a=parse(first),b=parse(last);
    if(!first.validity.valid||!last.validity.valid||(a!=null&&b!=null&&b<a)){
      info.textContent='Confira as datas. LAST deve ser igual ou posterior a FIRST.';return;
    }
    dirty=false;
    save({first:a,last:b});
  }
  bar.append(btn('Aplicar horários',apply),info);
  const suggest=btn('Usar horários N4',()=>{
    const events=JSON.parse(localStorage.getItem('vos-n4-moves-v1')||'{}');
    let min=Infinity,max=-Infinity;
    for(const [k,list] of Object.entries(events)){
      const r=A.decodeKey(k);
      if(!r||group(r)!==group(active))continue;
      for(const e of list)if(Number.isFinite(e.t)){min=Math.min(min,e.t);max=Math.max(max,e.t);}
    }
    if(!Number.isFinite(min)){info.textContent='Sem movimentos N4 neste terno.';return;}
    first.value=iso(min);last.value=iso(max);dirty=true;
    info.textContent='Confira antes de aplicar. Se ainda está operando, limpe LAST.';
  });
  info.before(suggest);
  function setDriver(r,name,fill=false){
    const data=read(r),cells={...data.cells};
    for(let hour=r.hour;hour<(fill?6:r.hour+1);hour++){
      const slot={...r,hour},current=driverAt(slot);
      if(fill&&current&&current!==name)break;
      cells[A.keyOf(slot)]=name.trim();
    }
    try{localStorage.setItem(storage(r),JSON.stringify({...data,cells}));}
    catch{info.textContent='Erro ao salvar operador.';return;}
    window.dispatchEvent(new Event('vos-rates-updated'));
  }
  window.gangHours={bar,adjust,render,driverAt,read,setDriver,drivers:DRIVERS};
})();
