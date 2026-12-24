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
  const options=el('details','','gang-options'),actions=el('div');
  options.append(el('summary','Editar horários'),actions);actions.hidden=true;
  for(const input of [first,last]){
    const text=el('input');
    text.type='text';text.readOnly=true;text.hidden=true;
    text.setAttribute('aria-label','Data e hora para copiar');
    input.after(text);
    input.addEventListener('pointerdown',event=>{
      if(options.open||!input.value||event.button!==0)return;
      event.preventDefault();
      const [date,time]=input.value.split('T');
      text.value=date.split('-').reverse().join('/')+'  '+(time.length===5?time+':00':time);
      input.hidden=true;text.hidden=false;text.focus();text.select();
    });
    function close(){text.hidden=true;input.hidden=false;}
    text.onblur=close;
    text.onkeydown=event=>{
      if(event.key==='Escape'){close();input.focus();}
    };
  }
  const info=el('span');info.setAttribute('role','status');
  let active,dirty=false;
  first.oninput=last.oninput=()=>{dirty=true;applyButton.hidden=false;info.textContent='';};
  const group=r=>JSON.stringify([r.id,r.gang]);
  const storage=r=>'vos-gang-hours-v1:'+group(r);
  const read=r=>{try{return JSON.parse(localStorage.getItem(storage(r)))||{};}catch{return {};}};
  const iso=t=>Number.isFinite(t)?new Date(t).toISOString().slice(0,16):'';
  const parse=input=>input.value?Date.parse(input.value+'Z'):null;
  // FIRST/LAST CNTR do terno: valor editado no VOS > primeiro e último movimento do
  // MoveEvent (N4) > valor vindo do Excel.
  let n4Cache={raw:null,map:new Map()};
  function n4Times(r){
    const raw=localStorage.getItem('vos-n4-moves-v1')||'{}';
    if(raw!==n4Cache.raw){
      const map=new Map();let events={};
      try{events=JSON.parse(raw)||{};}catch{}
      for(const [k,list] of Object.entries(events)){
        const other=A.decodeKey(k);if(!other||!Array.isArray(list))continue;
        for(const e of list){
          if(!Number.isFinite(e?.t))continue;
          const g=group(other),cur=map.get(g)||{first:Infinity,last:-Infinity};
          cur.first=Math.min(cur.first,e.t);cur.last=Math.max(cur.last,e.t);map.set(g,cur);
        }
      }
      n4Cache={raw,map};
    }
    return n4Cache.map.get(group(r))||null;
  }
  function times(r,fallback={}){
    const data=read(r),n4=n4Times(r);
    const pick=k=>Object.hasOwn(data,k)?data[k]:n4?n4[k]:fallback[k];
    return {first:pick('first'),last:pick('last'),fromN4:Boolean(n4)};
  }
  function save(change){
    const r=active;
    try{localStorage.setItem(storage(r),JSON.stringify({...read(r),...change}));}
    catch{info.textContent='Erro ao salvar neste navegador.';return;}
    window.dispatchEvent(new Event('vos-rates-updated'));
    info.textContent='Salvo';
    return true;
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
    if(!same){
      dirty=false;options.open=false;
      for(const input of [first,last]){input.hidden=false;input.nextElementSibling.hidden=true;}
    }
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
    const shown=times(r,imported||{});
    for(const [input,k] of [[first,'first'],[last,'last']]){
      input.value=iso(shown[k]);
      input.title=(shown.fromN4&&!Object.hasOwn(data,k)?'Do MoveEvent (N4). ':'')+'Clique para selecionar e copiar. Para editar, abra Editar horários.';
    }
    applyButton.hidden=true;
    info.textContent='';
  }
  driver.onchange=()=>save({drivers:{...read(active).drivers,[A.keyOf(active)]:driver.value.trim()}});
  function apply(){
    const a=parse(first),b=parse(last);
    if(!first.validity.valid||!last.validity.valid||(a!=null&&b!=null&&b<a)){
      info.textContent='Confira as datas. LAST deve ser igual ou posterior a FIRST.';return;
    }
    if(save({first:a,last:b})){
      dirty=false;applyButton.hidden=true;options.open=false;
      render(active);
    }
  }
  const applyButton=btn('Aplicar horários',apply);
  applyButton.hidden=true;
  bar.append(applyButton,options,info);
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
  window.gangHours={bar,actions,adjust,render,driverAt,read,times,setDriver,drivers:DRIVERS};
})();
