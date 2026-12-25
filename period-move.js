// Muda a data e a escala de um período, levando as 6 horas inteiras: valores, frases,
// guindaste, operador, REQ, troca, FIRST/LAST e controle de cópia. Não junta com horas
// já lançadas e não mexe em horas com movimentos do N4, que têm a data do terminal.
(()=>{
  'use strict';
  const A=window.vosAnalysis,E=window.vosExcel,R=window.vosRecords,H=3600000,SPAN=6*H;
  const names={texts:'vos-hourly-phrases-v1',values:'vos-valores-excel-v1',bases:'vos-calculation-basis-v1',
    tracking:'vos-lancamentos-v1',times:'vos-equipment-timeline-v1',analysis:'vos-analysis-v1'};
  const stamp=p=>A.stamp({...p,hour:0});
  const period=t=>({date:new Date(t).toISOString().slice(0,10),shift:new Date(t).getUTCHours()});
  const has=v=>typeof v==='string'?!!v.trim():Array.isArray(v)?v.length>0:v&&typeof v==='object'?Object.keys(v).length>0:v!=null;
  const read=k=>JSON.parse(localStorage.getItem(k)||'{}')||{};
  const groupOf=(id,gang)=>JSON.stringify([id,gang]);
  const keyAt=(id,gang,t,hour)=>A.keyOf({id,gang,...period(t),hour});
  const requestKey=(gang,t)=>{const p=period(t);return gang+'/'+p.date+'/'+p.shift;};
  const find=id=>A.fleet().find(s=>s.id===id);
  // O que existe em um período do terno: {data} lançado e {n4} do terminal.
  function content(ship,gang,t){
    const texts=R.texts(),values=read(names.values),bases=read(names.bases),events=read('vos-n4-moves-v1');
    const analysis=read(names.analysis)[ship.id]||{},cells=read('vos-gang-hours-v1:'+groupOf(ship.id,gang));
    const p=period(t);let data=ship.vos?.requests?.[requestKey(gang,t)]===true||has(analysis.windows?.[p.date+'@'+p.shift]?.[gang]),n4=false,hours=0;
    for(let hour=0;hour<6;hour++){
      const k=keyAt(ship.id,gang,t,hour),filled=has(texts[k])||has(values[k]);
      if(filled)hours++;
      if(filled||has(bases[k]?.mph)||has(cells.cells?.[k])||has(cells.drivers?.[k])||has(analysis.extra?.[k]))data=true;
      if(has(events[k]))n4=true;
    }
    const chosen=read(names.times)[groupOf(ship.id,gang)]?.changes?.some(c=>c.chosen&&c.equipment&&c.time>=t&&c.time<t+SPAN);
    return {data:data||!!chosen,n4,hours};
  }
  const gangsAt=(ship,t)=>[1,2,3,4,5].filter(g=>content(ship,g,t).data);
  // Motivo para não mover, ou '' quando pode.
  function problem(ship,gangs,from,to){
    if(!Number.isFinite(to))return 'Informe a data.';
    if(to===from)return 'Escolha uma data ou escala diferente da atual.';
    for(const g of gangs){
      if(content(ship,g,from).n4)return g+'º terno: há movimentos do N4 neste período. A data deles vem do terminal, por isso não muda aqui.';
      const there=content(ship,g,to);
      if(there.data||there.n4)return g+'º terno já tem lançamentos no período escolhido. Escolha outro para não misturar.';
    }
    return '';
  }
  function move(id,gangs,from,to){
    const ship=find(id);if(!ship)throw Error('O navio não está mais na operação.');
    const stop=problem(ship,gangs,from,to);if(stop)throw Error(stop);
    window.vosUndo?.flush();
    window.vosSafety?.checkpoint('Antes de mudar a data de um período');
    const stores=new Map(),get=k=>{const raw=localStorage.getItem(k),value=JSON.parse(raw||'{}')||{};stores.set(k,{raw,value,original:JSON.stringify(value)});return value;};
    const texts=get(names.texts),values=get(names.values),bases=get(names.bases),tracking=get(names.tracking);
    const times=get(names.times),analysis=get(names.analysis)[id]||{};
    const delta=to-from,inside=t=>Number.isFinite(t)&&t>=from&&t<=from+SPAN;
    const vos={...ship.vos,requests:{...ship.vos?.requests}},oldVos=ship.vos;
    const a=period(from),b=period(to),oldWindow=a.date+'@'+a.shift,newWindow=b.date+'@'+b.shift;
    for(const gang of gangs){
      const group=groupOf(id,gang),hours=get('vos-gang-hours-v1:'+group),slots=get('vos-periods-v1:'+group);
      const context={id,gang,equipment:ship.equipment?.[gang-1]||''},timeline=times[group];
      // Guindaste de cada hora antes de mexer em qualquer chave.
      const cranes=[0,1,2,3,4,5].map(h=>({equipment:E.equipmentFor(context,keyAt(id,gang,from,h)),chosen:timeline?.changes?.some(c=>c.time===from+h*H&&c.chosen)}));
      const after=timeline&&[from,to].map(t=>[t+SPAN,E.equipmentFor(context,keyAt(id,gang,t+SPAN,0))]);
      for(let hour=0;hour<6;hour++){
        const k=keyAt(id,gang,from,hour),n=keyAt(id,gang,to,hour);
        for(const map of [texts,values,bases,tracking,hours.cells,hours.drivers,analysis.extra]){
          if(!map)continue;
          delete map[n];
          if(Object.hasOwn(map,k)){map[n]=map[k];delete map[k];}
        }
      }
      // FIRST/LAST CNTR que caem dentro do período andam junto. Fora dele, ficam.
      for(const f of ['first','last'])if(inside(hours[f]))hours[f]+=delta;
      for(const [k,base] of Object.entries(bases)){
        const slot=A.decodeKey(k);
        if(slot?.id===id&&slot.gang===gang&&base?.mph)for(const f of ['first','last'])if(inside(base.mph[f]))base.mph[f]+=delta;
      }
      if(timeline){
        const taken=t=>t>=from&&t<from+SPAN||t>=to&&t<to+SPAN;
        timeline.changes=(timeline.changes||[]).filter(c=>!taken(c.time));
        cranes.forEach((c,h)=>timeline.changes.push({time:to+h*H,equipment:c.equipment,...(c.chosen&&{chosen:true})}));
        // As horas seguintes, na origem e no destino, continuam com o guindaste que tinham.
        for(const [t,equipment] of after)if(!taken(t)&&!timeline.changes.some(c=>c.time===t))timeline.changes.push({time:t,equipment,carry:true});
        timeline.changes.sort((x,y)=>x.time-y.time);
      }
      delete slots[from];slots[to]=true;
      const old=requestKey(gang,from),next=requestKey(gang,to);
      delete vos.requests[next];
      if(Object.hasOwn(vos.requests,old)){vos.requests[next]=vos.requests[old];delete vos.requests[old];}
      const windows=analysis.windows;
      if(windows?.[oldWindow]?.[gang]){(windows[newWindow]||={})[gang]=windows[oldWindow][gang];delete windows[oldWindow][gang];}
    }
    // 1º período do VOS: acompanha quando era este, e recua se o destino vier antes.
    if(Number.isFinite(vos.start)&&(vos.start===from||to<vos.start)){
      const all=[to];
      for(const map of [texts,values])for(const k of Object.keys(map)){const s=A.decodeKey(k);if(s?.id===id&&has(map[k]))all.push(stamp(s));}
      for(const [k,v] of Object.entries(vos.requests)){const [,date,shift]=k.split('/');if(v)all.push(stamp({date,shift:+shift}));}
      vos.start=Math.min(...all);
    }
    const written=[];
    try{
      for(const [k,v] of stores){
        const next=JSON.stringify(v.value);if(next===v.original)continue;
        localStorage.setItem(k,next);written.push(k);
      }
      if(!window.updateVosShip(id,{vos}))throw Error();
    }catch{
      for(const k of written.reverse()){const raw=stores.get(k).raw;raw==null?localStorage.removeItem(k):localStorage.setItem(k,raw);}
      throw Error('Não foi possível mudar a data. Nada foi alterado. Confira o armazenamento e tente novamente.');
    }
    const next=new Map(written.map(k=>[k,localStorage.getItem(k)]));
    E.applyImport(values,bases,times);R.applyImport(texts);A.reloadSettings();
    // O desfazer guarda os lançamentos; REQ, 1º período e lista de períodos vão junto.
    const side=(fleet,pick,here,there)=>()=>{
      window.updateVosShip(id,{vos:fleet});
      for(const k of written)if(k===names.tracking||k.startsWith('vos-periods-v1:')){const raw=pick(k);raw==null?localStorage.removeItem(k):localStorage.setItem(k,raw);}
      window.dispatchEvent(new StorageEvent('storage',{key:names.tracking}));
      // Quem está vendo este período acompanha a volta dele.
      const s=window.getVosSchedule();
      return window.getGangPhraseContext()?.id===id&&stamp(s)===here?{...period(there),hour:s.hour}:null;
    };
    window.vosUndo?.pair(side(oldVos,k=>stores.get(k).raw,to,from),side(vos,k=>next.get(k),from,to));
    window.dispatchEvent(new StorageEvent('storage',{key:names.tracking}));
  }
  window.vosPeriodMove={content,gangsAt,problem,move};
})();
