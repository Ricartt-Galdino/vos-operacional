// VOS · Aviso de hora sem lançamento
// Quando a hora de Brasília vira, avisa os ternos que fecharam a hora anterior sem
// produção nem paradas. Só lê os registros; não grava nada.
(()=>{
  'use strict';
  const A=window.vosAnalysis,R=window.vosRecords;
  if(!A||!R)return;
  const automated=/jsdom/i.test(navigator.userAgent||'');
  const hourKey=()=>{const s=R.brasiliaSchedule();return s.date+'@'+s.shift+'@'+s.hour;};
  let last=hourKey();
  function notify(){
    try{
      const schedule=R.brasiliaSchedule(),hour=schedule.hour-1,late=[];
      if(hour<0)return;
      for(const ship of A.fleet()){
        const model=A.analyze(ship,{date:schedule.date,shift:schedule.shift});
        for(let gang=1;gang<=5;gang++){
          const rows=model.current.filter(r=>r.id===ship.id&&r.gang===gang),row=rows.find(r=>r.hour===hour);
          const active=gang<=(Number(ship.gangs)||1)||rows.some(r=>r.data);
          const flagged=model.pending.some(i=>i.r.id===ship.id&&i.r.time===row?.time&&i.refs.includes(row));
          if(row&&active&&!row.data&&!flagged)late.push({ship,row});
        }
      }
      if(!late.length)return;
      const names=late.map(({ship,row})=>ship.name+' '+(window.vosGangLabel?.(row.gang)||row.gang+'° TERNO').toLowerCase());
      const {ship,row}=late[0];
      window.vosSafety?.showToast('A hora '+A.label(row.time)+' fechou sem lançamento: '+names.join(', ')+'.',
        {level:'info',actions:[['Abrir hora',()=>R.open(ship,row,row.equipment?'LOAD':'equipment')]]});
    }catch(error){window.vosSafety?.record('hora','Falha no aviso de hora: '+error.message,error.stack);}
  }
  let timer;
  function tick(){
    const key=hourKey();
    if(key!==last){last=key;notify();}
    clearTimeout(timer);
    if(!automated&&!document.hidden)timer=setTimeout(tick,60050-Date.now()%60000);
  }
  document.addEventListener('visibilitychange',()=>{if(!document.hidden)tick();});
  window.vosHourAlert={notify};
  tick();
})();
