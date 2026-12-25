// VOS · Tela "Agora"
// Responde "o que falta agora?" para cada navio e terno na escala atual de Brasília.
// Usa as mesmas regras da Análise operacional (window.vosAnalysis) e o controle de
// lançamentos no Excel (window.vosLaunch); não grava nada.
(()=>{
  'use strict';
  const $=id=>document.getElementById(id);
  const A=window.vosAnalysis,R=window.vosRecords,L=window.vosLaunch;
  const page=$('now-view');
  if(!page||!A||!R)return;
  const automated=/jsdom/i.test(navigator.userAgent||'');
  const HOUR=3600000;
  const gangName=g=>window.vosGangLabel?.(g)||g+'° TERNO';
  const eq=v=>v?v.replace(/^([A-Z]+)(\d+)$/,'$1 $2'):'';
  const partTitle={moves:'Movimentos',stops:'Paradas',phrases:'Frases'};
  function tag(name,cls,text){const e=document.createElement(name);if(cls)e.className=cls;if(text!=null)e.textContent=text;return e;}
  function button(cls,text,fn){const b=tag('button',cls,text);b.type='button';b.onclick=fn;return b;}

  const clock=()=>new Date().toLocaleTimeString('pt-BR',{timeZone:'America/Sao_Paulo',hour:'2-digit',minute:'2-digit'});
  // Brasília não tem horário de verão: os minutos coincidem com os do UTC.
  const minutesLeft=()=>60-new Date().getUTCMinutes();
  const shiftLabel=s=>String(s).padStart(2,'0')+'–'+String((s+6)%24).padStart(2,'0');

  // ---------- Modelo ----------
  function gangModel(ship,model,g,nowHour){
    const rows=model.current.filter(r=>r.id===ship.id&&r.gang===g).sort((a,b)=>a.hour-b.hour);
    const active=g<=(Number(ship.gangs)||1)||rows.some(r=>r.data);
    const issues=model.pending.filter(i=>i.r.id===ship.id&&i.r.gang===g&&i.r.current);
    const cells=rows.map(r=>{
      const linked=issues.filter(i=>i.r===r||i.refs.includes(r)&&i.r.time===r.time);
      let state;
      if(r.hour>nowHour)state='future';
      else if(linked.some(i=>i.level==='error'))state='error';
      else if(linked.length)state='warn';
      else if(r.data)state='ok';
      else if(r.hour===nowHour)state='now';
      else state=active?'late':'idle';
      return {r,state,linked};
    });
    const todo=[];
    for(const i of issues){
      if(i.r.hour>nowHour)continue;
      todo.push({rank:i.level==='error'?0:3,r:i.r,level:i.level,text:i.message,field:i.field,code:i.code});
    }
    for(const c of cells)if(c.state==='late')
      todo.push({rank:1,r:c.r,level:'late',field:c.r.equipment?'LOAD':'equipment',
        text:c.r.equipment?'Hora encerrada com '+eq(c.r.equipment)+', mas sem produção nem paradas.':'Hora encerrada sem lançamento. Escolha o CRANE e informe produção ou paradas.'});
    if(L){
      const done=rows.filter(r=>r.hour<=nowHour);
      try{
        for(const group of L.checklist(done).groups)for(const p of group.pending)
          todo.push({rank:2,r:p.r,level:'excel',text:(partTitle[group.part]||group.title)+' · '+p.label+' no Excel',part:group.part});
      }catch{}
    }
    todo.sort((a,b)=>a.rank-b.rank||a.r.time-b.r.time);
    const current=rows.find(r=>r.hour===nowHour);
    const equipment=current?.equipment||rows.filter(r=>r.hour<=nowHour).map(r=>r.equipment).filter(Boolean).at(-1)||'';
    let driver='';
    try{driver=current&&window.gangHours?.driverAt(current)||'';}catch{}
    return {g,rows,cells,todo,active,equipment,driver,current};
  }
  function build(){
    const schedule=R.brasiliaSchedule();
    const ships=A.fleet().map(ship=>{
      let model;
      try{model=A.analyze(ship,{date:schedule.date,shift:schedule.shift});}
      catch(error){window.vosSafety?.record('agora','Falha ao analisar '+ship.name+': '+error.message,error.stack);return {ship,error};}
      const gangs=[];
      for(let g=1;g<=5;g++){
        const m=gangModel(ship,model,g,schedule.hour);
        if(m.active)gangs.push(m);
      }
      return {ship,gangs};
    });
    return {schedule,ships};
  }

  // ---------- Ações ----------
  const back=button('now-back','← Voltar para Agora',()=>window.showVosView('now'));
  back.hidden=true;
  // Fica no cabeçalho do navio (NAVIO › TERNO), sempre visível no preenchimento.
  const placeBack=()=>{const crumb=document.querySelector('.phrase-panel .vos-breadcrumb');if(crumb&&back.parentElement!==crumb)crumb.append(back);};
  window.addEventListener('vos-view',e=>{if(e.detail!=='phrases')back.hidden=true;});
  function open(ship,item){
    R.open(ship,item.r,item.field||undefined,item.code||undefined);
    placeBack();back.hidden=false;
    if(item.part){
      const target=document.querySelector('.xl-tracking button[data-part="'+item.part+'"]')||
        (item.part==='phrases'?$('phrase-copy'):document.querySelector('[data-copy-block="'+item.part+'"]'));
      target?.scrollIntoView?.({block:'center'});target?.focus({preventScroll:true});
    }
  }

  // ---------- Interface ----------
  const stateText={ok:'OK',error:'Corrigir',warn:'Conferir',late:'Sem lançamento',now:'Em andamento',future:'',idle:'—'};
  const levelText={error:'Corrigir',late:'Atrasada',excel:'Excel',warn:'Conferir'};
  function render(){
    if(page.hidden)return;
    const {schedule,ships}=build();
    const hourStart=A.stamp(schedule);
    page.replaceChildren();

    const head=tag('div','now-head');
    const title=tag('div');
    title.append(tag('p','now-kicker','PAINEL DO TURNO · '+clock()+' · BRASÍLIA'),tag('h1','','O que falta agora'));
    const sub=tag('p','now-sub');
    sub.append('Escala '+shiftLabel(schedule.shift)+' de '+A.dateLabel(A.stamp({...schedule,hour:0}))+' · hora ',tag('strong','',A.label(hourStart)),' · vira em '+minutesLeft()+' min');
    title.append(sub);
    head.append(title);
    page.append(head);

    if(!ships.length){
      const empty=tag('section','now-card now-empty');
      empty.append(tag('h2','','Nenhum navio em operação'),tag('p','','Cadastre o navio para acompanhar aqui o que falta em cada terno.'),button('primary','Ir para Navios',()=>window.showVosView('ships')));
      page.append(empty);return;
    }

    const all=ships.flatMap(s=>(s.gangs||[]).flatMap(g=>g.todo.map(t=>({...t,ship:s.ship}))));
    const count=level=>all.filter(t=>t.level===level).length;
    const stats=tag('div','now-stats');
    for(const [label,n,tone] of [['Para corrigir',count('error'),'error'],['Horas sem lançamento',count('late'),'late'],['Blocos para o Excel',count('excel'),'excel'],['Para conferir',count('warn'),'warn']]){
      const card=tag('div','now-stat now-'+tone+(n?'':' now-zero'));
      card.append(tag('strong','',String(n)),tag('small','',label));
      stats.append(card);
    }
    const first=all.slice().sort((a,b)=>a.rank-b.rank||a.r.time-b.r.time)[0];
    const next=button('primary now-next',first?'Ir para a próxima pendência →':'Tudo em dia ✓',()=>first&&open(first.ship,first));
    next.disabled=!first;
    if(first)next.title=first.ship.name+' · '+gangName(first.r.gang)+' · '+A.label(first.r.time)+' · '+first.text;
    stats.append(next);
    page.append(stats);

    for(const {ship,gangs,error} of ships){
      const card=tag('section','now-card');
      const top=tag('div','now-ship');
      const name=tag('div');
      name.append(tag('small','',ship.berth?'BERÇO '+ship.berth:'SEM BERÇO'),tag('h2','',ship.name));
      top.append(name);
      card.append(top);
      if(error){card.append(tag('p','now-bad','Não foi possível montar a situação deste navio. Veja Dados e backup → Problemas registrados.'));page.append(card);continue;}
      for(const m of gangs){
        const gang=tag('div','now-gang');
        gang.style.setProperty('--crew',['','#2f64c8','#23874f','#a8650c','#6d4fc2','#157f8f'][m.g]);
        const info=tag('div','now-crew');
        info.append(tag('strong','',gangName(m.g)),tag('small','',[eq(m.equipment)||'Sem CRANE',m.driver].filter(Boolean).join(' · ')));
        info.append(button('now-link','Abrir hora atual',()=>open(ship,{r:m.current||m.rows[0]})));
        const hours=tag('div','now-hours');
        for(const c of m.cells){
          const cell=button('now-cell now-'+c.state+(c.r.hour===schedule.hour?' now-current':''),'',()=>open(ship,{r:c.r,field:c.linked[0]?.field,code:c.linked[0]?.code}));
          cell.append(tag('b','',A.label(c.r.time)),tag('span','',stateText[c.state]));
          cell.title=A.label(c.r.time)+(c.r.equipment?' · '+eq(c.r.equipment):'')+' · '+(c.linked.map(i=>i.message).join(' / ')||stateText[c.state]||'Hora futura');
          cell.setAttribute('aria-label',cell.title);
          if(c.state==='future')cell.disabled=true;
          hours.append(cell);
        }
        gang.append(info,hours);
        const list=tag('ul','now-todo');
        const shown=m.todo.slice(0,6);
        for(const t of shown){
          const li=tag('li','now-item now-'+t.level);
          li.append(tag('span','now-badge',levelText[t.level]),tag('b','',A.label(t.r.time)),tag('span','now-text',t.text));
          li.append(button('now-go',t.level==='excel'?'Abrir':'Corrigir',()=>open(ship,t)));
          list.append(li);
        }
        if(m.todo.length>shown.length){
          const more=tag('li','now-more');
          more.append(button('now-link','+'+(m.todo.length-shown.length)+' na Conferência',()=>{open(ship,{r:m.current||m.rows[0]});$('nav-analysis').click();}));
          list.append(more);
        }
        if(!m.todo.length)list.append(tag('li','now-clear','Nada pendente até agora.'));
        gang.append(list);
        card.append(gang);
      }
      if(!gangs.length)card.append(tag('p','now-muted','Nenhum terno ativo nesta escala.'));
      page.append(card);
    }
  }

  // ---------- Atualização ----------
  let lastHour=null;
  function hourKey(){const s=R.brasiliaSchedule();return s.date+'@'+s.shift+'@'+s.hour;}
  function notifyTurn(){
    // Quando a hora vira, avisa os ternos que encerraram a hora sem lançamento.
    let late=[];
    try{
      const {ships,schedule}=build();
      const prev=schedule.hour-1;
      if(prev<0)return;
      for(const {ship,gangs=[]} of ships)for(const m of gangs)
        if(m.cells[prev]?.state==='late')late.push(ship.name+' '+gangName(m.g).toLowerCase());
      if(!late.length)return;
      const label=A.label(A.stamp({...schedule,hour:prev}));
      window.vosSafety?.showToast('A hora '+label+' fechou sem lançamento: '+late.join(', ')+'.',{level:'info',actions:[['Ver Agora',()=>window.showVosView('now')]]});
    }catch{}
  }
  function tick(){
    const key=hourKey();
    if(lastHour&&key!==lastHour)notifyTurn();
    lastHour=key;
    render();
    if(!automated&&!document.hidden)setTimeout(tick,60050-Date.now()%60000);
  }
  document.addEventListener('visibilitychange',()=>{if(!document.hidden)tick();});
  let queued=false;
  const refresh=()=>{if(page.hidden||queued)return;queued=true;setTimeout(()=>{queued=false;render();},50);};
  for(const name of ['vos-records-synced','vos-fleet-updated','vos-progress-updated','vos-launch-updated','storage'])window.addEventListener(name,refresh);
  window.addEventListener('vos-view',e=>{if(e.detail==='now')render();});
  $('nav-now').addEventListener('click',()=>{window.showVosView('now');window.scrollTo({top:0});});
  window.vosNow={render,build};
  lastHour=hourKey();
  // Com navio cadastrado, o VOS abre direto na tela Agora.
  if(A.fleet().length&&document.body.dataset.view==='ships')window.showVosView('now');
  if(!automated)setTimeout(tick,60050-Date.now()%60000);
})();
