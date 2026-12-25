(()=>{
  'use strict';
  const A=window.vosAnalysis,R=window.vosRecords,E=window.vosExcel;
  const $=id=>document.getElementById(id),ctx=window.getGangPhraseContext,sc=window.getVosSchedule;
  const el=(tag,text='',cls='')=>{const n=document.createElement(tag);n.className=cls;n.textContent=text;return n;};
  function btn(text,fn,cls=''){const n=el('button',text,cls);n.type='button';n.onclick=fn;return n;}
  function input(type,value){const n=el('input');n.type=type;n.value=value;return n;}
  function label(text,n){const l=el('label',text);l.append(n);return l;}
  const name=r=>r.gang+'º terno · '+A.dateLabel(r.time)+' · '+A.label(r.time);
  const ship=()=>A.fleet().find(s=>s.id===ctx()?.id);
  const key=()=>A.keyOf({...ctx(),...sc()});
  const hour=3600000;
  function period(id,gang,time){
    const index=(new Date(time).getUTCHours()+23)%6,start=new Date(time-index*hour);
    return {id,gang,date:start.toISOString().slice(0,10),shift:start.getUTCHours(),hour:index,time};
  }
  const keys={texts:'vos-hourly-phrases-v1',values:'vos-valores-excel-v1',bases:'vos-calculation-basis-v1',timeline:'vos-equipment-timeline-v1',analysis:'vos-analysis-v1',events:'vos-n4-moves-v1',fleet:'vos-auto-ships-v1',rates:'vos-minutos-v1'};
  function snapshot(){
    const raw={},data={};
    for(const [part,k] of Object.entries(keys)){raw[part]=localStorage.getItem(k);data[part]=JSON.parse(raw[part]||'{}');}
    return {raw,data,context:key()};
  }
  function commit(plan){
    window.vosSafety?.checkpoint('Antes de aplicar lançamentos');
    const {raw,data}=plan;
    if(plan.context!==key()||Object.keys(keys).some(p=>raw[p]!==localStorage.getItem(keys[p])))throw Error('Dados alterados. Confira uma nova prévia.');
    const changed=[];
    try{
      for(const part of ['texts','values','bases','analysis','events','timeline']){
        const value=JSON.stringify(data[part]);
        if(value===(raw[part]||'{}'))continue;
        localStorage.setItem(keys[part],value);changed.push(part);
      }
    }catch{
      for(const p of changed.reverse())raw[p]==null?localStorage.removeItem(keys[p]):localStorage.setItem(keys[p],raw[p]);
      throw Error('Sem espaço para salvar o lote.');
    }
    E.applyImport(data.values,data.bases,data.timeline);R.applyImport(data.texts);
    A.reloadSettings();
    const s=sc();R.switchHour(s.date,s.shift,s.hour);
    window.dispatchEvent(new Event('vos-records-synced'));refresh();
  }
  function intervals(next){
    if(!ctx())return;
    const p=A.prefs(ctx().id),k=key(),old=p.extra?.[k];
    if(!old?.intervals?.length&&!next.length)return;
    const extra={...p.extra,[k]:{...old,intervals:next}};
    if(!next.length&&!old?.bays?.length)delete extra[k];
    if(A.save(ctx().id,{...p,extra}))return old?.intervals;
  }
  const dialog=el('dialog','','pa-dialog'),body=el('div','','pa-body'),actions=el('div','','pa-actions'),status=el('p','','pa-warning');
  status.setAttribute('role','alert');document.body.append(dialog);
  function show(title){
    const head=el('div','','pa-head'),r={...ctx(),time:A.stamp(sc())};
    head.append(el('strong',title),btn('Fechar',()=>dialog.close()));
    body.replaceChildren();actions.replaceChildren();status.textContent='';
    dialog.replaceChildren(head,el('small',ctx().name+' · '+name(r)),body,status,actions);
    dialog.setAttribute('aria-label',title);dialog.showModal();dialog.scrollTop=0;
  }
  const error=e=>status.textContent=e.message;
  const toolbar=el('div','','pa-tools'),context=el('div','','pa-context'),commands=el('div','','pa-commands');
  const balance=el('div','','pa-balance'),next=btn('Pendências',queue);
  const notice=el('div','','pa-notice');notice.setAttribute('role','status');document.body.append(notice);
  let dismissal;
  function notify(message){
    clearTimeout(dismissal);notice.textContent=message;
    dismissal=setTimeout(()=>{notice.textContent='';},4200);
  }
  toolbar.append(context,commands);
  $('phrase-buttons').before(toolbar);
  const guidance=el('div','','n4-guide');
  toolbar.after(guidance);
  const dismissed=new Set();
  const minute=60000,hhmm=t=>new Date(t).toISOString().slice(11,16);
  function guideMoves(r,records,open,resolve){
    guidance.replaceChildren();
    const own=records.filter(x=>x.gang===r.gang);
    let latest=0;
    for(const row of own)for(const e of row.n4)if(e.t>latest)latest=e.t;
    if(!latest)return;
    guidance.append(el('span','Último movimento N4 · '+A.dateLabel(latest)+' '+hhmm(latest)));
    if(!r.n4.length||r.n4.some(e=>e.eq!==r.equipment))return;
    const events=[...r.n4].sort((a,b)=>a.t-b.t);
    for(const b of open){
      const atBay=events.filter(e=>e.bay&&resolve(e.bay)===resolve(b.bay));
      const last=atBay.at(-1);
      if(!last||!(last.tier>=80)||atBay.some(e=>e.t===last.t&&!(e.tier>=80)))continue;
      context.querySelector('[data-close-bay="'+b.bay+'"]')?.remove();
      const close=btn('Deck na bay '+b.bay+' · Conferir fechamento de '+b.open,()=>{
        if(openCode('HCT'))$('hct-form').querySelector('[data-bay="'+b.bay+'"]')?.click();
      },'deck-check');
      close.title='Saldo aberto do navio. Confirme se houve fechamento e confira a quantidade.';
      guidance.append(close);
    }
    for(const item of movementGaps(records,r.id).filter(g=>g.r.key===r.key)){
      const length=(item.b-item.a)/minute,j=item.justified||0;
      const tail=!j?'':j>=length?' · justificado':' · '+j+' justificado'+(j>1?'s':'')+' · falta'+(length-j>1?'m ':' ')+(length-j);
      const gap=btn(hhmm(item.a)+'–'+hhmm(item.b)+' · '+length+' min sem movimentos'+tail,()=>stopDialog('',false,item),'gap-check'+(j>=length?' gap-ok':''));
      gap.title=item.detail;guidance.append(gap);
    }
  }
  // Each gap belongs to the hour of the next move. Never connect different
  // cranes, gangs or non-adjacent hourly batches. Subtract timed intervals only.
  const gapDefault=8,gapKey=id=>'vos-gap-minutes-v1:'+id;
  function gapMinutes(id,gang){
    try{
      const n=JSON.parse(localStorage.getItem(gapKey(id)))?.[gang];
      if(Number.isSafeInteger(n)&&n>0)return n;
    }catch{}
    return gapDefault;
  }
  function saveGapMinutes(id,values){
    localStorage.setItem(gapKey(id),JSON.stringify(values));
  }
  function movementGaps(records,id){
    const result=[],resolve=A.bayFor(id),last=new Map(),budget=new Map();
    for(const r of records){
      if(!r.equipment||!r.n4?.length||r.n4.some(e=>e.eq!==r.equipment)){
        last.delete(r.gang);continue;
      }
      const threshold=gapMinutes(id,r.gang)*minute;
      for(const move of [...r.n4].sort((x,y)=>x.t-y.t)){
        const prev=last.get(r.gang);
        last.set(r.gang,{move,r});
        if(!prev||prev.move.eq!==move.eq||r.time-prev.r.time>hour)continue;
        const start=Math.floor(prev.move.t/minute)*minute,end=Math.floor(move.t/minute)*minute;
        if(move.t-prev.move.t<threshold)continue;
        const rows=prev.r===r?[r]:[prev.r,r],cuts=[];
        const times=new Map();
        for(const row of rows){
          for(const i of row.extra?.intervals||[])cuts.push([row.time+i.start*minute,row.time+i.end*minute]);
          for(const [code,v] of Object.entries(row.row.minutes))if(v>0)times.set(code,(times.get(code)||0)+v);
        }
        const from=resolve(prev.move.bay),to=resolve(move.bay);
        const route=from&&to?(from===to?'Bay '+to:'Bay '+from+' → '+to):'Bay não informada';
        const labels=[...times].map(([code,n])=>code+' '+n+' min');
        const detail=route+(labels.length?' · Já lançado nas horas envolvidas: '+labels.join(', '):'');
        // No timestamps for manual HCT/CMO. Only offer a comparison for
        // a single matching operation; never turn a remainder into a stop.
        const offsets=[];
        if(!cuts.length&&from&&to&&from!==to){
          const routes=rows.flatMap(row=>row.routes);
          if(routes.length===1&&routes[0].from===from&&routes[0].to===to&&times.get('CMO'))offsets.push('CMO');
          const hatches=rows.flatMap(row=>row.lines.filter(l=>l.code==='HCT').flatMap(l=>R.parseHatchMovements(l.line)));
          if(hatches.length&&times.get('HCT')&&hatches.every(h=>h.bay&&(
              h.action==='opened'&&resolve(h.bay)===to&&move.tier>=2&&move.tier<80||
              h.action==='closed'&&resolve(h.bay)===from&&prev.move.tier>=2&&prev.move.tier<80
          )))offsets.push('HCT');
        }
        const remaining=(end-start)/minute-offsets.reduce((sum,c)=>sum+times.get(c),0);
        const hint=offsets.length&&remaining>=0?'Se '+offsets.join(' e ')+(offsets.length===1?' ocorreu':' ocorreram')+
          ' nesse intervalo, '+(remaining===1?'resta ':'restam ')+remaining+' min para conferir.':'';
        // Tempo já lançado nas horas envolvidas conta como justificativa, sem usar
        // o mesmo minuto em duas lacunas.
        const pool=rows.map(x=>x.key).join('|');
        if(!budget.has(pool))budget.set(pool,[...times.values()].reduce((n,v)=>n+v,0));
        let cursor=start;
        function add(a,b){
          const key=JSON.stringify([r.key,r.equipment,a,b]);
          if(!(b>a)||dismissed.has(key))return;
          const length=(b-a)/minute,justified=Math.min(length,budget.get(pool));
          budget.set(pool,budget.get(pool)-justified);
          result.push({r,a,b,id:key,detail,from,to,hint,justified});
        }
        for(const [x,y] of cuts.sort((l,h)=>l[0]-h[0])){
          if(y<=cursor||x>=end)continue;
          add(cursor,x);cursor=Math.max(cursor,y);
        }
        add(cursor,end);
      }
    }
    return result;
  }
  function openCode(code){
    const control=document.querySelector('#phrase-buttons [data-code="'+code+'"]');
    if(control)control.click();
    else notify('Ative '+code+' em Configurar paralisações para usar este atalho.');
    return Boolean(control);
  }
  function stock(overview,size){
    const form=$('operation-form');
    for(const field of ['action','size']){
      const option=form.querySelector('input[name="gbm-'+field+'"][value="'+(field==='action'?'Embarcou':size)+'"]');
      option.checked=true;
    }
    $('gbm-quantity').value=overview.gear[size].balance;
    $('gbm-quantity').dispatchEvent(new Event('input',{bubbles:true}));
  }
  function guide(code){
    const s=ship();if(!s)return;
    const model=A.throughHour(s,sc()),o=model.overview;
    const form=$(code==='HCT'?'hct-form':'operation-form');
    form.querySelectorAll('.pa-guide').forEach(n=>n.remove());
    const box=el('div','','pa-guide'),hint=el('div','','pa-warning');
    const preview=$(code==='HCT'?'hct-preview':'operation-preview');
    preview.before(box);box.append(hint);
    const pos=o.lastKnown.get(ctx().equipment)?.bay;
    const planned=window.vosPlan.bays(s.id);
    const operational=A.bayFor(s.id);
    let crossing;
    if(code==='CMO'&&/^STS/.test(ctx().equipment)){
      const id='vos-casaria-v1:'+s.id,settings=el('details'),limit=input('number',localStorage.getItem(id)||'');
      limit.min='1';limit.max='999';limit.placeholder='Ex. 42';
      const title=el('summary','Referência da casaria · opcional');
      const note=el('small'),answer=btn('',()=>{
        const choice=form.querySelector('input[name="casaria"][value="'+answer.dataset.answer+'"]');
        choice.click();
      });
      settings.append(title,label('Última bay antes da casaria, em ordem crescente',limit),
        btn('Salvar para este navio',()=>{
          if(!limit.checkValidity()){limit.reportValidity();return;}
          try{
            if(limit.value)localStorage.setItem(id,limit.value);else localStorage.removeItem(id);
            note.textContent=limit.value?'Referência salva.':'Referência removida.';
            check();
          }catch{note.textContent='Não foi possível salvar.';}
        }),note);
      crossing=(from,to)=>{
        const ref=Number(localStorage.getItem(id));
        title.textContent='Casaria · '+(ref?'após a bay '+ref:'definir referência para este navio');
        answer.hidden=!ref||!from||!to||+from===+to;
        if(answer.hidden)return;
        const pass=(+from<=ref)!==(+to<=ref);
        answer.dataset.answer=pass?'Sim':'Não';
        answer.textContent='Sugerido pela referência · '+(pass?'com':'sem')+' passagem de casaria';
      };
      box.append(settings,answer);
    }
    if(code==='WCH'&&pos&&planned){
      const b=Object.entries(planned).find(([bay])=>+bay===+pos)?.[1];
      if(b)box.append(el('small','Bay '+pos+' · '+b.LOAD+' cargas previstas no navio'));
    }
    if(code==='GBM'){
      for(const size of [20,40]){
        const g=o.gear[size];
        if(!g.balance)continue;
        const origins=new Set(model.records.flatMap(r=>r.boxes.filter(b=>b.down&&+b.size===size&&b.bay).map(b=>b.bay)));
        box.append(btn('Embarcar '+g.balance+' de '+size+' pés',()=>stock(o,size)),el('small','Descidas registradas nas bays '+([...origins].join(', ')||'não informadas')));
      }
      if(o.missingBoxes)box.append(el('small',o.missingBoxes+' box(es) faltantes informados no histórico. Confira a condição atual.'));
    }
    if(code==='HCT'||code==='GBM')form.querySelector('fieldset').after(box);
    const value=n=>form.querySelector('[name="'+n+'"]:checked')?.value;
    function check(){
      let msg='';
      if(code==='HCT'&&value('hct-operation')==='Fechamento'&&$('hct-bay').value){
        const qty=o.hatch.bays.find(b=>+b.bay===+operational($('hct-bay').value))?.open||0;
        if(+$('hct-quantity').value>qty)msg='Saldo registrado nesta bay: '+qty+'. Confira o saldo inicial e os outros ternos.';
      }
      if(code==='GBM'&&value('gbm-action')==='Embarcou'&&value('gbm-size')){
        const qty=o.gear[value('gbm-size')].balance;
        if(+$('gbm-quantity').value>qty)msg='Apenas '+qty+' em terra nos registros. Confira antes de embarcar.';
      }
      if(code==='CMO'){
        const from=operational($('cmo-from').value),to=operational($('cmo-to').value);
        crossing?.(from,to);
        if(from&&to&&+from===+to)msg='As duas posições pertencem à bay '+from+'. Escolha outra bay para o translado.';
      }
      hint.textContent=msg;
    }
    form.oninput=check;form.onchange=check;check();
  }
  function pending(model,gang){
    const rows=model.current.filter(r=>r.gang===gang);
    const items=model.pending.filter(i=>i.r.current&&i.r.gang===gang)
      .map(i=>({r:i.r,label:i.message,field:i.field,code:i.code}));
    for(const group of window.vosLaunch.checklist(rows).groups)
      for(const {r,label} of group.pending)items.push({r,label:group.title+' · '+label,part:group.part});
    return items.sort((a,b)=>a.r.time-b.r.time||a.r.gang-b.r.gang);
  }
  function follow(s,item){
    R.open(s,item.r,item.field,item.code);
    if(item.part){
      const n=document.querySelector('.xl-tracking button[data-part="'+item.part+'"]')||
        (item.part==='phrases'?$('phrase-copy'):document.querySelector('[data-copy-block="'+item.part+'"]'));
      n?.scrollIntoView?.({block:'center'});n?.focus();
    }
  }
  // Próxima pendência do terno depois da hora aberta; sem outra hora, passa aos demais ternos
  // e por fim volta à própria hora. Devolve false quando não há nada pendente no navio.
  function nextPending(){
    const s=ship();if(!s)return false;
    const m=A.analyze(s,sc()),gang=Number(ctx().gang),time=A.stamp(sc()),own=pending(m,gang);
    let item=own.find(i=>i.r.time>time)||own.find(i=>i.r.time<time);
    for(let n=1;!item&&n<5;n++)item=pending(m,(gang-1+n)%5+1)[0];
    item||=own[0];
    if(!item)return false;
    follow(s,item);
    notify(name(item.r)+' — '+item.label);
    return true;
  }
  function queue(){
    const s=ship(),gang=ctx().gang,list=pending(A.analyze(s,sc()),gang);
    show('Pendências do '+gang+'º terno · '+list.length);
    for(const item of list){
      const b=btn(name(item.r)+' — '+item.label,()=>{
        dialog.close();follow(s,item);
      },'pa-row');body.append(b);
    }
    if(!list.length)body.append(el('p','Nenhuma pendência para este terno nesta escala.'));
    else actions.append(btn('Ir à primeira →',()=>body.firstElementChild.click(),'pa-primary'));
  }
  const trail=el('div','','gang-bay-trail');
  function showBays(model,r,initial){
    const list=document.querySelector('.phrase-panel .period-strip');
    if(!list)return;
    if(list.nextElementSibling!==trail)list.after(trail);
    const normalize=A.bayFor(r.id),steps=[];
    function push(bay,row){
      if(!bay||steps.at(-1)?.bay===bay)return;
      steps.push({bay,row});
    }
    let uncertain=false;
    for(const row of model.records){
      if(row.gang!==r.gang||row.time>r.time||!row.data)continue;
      const events=row.n4.filter(e=>e.bay&&e.eq===row.equipment).sort((a,b)=>a.t-b.t);
      const places=[...new Set([...row.places].map(normalize).filter(Boolean))];
      const path=[];
      for(const {from,to} of row.routes){
        if(path.at(-1)!==from)path.push(from);
        path.push(to);
      }
      const observed=events.map(e=>normalize(e.bay)).filter((b,i,a)=>b&&b!==a[i-1]);
      let matched=0;
      for(const bay of path)if(observed[matched]===bay)matched++;
      if(observed.length&&matched!==observed.length){
        if(path[1]===observed[0])push(path[0],row);
        for(const bay of observed)push(bay,row);
        uncertain=false;
      }else if(path.length){
        for(const bay of path)push(bay,row);
        uncertain=row.routes.some((move,i)=>i&&move.from!==row.routes[i-1].to);
      }else if(places.length){
        uncertain=places.length>1;
        push(places.join(' / '),row);
      }
    }
    const end=A.label(r.time);
    const signature=JSON.stringify([r.key,initial,uncertain,steps.map(x=>[x.bay,x.row.time,x.row.equipment])]);
    if(trail.dataset.signature===signature)return;
    trail.dataset.signature=signature;
    trail.replaceChildren(el('strong','Bays · '+r.gang+'º terno'));
    if(!steps.length)trail.append(el('span',initial?'Inicial · '+initial:'Sem bay registrada'));
    steps.forEach(({bay,row},i)=>{
      if(i)trail.append(el('span','→','bay-arrow'));
      const last=i===steps.length-1;
      const chip=el('span',bay+(last?(uncertain?' · conferir ordem':' · última'):''));
      chip.title=row.date.split('-').reverse().join('/')+' · '+A.label(row.time)+' · '+row.equipment;
      if(last&&!uncertain)chip.className='bay-last';
      trail.append(chip);
    });
    trail.append(el('small','Até '+end));
    // No próximo quadro, junto com o layout que já vai acontecer.
    (window.requestAnimationFrame||(fn=>fn()))(()=>{trail.scrollLeft=trail.scrollWidth;});
  }
  function refresh(){
    const s=ship();if(!s||document.querySelector('.phrase-panel').hidden)return;
    const m=A.analyze(s,sc()),o=A.throughHour(s,sc()).overview,r=m.current.find(x=>x.key===key());
    if(!r)return;
    const location=o.lastKnown.get(r.equipment),pos=location?.bay,open=o.hatch.bays.filter(b=>b.open);
    const plan=Object.entries(window.vosPlan.bays(s.id)||{}).find(([bay])=>+bay===+pos)?.[1];
    const initial=A.bayFor(s.id)(m.options.positions?.[r.equipment]);
    showBays(m,r,initial);
    window.vosDeck?.refresh(s,m,r);
    const crane=r.equipment||'Sem equipamento';
    const current=location?.record?' · Bay '+pos:o.uncertain.has(r.equipment)?' · Conferir bay':initial&&!pos?' · Bay atual desconhecida':'';
    const start=btn(initial?'Bay inicial · '+initial:'Definir bay inicial',()=>A.openInitialBays(s,r.equipment),'pa-start');
    start.title='Editar as posições iniciais dos equipamentos de '+s.name;
    context.replaceChildren(el('strong',crane+current),start);
    if(plan)context.append(el('span','Previsto · Carga '+plan.LOAD+' · Descarga '+plan.DISCH));
    const work=window.vosWorkList?.byCrane(s.id,r.equipment);
    if(work)context.append(el('span','Lista '+work.label+' · Sequência prevista '+work.route.join(' → ')));
    for(const b of open){
      const close=btn('Fechar '+b.open+' · bay '+b.bay,()=>{
        if(openCode('HCT'))$('hct-form').querySelector('[data-bay="'+b.bay+'"]')?.click();
      });
      close.dataset.closeBay=b.bay;context.append(close);
    }
    for(const n of [20,40])if(o.gear[n].balance)context.append(btn('Em terra · '+o.gear[n].balance+' × '+n+' pés',()=>{
      if(openCode('GBM')&&$('gbm-quantity'))stock(o,n);
    }));
    const events=window.vosMoves?.summary(r,m.records);
    if(events)context.append(events);
    guideMoves(r,m.records,open,A.bayFor(s.id));
    const otherBays=[...context.querySelectorAll('[data-close-bay]')].filter(b=>b.dataset.closeBay!==pos);
    if(otherBays.length>1){
      const details=el('details','','other-hatches');
      details.append(el('summary','Tampas abertas em '+otherBays.length+' bays'),...otherBays);
      context.append(details);
    }
    const items=pending(m,r.gang);
    next.textContent='Pendências · '+items.length;
    next.hidden=!items.length;
    next.title='Ver pendências do '+r.gang+'º terno nesta escala · Alt+P abre a próxima';
    const panel=document.querySelector('.sheet-scroll')||document.querySelector('.excel-blocks');if(panel&&!balance.isConnected)panel.after(balance);
    const total=r.row.totalMinutes,unique=new Set(),intervals=r.extra.intervals||[];
    let duration=0;
    for(const i of intervals)for(let t=i.start;t<i.end;t++){unique.add(t);duration++;}
    balance.replaceChildren();
    const bar=el('div','','pa-track');
    for(const [code,min] of Object.entries(r.row.minutes)){
      const seg=el('i');seg.style.width=Math.min(100,min/60*100)+'%';seg.title=code+' · '+min+' min';bar.append(seg);
    }
    balance.append(el('strong',r.moves+' mov.'),bar,el('span',total+' min registrados'));
    if(total>60)balance.append(el('span','Excesso de '+(total-60)+' min','pa-warning'));
    if(duration>unique.size)balance.append(el('span','Sobreposição · '+(duration-unique.size)+' min','pa-warning'));
    if(total>=60&&r.moves)balance.append(el('span','Confira a produção de '+r.moves+' movimentos.','pa-warning'));
    if(total){
      const detail=el('details');detail.append(el('summary','Detalhar'),el('span',Object.entries(r.row.minutes).map(([c,n])=>c+' '+n+' min').join(' · ')));balance.append(detail);
    }
    const other=items.find(i=>i.r.time>r.time)||items.find(i=>i.r.time<r.time);
    if(other)balance.append(btn('Próxima pendência · '+A.label(other.r.time)+' →',()=>{
      if(key()===r.key)follow(s,other);
    },'pa-forward'));
  }
  let timer;
  // Digitação espera 140 ms; troca de hora atualiza logo após a tela pintar.
  let quietUntil=0;
  function schedule(delay=140){clearTimeout(timer);timer=setTimeout(refresh,Math.max(delay,quietUntil-performance.now()));}
  // Troca de período ou terno: atualiza junto com a grade, antes de ela se mover, e
  // deixa a próxima atualização para depois do movimento (periods.js).
  function settle(ms){clearTimeout(timer);refresh();quietUntil=performance.now()+ms;schedule(ms);}
  for(const event of ['vos-progress-updated','vos-analysis-settings','vos-launch-updated','vos-records-synced','vos-rates-updated'])window.addEventListener(event,()=>schedule());
  window.addEventListener('vos-view',e=>{if(e.detail==='phrases')schedule();else clearTimeout(timer);});
  let lastCrew='';
  window.addEventListener('vos-context',e=>{
    delete trail.dataset.signature;
    // Só limpa os painéis ao trocar de navio ou terno; entre horas o conteúdo é
    // substituído na atualização, sem piscar vazio.
    const crew=e.detail?.id+'/'+e.detail?.gang;
    if(crew!==lastCrew){lastCrew=crew;trail.replaceChildren();context.replaceChildren();guidance.replaceChildren();balance.replaceChildren();}
    schedule(30);
  });

  const stops=['CBR','WCY','WCB','SFT','WTH','JDL','UNS','WR','OTH'];
  const hh=h=>String(h).padStart(2,'0');
  function split(start,end){
    if(!(end>start)||end-start>24*hour)throw Error('Confira o intervalo. O limite é de 24 horas.');
    const slots=[];
    for(let time=Math.floor(start/hour)*hour;time<end;time+=hour)
      slots.push({time,start:Math.max(0,(start-time)/60000),end:Math.min(60,(end-time)/60000)});
    return slots;
  }
  function intervalPlan(s,gangs,code,phrase,start,end,replace){
    const plan=snapshot(),d=plan.data;
    const settings=d.analysis[s.id]??={};settings.extra??={};
    const lines=[];
    if(!gangs.length||!phrase.trim())throw Error('Selecione os ternos e informe a frase.');
    if(!stops.includes(code)||new Set(gangs).size!==gangs.length||gangs.some(g=>!Number.isInteger(g)||g<1||g>5))throw Error('Confira a paralisação e os ternos.');
    const cleaned=phrase.trim().replace(new RegExp('^'+code+'\\s*:\\s*','i'),'').trim();
    if(!cleaned||/^[a-z]{2,4}\s*:/i.test(cleaned))throw Error('Digite apenas a descrição da paralisação, sem outra sigla.');
    if(/[\r\n]/.test(phrase.trim()))throw Error('Use uma única frase para o intervalo.');
    for(const slot of split(start,end))for(const gang of gangs){
      const r=period(s.id,gang,slot.time),k=A.keyOf(r),prior=d.texts[k]||'',extra=settings.extra[k]??={bays:[],intervals:[]};
      const context={id:s.id,gang,equipment:s.equipment?.[gang-1]||''};
      const before=E.snapshot(context,k,prior,R.summarizeOccurrences(prior),true);
      d.bases[k]??={equipment:before.equipment,rates:E.configuredRates()};
      const list=extra.intervals??=[];
      const mins=slot.end-slot.start,old=before.minutes[code]||0;
      if(list.some(i=>i.start<slot.end&&slot.start<i.end))throw Error(name(r)+' · Já há uma parada nesse intervalo. Confira o início e o fim.');
      if(before.invalid.includes(code))throw Error(name(r)+' · Corrija o tempo de '+code+'.');
      const pattern=new RegExp('^\\s*'+code+'\\s*:','i');
      let entries=prior.split('\n');
      const exists=entries.some(l=>pattern.test(l))||old;
      const substitute=exists&&replace&&!list.some(i=>i.code===code);
      const total=mins+(substitute?0:old);
      if(total>60)throw Error(name(r)+' · '+code+' ultrapassa 60 minutos. Confira o valor anterior.');
      if(substitute)entries=entries.filter(l=>!pattern.test(l));
      const line=code+': '+cleaned;
      if(!entries.includes(line))entries.push(line);
      d.texts[k]=R.groupSameCodes(entries.join('\n').trim());
      (d.values[k]??={})[code]=E.format(total);
      list.push({code,start:slot.start,end:slot.end});
      lines.push(name(r)+' · '+code+' '+E.format(old)+' → '+E.format(total)+(substitute?' · substituir frase e tempo':exists?' · manter anterior':'')+
        (before.totalMinutes-old+total>60?' · soma da hora acima de 60 min':''));
    }
    return {plan,lines};
  }
  function stopDialog(initial='CBR',onlyHistory=false,gap=null){
    const s=ship(),time=gap?.a??A.stamp(sc()),date=new Date(time).toISOString().slice(0,10);
    show(onlyHistory?'Frases do histórico':'Registrar intervalo');
    const code=el('select'),phrase=el('textarea'),history=el('div','','pa-learn');
    if(gap){
      body.append(el('p',s.name+' · '+ctx().gang+'º terno · '+(gap.b-gap.a)/minute+' min sem movimentos no N4. Confira se houve parada e se o tempo já foi lançado.'));
      if(gap.detail)body.append(el('p',gap.detail,'pa-preview'));
      if(gap.hint)body.append(el('p',gap.hint+' Ajuste o início e o fim conforme a parada real.'));
      code.add(new Option('Selecione o motivo',''));
    }
    const guided={HCT:'Abertura ou fechamento de tampas',CMO:'Translado / casaria',HSC:'Passagem de serviço',WCH:'Remoção na praça',HLT:'Excesso de carga',GBM:'Gearbox'};
    let stopList=code;
    if(gap){
      const operations=el('optgroup');
      operations.label='Operações com preenchimento guiado';
      for(const [c,title] of Object.entries(guided))operations.append(new Option(c+' · '+title,c));
      stopList=el('optgroup');stopList.label='Paralisações por intervalo';
      code.append(operations,stopList);
    }
    for(const c of stops)stopList.append(new Option(c+' · '+E.descriptions[c],c));
    code.value=initial;phrase.rows=2;
    const start=input('time',hh(new Date(time).getUTCHours())+':00'),end=input('time','');
    if(gap){start.value=hhmm(gap.a);end.value=hhmm(gap.b);}
    const times=el('div','','pa-flex'),gangs=el('div','','pa-flex'),replace=input('checkbox','yes');
    const boxes=Array.from({length:5},(_,i)=>{
      const cb=input('checkbox',String(i+1));cb.checked=i+1===ctx().gang;
      gangs.append(label((i+1)+'º terno ',cb));return cb;
    });
    gangs.append(btn('Ternos em uso',()=>{
      const r={...ctx(),...sc()},active=new Set([r.gang]);
      for(const row of window.vosExport.records(s))if(row.date===r.date&&row.shift===r.shift&&window.vosStatement.requested(row,true,s))active.add(row.gang);
      for(const b of boxes){
        const gang=+b.value,slot={...r,gang};
        const assigned=E.equipmentFor({equipment:s.equipment?.[gang-1]},A.keyOf(slot));
        b.checked=active.has(gang)||window.vosStatement.requested(slot,!!assigned,s);
      }
      invalidate();
    }));
    times.append(label('Início · '+A.dateLabel(time),start),label('Fim',end));
    const preview=el('div','','pa-preview');
    body.append(label(gap?'O que aconteceu?':'Paralisação',code));
    const intervalStart=body.children.length;
    if(!onlyHistory)body.append(times,gangs);
    body.append(label('Frase para o VOS',phrase),history);
    if(!onlyHistory)body.append(label('Substituir frase e tempo desta sigla quando não houver intervalo registrado ',replace),preview);
    const submit=btn(onlyHistory?'Adicionar frase':'Conferir distribuição',apply,'pa-primary');
    actions.append(submit);
    const intervalFields=Array.from(body.children).slice(intervalStart);
    const note=el('small'),next=btn('',()=>{
      if(!guided[code.value])return;
      dialog.close();
      openCode(code.value);
    },'pa-primary');
    if(gap){body.append(note);actions.append(next);}
    if(gap)actions.append(btn('Ignorar nesta sessão',()=>{dismissed.add(gap.id);dialog.close();refresh();}));
    let draft;
    function invalidate(){draft=null;status.textContent='';preview.replaceChildren();submit.textContent=onlyHistory?'Adicionar frase':'Conferir distribuição';}
    body.oninput=body.onchange=invalidate;
    dialog.addEventListener('close',()=>{body.oninput=body.onchange=null;},{once:true});
    async function suggest(){
      const c=code.value;
      if(gap){
        const isGuided=!!guided[c];
        for(const field of [...intervalFields,submit])field.style.display=c&&!isGuided?'':'none';
        next.style.display=isGuided?'':'none';
        note.style.display=isGuided?'':'none';
        if(isGuided){
          next.textContent='Preencher '+c+' →';
          note.textContent='O registro será feito na hora selecionada. Os minutos do intervalo não serão somados automaticamente.';
          return;
        }
      }
      if(!c){phrase.value='';history.replaceChildren();return;}
      phrase.value=R.phraseFor(c).replace(/^[^:]+:\s*/,'');
      history.replaceChildren();
      const data=await window.vosLearning(c);
      if(c!==code.value)return;
      const ref=data.patterns.find(p=>p.crane===ctx()?.equipment?.slice(0,3)&&p.samples.length>=3);
      if(ref)history.append(el('small','Mediana no histórico · '+ref.median.toFixed(1)+' min por ocorrência. Confira a duração real.'));
      if(!data.phrases.length)history.append(el('small','Sem exemplos desta sigla. Importe arquivos em Aprendizado.'));
      else history.append(el('small','Exemplos da equipe · selecione e revise antes de usar'));
      for(const g of data.phrases)history.append(btn(g.count+'× · '+g.line,()=>{phrase.value=g.line.replace(/^[^:]+:\s*/,'');invalidate();phrase.focus();}));
    }
    code.onchange=()=>{invalidate();suggest();};suggest();
    function apply(){
      try{
        if(!code.value)throw Error('Escolha o motivo da parada.');
        if(onlyHistory){
          if(!phrase.value.trim()||/[\n\r]/.test(phrase.value))throw Error('Informe uma frase em uma linha.');
          const text=$('phrase-result');text.value=R.groupSameCodes([text.value,code.value+': '+phrase.value.trim()].filter(Boolean).join('\n'));
          text.dispatchEvent(new Event('input',{bubbles:true}));dialog.close();return;
        }
        if(draft){commit(draft.plan);dialog.close();notify(s.name+' · '+code.value+' · '+draft.lines.length+' lançamento(s) salvo(s)');return;}
        if(!start.value||!end.value||start.value===end.value)throw Error('Informe início e fim diferentes.');
        const a=Date.parse(date+'T'+start.value+'Z'),b=Date.parse(date+'T'+end.value+'Z')+(end.value<start.value?24*hour:0);
        draft=intervalPlan(s,boxes.filter(b=>b.checked).map(b=>+b.value),code.value,phrase.value,a,b,replace.checked);
        preview.replaceChildren(el('strong',(b-a)/60000+' min por terno'+(end.value<start.value?' · termina no dia seguinte':'')),...draft.lines.map(t=>el('div',t)));
        submit.textContent='Confirmar '+draft.lines.length+' lançamento(s)';status.textContent='';
      }catch(e){invalidate();error(e);}
    }
  }
  const extras=el('details','','pa-more'),menu=el('div');
  const oldImport=btn('Outros formatos N4',()=>window.vosMoves.open());
  oldImport.id='n4-select-columns';
  menu.append(btn('Frases do histórico',()=>stopDialog('CBR',true)),oldImport,$('open-summary'),$('phrase-edit'));
  extras.append(el('summary','Mais'),menu);
  menu.addEventListener('click',()=>{extras.open=false;});
  document.addEventListener('click',e=>{if(!extras.contains(e.target))extras.open=false;});
  extras.onkeydown=e=>{if(e.key==='Escape'){extras.open=false;extras.firstChild.focus();e.stopPropagation();}};
  commands.append(btn('Registrar intervalo',()=>stopDialog(),'pa-primary'),
    next,extras);
  window.vosAssistant={nextPending,gapDefault,gapMinutes,saveGapMinutes,movementGaps,stopDialog,guide,intervals,intervalPlan,split,commit,snapshot,period,ship,el,btn,label,show,body,status,actions,dialog,error,refresh,settle,name,notify};
})();
