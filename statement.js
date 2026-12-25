(()=>{
  'use strict';
  const {el,btn,period,ship:currentShip}=window.vosAssistant;
  const A=window.vosAnalysis,E=window.vosExcel,H=window.gangHours;
  const hour=3600000,block=6*hour;
  const ctx=()=>({...window.getGangPhraseContext(),...window.getVosSchedule()});
  const key=r=>r.gang+'/'+r.date+'/'+r.shift;
  const start=r=>A.stamp({...r,hour:0});
  const range=t=>new Date(t).toISOString().slice(11,16)+' – '+new Date(t+block).toISOString().slice(11,16);
  const iso=t=>new Date(t).toISOString().slice(0,16);
  const duration=m=>Number.isFinite(m)&&m>=0?E.format(Math.round(m)):'—';
  const fmt=v=>Number.isFinite(v)?v.toLocaleString('pt-BR',{maximumFractionDigits:2,minimumFractionDigits:2}):'—';
  const rate=(moves,min)=>min>0?fmt(60*moves/min):'—';
  const names=['1ST','2ND','3RD','4TH','5TH'];
  const announce=()=>window.dispatchEvent(new Event('vos-rates-updated'));
  const panel=document.querySelector('.phrase-panel'),schedule=panel.querySelector('.phrase-schedule');
  const tabs=document.getElementById('terno-selector'),nav=el('div','','book-nav');
  const main=el('section','','book-main'),summary=el('div','','book-summary'),warning=el('div','','book-warning');
  const home=btn('Resumo',openMain);
  home.setAttribute('aria-pressed','false');
  schedule.before(nav,main);nav.append(home,tabs);
  const showPeriods=btn('16 períodos',periods);
  const check=btn('Conferir VOS',status);
  nav.append(showPeriods,check);
  const dialog=el('dialog','','book-dialog');
  document.body.append(dialog);
  let data;
  function popup(title){
    dialog.classList.remove('period-view');
    const head=el('div','','book-head'),close=btn('×',()=>dialog.close());
    close.setAttribute('aria-label','Fechar');
    head.append(el('strong',title),close);dialog.replaceChildren(head);
    if(!dialog.open)dialog.showModal();
    dialog.scrollTop=0;
  }
  function save(patch){
    const ship=currentShip();
    if(!window.updateVosShip(ship.id,patch)){
      popup('Não foi possível salvar');dialog.append(el('p','Confira o armazenamento e se outra aba alterou o navio.'));return false;
    }
    announce();return true;
  }
  function requested(r,filled,ship=currentShip()){
    return ship?.vos?.requests?.[key(r)]??filled;
  }
  function shifts(ship,entries,gang){
    const all=new Set(entries.filter(p=>!gang||p.gang===gang).map(key));
    for(const [k,v] of Object.entries(ship?.vos?.requests||{})){
      if(v&&(!gang||k.startsWith(gang+'/')))all.add(k);
    }
    return all.size;
  }
  function slots(ship,gang){
    const list=[];
    for(const k of Object.keys(ship?.vos?.requests||{})){
      const [g,date,s]=k.split('/');
      if(+g===gang)list.push(start({date,shift:+s}));
    }
    return list.filter(Number.isFinite);
  }
  function confirmRequest(select,value,r=ctx(),done=()=>{}){
    const item=data?.items.get(start(r));
    panel.querySelector('.req-confirm')?.remove();
    dialog.querySelector('.req-confirm')?.remove();
    const apply=()=>{if(request(value,r))done();};
    if(value||!item?.hours){apply();return;}
    select.value=select.classList.contains('req-select')?'REQUESTED':'1';
    const notice=el('div','','req-confirm');
    const cancel=btn('Cancelar',()=>{notice.remove();select.focus();});
    const confirm=btn('Marcar NOT REQUESTED',()=>{
      notice.remove();select.value=select.classList.contains('req-select')?'NOT REQUESTED':'0';apply();
    });
    notice.append(el('span',r.gang+'º terno · '+A.dateLabel(start(r))+' · '+range(start(r))+' — Excluir este período dos totais e do Excel? Os registros serão mantidos.'),cancel,confirm);
    if(select.closest('.book-period'))select.closest('.book-period').after(notice);
    else H.bar.before(notice);
    cancel.focus();
  }
  function request(value,r=ctx()){
    const ship=currentShip(),vos={...ship.vos};
    vos.requests={...vos.requests,[key(r)]:value};
    if(!vos.start)vos.start=Math.min(start(r),data?.origin??start(r));
    return save({vos});
  }
  function gut(r,row,adj,states){
    if(!row.equipment||!row.hasData||!adj.outside)return 0;
    if(adj.gut!=null&&!adj.manualTime&&!Object.hasOwn(H.read(r),'first'))return adj.gut;
    const time=A.stamp(r),ship=currentShip();
    const occupied=dt=>{
      for(let gang=1;gang<=5;gang++){
        const k=A.keyOf(period(r.id,gang,time+dt*hour));
        const other=E.mphData(k);
        const local=gang===r.gang&&states?.[r.hour+dt];
        const assigned=local?local.hasData:data?.id===r.id&&data.keys.has(k);
        if(assigned&&(other?.second===row.equipment||E.equipmentFor({equipment:ship.equipment?.[gang-1]},k)===row.equipment))return true;
      }
      return false;
    };
    const first=H.times?H.times(r,adj).first:H.read(r).first??adj.first;
    const lead=adj.change==='ENTROU'?adj.changeMinute:first>=time&&first<time+hour?Math.round((first-time)/60000):0;
    const before=Math.min(adj.outside,lead||0);
    return (occupied(-1)?0:before)+(occupied(1)||adj.second?0:adj.outside-before);
  }
  function setNavigation(summaryOpen){
    for(const [id,on] of [['nav-summary',summaryOpen],['nav-phrases',true]]){
      const n=document.getElementById(id);n.classList.toggle('active',on);
      if(on)n.setAttribute('aria-current','page');else n.removeAttribute('aria-current');
    }
  }
  window.addEventListener('vos-view',e=>{
    if(e.detail!=='phrases'){
      document.getElementById('nav-summary').classList.remove('active');
      document.getElementById('nav-summary').removeAttribute('aria-current');
    }
  });
  // Resumo do navio com alterações não salvas: ao sair pelo botão, pergunta; ao
  // trocar de navio/terno, salva sozinho (ou avisa se algo impede).
  let pendingBook=null;
  (window.vosPendingEdits||=[]).push(()=>!!pendingBook?.dirty());
  function leave(){
    if(pendingBook?.dirty()){
      if(!confirm('Os dados do navio têm alterações não salvas.\n\nOK: salvar e voltar ao terno\nCancelar: continuar editando'))return;
      if(!pendingBook.save())return;
    }
    close();
  }
  function close(){
    if(pendingBook?.dirty()){
      const ok=pendingBook.save();
      window.vosAssistant?.notify?.(ok?'Dados do navio salvos automaticamente.':'Dados do navio não salvos: confira o nome e First/Last Move.');
    }
    pendingBook=null;
    panel.querySelector('.req-confirm')?.remove();
    if(document.body.dataset.view==='phrases')setNavigation(false);
    panel.classList.remove('book-open');home.setAttribute('aria-pressed','false');
  }
  window.addEventListener('vos-context',close);
  function periods(){
    popup('Períodos · '+names[ctx().gang-1]+' GANG');
    dialog.classList.add('period-view');
    const r=ctx(),ship=currentShip(),base=data.origin;
    const form=el('form','','start-picker'),date=el('input'),shift=el('select');
    date.type='date';date.required=true;date.value=iso(base).slice(0,10);date.setAttribute('aria-label','Data inicial');
    for(const n of [7,13,19,1])shift.append(new Option(range(n*hour),n));
    shift.value=new Date(base).getUTCHours();shift.setAttribute('aria-label','Escala inicial');
    form.append(el('b','1º período'),date,shift,el('button','Aplicar'));
    const info=el('p','A escala inicial vale para todos os ternos. Os registros mantêm a data e a hora originais.');
    form.onsubmit=e=>{
      e.preventDefault();const t=start({date:date.value,shift:+shift.value});
      if(!Number.isFinite(t)||data.entries.some(p=>start(p)<t||start(p)>=t+16*block)){
        info.textContent='Há registros fora desse intervalo de 16 períodos. Confira a data inicial.';return;
      }
      if(save({vos:{...ship.vos,start:t}})){
        const p=period(r.id,r.gang,t);window.vosRecords.switchHour(p.date,p.shift,0);periods();
      }
    };
    dialog.append(form,info);
    const grid=el('div','','scale-table');
    const codes=[...E.copyFields.moves,'GUT',...E.copyFields.stops,'TOTAL'];
    const head=el('div','','scale-row scale-label');
    for(const name of ['HORA','CRANE','DRIVER',...codes,'TROCA'])head.append(el('b',name));
    grid.append(head);dialog.append(grid);
    for(let i=0;i<16;i++){
      const t=base+i*block,p=period(r.id,r.gang,t),stats=data.items.get(t);
      const line=el('div','','book-period'),go=btn((i+1)+'º  ·  '+A.dateLabel(t)+'   '+range(t),()=>{
        close();dialog.close();window.vosRecords.switchHour(p.date,p.shift,0);
      });
      if(start(r)===t)line.classList.add('current');
      const req=el('select');req.setAttribute('aria-label','REQ do '+(i+1)+'º período');
      req.append(new Option('NOT REQUESTED','0'),new Option('REQUESTED','1'));
      req.value=requested(p,!!stats?.hours,ship)?'1':'0';
      const group=el('section','','scale-group'),body=el('div'),toggle=el('button');
      function expand(open){
        body.hidden=!open;
        toggle.textContent=open?'Recolher':'Ver horas';
        toggle.setAttribute('aria-expanded',String(open));
      }
      toggle.onclick=()=>expand(body.hidden);
      req.onchange=()=>confirmRequest(req,req.value==='1',p,()=>{group.classList.toggle('scale-on',req.value==='1');expand(req.value==='1');});
      line.append(go,req,el('span',(stats?.hours||0)+'/6 h'),toggle);
      group.classList.toggle('scale-on',req.value==='1');
      const totals={};
      for(let j=0;j<6;j++){
        const slot={...p,hour:j},adj=H.adjust(A.keyOf(slot)),row=stats?.mph[j];
        const time=t+j*hour;
        const cells=btn('',()=>{
          close();dialog.close();window.vosRecords.switchHour(slot.date,slot.shift,j);
          panel.querySelector('.sheet-scroll').scrollIntoView?.({block:'nearest'});
        },'scale-row');
        cells.title='Preencher '+A.label(time);
        const nums={...row?.values,...row?.minutes};
        if(row?.hasData){
          nums.TOTAL=E.copyFields.stops.reduce((s,c)=>s+(nums[c]||0),0);
          nums.GUT=gut(slot,row,adj)||undefined;
        }
        for(const [k,n] of [['LOAD',adj.load2],['DISCH',adj.disch2]])if(n)totals[k]=(totals[k]||0)+n;
        const display=(c,n)=>n==null?'':['LOAD','DISCH','GBM','HCM','HLL'].includes(c)?n:duration(n);
        cells.append(el('b',A.label(time)),el('span',row?.hasData?row.equipment:''),el('span',H.driverAt(slot)));
        for(const c of codes){
          if(nums[c]!=null)totals[c]=(totals[c]||0)+nums[c];
          cells.append(el('span',display(c,nums[c])));
        }
        cells.append(el('span',adj.change||''));body.append(cells);
        if(j===5){
          const sum=el('div','','scale-row scale-total');
          sum.append(el('b','TOTAL'),el('span'),el('span'));
          for(const c of codes)sum.append(el('b',display(c,totals[c])));
          body.append(sum);
        }
      }
      expand(req.value==='1');
      group.append(line,body);grid.append(group);
    }
  }
  function review(ship,records=window.vosExport.records(ship),origin=ship.vos?.start??(records.length?start(records[0]):0)){
    const issues=[];
    const entries=records.filter(p=>requested(p,true,ship)).map(p=>({...p,adjust:H.adjust(p.key)}));
    const volume=window.vosMph.gross(entries).volume;
    const vos=ship.vos||{},checks=[],groups=new Map(),equipment=new Map();
    const fields={name:'Vessel Name',line:'Line Operator',voyage:'Voyage',service:'Service',berth:'Pier',side:'Berthing Side',loa:'LOA'};
    const gaps=Object.entries(fields).filter(([k])=>!(ship[k]||vos[k])).map(([,v])=>v);
    if(gaps.length)checks.push('Vessel information · '+gaps.join(', '));
    const times=['Pilot (pier)','Berthed','First Move','Last Move','Pilot (bar)','Unberthed'].filter((_,i)=>!vos['C'+(12+i)]);
    if(times.length)checks.push('Berthing information · '+times.join(', '));
    const order=[vos.C13,vos.C14,vos.C15,vos.C17].filter(Boolean);
    if(order.some((t,i)=>i&&order[i-1]>t))checks.push('Confira a ordem de Berthed, First Move, Last Move e Unberthed.');
    for(const k of ['LOAD','DISCH','HCM']){
      const done=volume[k],expected=ship.predicted?.[k];
      if(expected!==done)checks.push(k+' · '+done+' registrados · '+(expected==null?'sem previsão':expected+' previstos'));
    }
    for(const p of records){
      if(!requested(p,true,ship))continue;
      if(!groups.has(key(p)))groups.set(key(p),new Set());
      groups.get(key(p)).add(p.hour);
      for(const eq of [p.row.equipment,p.mph.second].filter(Boolean)){
        const k=p.time+'/'+eq;
        if(!equipment.has(k))equipment.set(k,[]);
        equipment.get(k).push(p);
      }
    }
    for(const p of records){
      const text=new Set(p.row.issues);
      if(!requested(p,true,ship))text.add('NOT REQUESTED com lançamentos');
      if(!p.row.equipment)text.add('Falta CRANE');
      else if(!p.driver)text.add('Falta DRIVER');
      if(p.row.equipment&&!p.row.totalMinutes&&!Object.values(p.row.values).some(Boolean)&&!p.mph.load2&&!p.mph.disch2)text.add('Guindaste sem movimento ou paralisação');
      if(p.mph.change&&(!Number.isFinite(p.mph.changeMinute)||p.mph.change==='TROCA'&&(!p.mph.second||p.mph.second===p.row.equipment)))text.add('Confira a alteração de guindaste');
      for(const eq of [p.row.equipment,p.mph.second].filter(Boolean)){
        const list=equipment.get(p.time+'/'+eq)||[];
        if(list.length>1&&!(list.length===2&&list.some(x=>x.mph.change==='SAIU')&&list.some(x=>x.mph.change==='ENTROU')))text.add(eq+' em mais de um terno sem SAIU / ENTROU');
      }
      if(p.row.totalMinutes&&!p.text.trim())text.add('Paralisação sem observações');
      if(p.row.totalMinutes+(H.adjust(p.key).outside||0)>60)text.add('Tempo acima de 60 min');
      if(p.time<origin||p.time>=origin+16*block)text.add('Fora dos 16 períodos');
      if(text.size)issues.push([p,[...text].join(' · ')]);
    }
    for(const [k,v] of Object.entries(ship.vos?.requests||{})){
      if(v&&!groups.has(k))groups.set(k,new Set());
    }
    const completion=[];
    for(const [k,hours] of groups){
      const [g,date,shift]=k.split('/'),gang=+g;
      const slot={gang,date,shift:+shift,hour:0};
      const missing=Array.from({length:6},(_,i)=>i).filter(i=>!hours.has(i));
      if(missing.length)completion.push([{...slot,hour:missing[0],time:start(slot)+missing[0]*hour},'REQUESTED sem lançamento · '+missing.map(i=>A.label(start(slot)+i*hour)).join(', ')]);
    }
    for(const gang of new Set([...groups.keys()].map(k=>+k.split('/')[0]))){
      const list=records.filter(p=>p.gang===gang&&requested(p,true,ship));
      if(!list.length)continue;
      const {first,last}=H.times(list[0],{first:list[0].mph.first,last:list.at(-1).mph.last});
      const containers=list.filter(p=>p.row.values.LOAD||p.row.values.DISCH);
      const a=containers[0],b=containers.at(-1);
      const missingLast=vos.C15&&!last;
      if(!first||missingLast)completion.push([list[0],'Falta '+[!first?'FIRST CNTR':'',missingLast?'LAST CNTR':''].filter(Boolean).join(' e ')]);
      if(first&&a&&(first<a.time||first>=a.time+hour))issues.push([a,'FIRST CNTR fora da primeira hora com contêiner']);
      if(last&&b&&(last<=b.time||last>b.time+hour))issues.push([b,'LAST CNTR fora da última hora com contêiner']);
    }
    return {issues,completion,checks};
  }
  function status(){
    const ship=currentShip();
    popup('Conferir VOS · '+ship.name);
    const {issues,completion,checks}=review(ship,window.vosExport.records(ship),data.origin);
    dialog.append(el('p',issues.length?issues.length+' lançamento(s) para conferir.':'Sem inconsistências nas horas lançadas.'));
    for(const [p,msg] of issues){
      const go=btn(p.gang+'º terno · '+A.dateLabel(p.time)+' · '+A.label(p.time)+'  —  '+msg,()=>{
        close();dialog.close();window.vosRecords.open(ship,p);
      },'book-issue');
      dialog.append(go);
    }
    if(completion.length||checks.length){
      const box=el('details'),title=el('summary','Conferir no fechamento ('+(completion.length+checks.length)+')');
      box.open=!issues.length;box.append(title);
      for(const [p,msg] of completion)box.append(btn(p.gang+'º terno · '+A.dateLabel(p.time)+' · '+msg,()=>{
        close();dialog.close();window.vosRecords.open(ship,p);
      },'book-issue'));
      for(const msg of checks)box.append(btn(msg,()=>{dialog.close();if(!panel.classList.contains('book-open'))openMain();},'book-issue'));
      dialog.append(box);
    }
  }
  function field(name,input){
    const label=el('label',name);label.append(input);return label;
  }
  function operator(slot){
    popup('DRIVER · '+names[slot.gang-1]+' GANG · '+A.label(A.stamp(slot)));
    const form=el('form','','start-picker'),input=el('input');
    input.required=true;input.maxLength=64;input.placeholder='Nome do operador';
    form.append(input,el('button','Aplicar'));
    form.onsubmit=e=>{
      e.preventDefault();
      const name=input.value.trim();if(!name)return;
      const list=document.getElementById('sheet-driver-list');
      if(list&&![...list.options].some(o=>o.value===name))list.append(new Option(name,name));
      H.setDriver(slot,name);dialog.close();
    };
    dialog.append(form);input.focus();
  }
  // TROCA / SAIU / ENTROU segue as colunas AH:AL do VOS 4.0:
  // ENTROU 00–59 min (antes fica fora do terno), SAIU e TROCA 01–60 min.
  // Na TROCA, LOAD/DISCH da grade são só do 1º guindaste; o 2º vai em AK/AL.
  const pretty=eq=>eq?eq.replace(/^([A-Z]+)(\d+)$/,'$1 $2'):'';
  const gangName=g=>g+'º terno';
  const kinds={
    TROCA:'TROCA · trocou de guindaste dentro da hora',
    SAIU:'SAIU · o guindaste saiu deste terno',
    ENTROU:'ENTROU · o guindaste entrou neste terno'
  };
  function change(){
    const r=ctx(),k=A.keyOf(r),t=A.stamp(r),old=E.mphData(k)||{},row=data.items.get(start(r)).mph[r.hour];
    const eq=row.equipment,ship=currentShip(),label=A.label(t);
    popup('Alteração de guindaste · '+gangName(r.gang)+' · '+label);
    const form=el('form','','change-form'),type=el('select'),clock=el('input'),second=el('select'),load=el('input'),disch=el('input');
    type.append(new Option('Sem alteração',''));
    for(const [a,text] of Object.entries(kinds))type.append(new Option(text,a));
    type.value=old.change||'';clock.type='time';
    if(Number.isFinite(old.changeMinute))clock.value=iso(t+old.changeMinute*60000).slice(11);
    for(const item of E.equipmentOptions)if(item!==eq||!item)second.append(new Option(pretty(item)||'Selecione',item));
    second.value=old.second||'';
    for(const input of [load,disch]){input.type='number';input.min=0;input.max=999;input.placeholder='0';}
    load.value=old.load2||'';disch.value=old.disch2||'';
    const head=el('p','','change-crane'),msg=el('div','','change-preview'),submit=el('button','Salvar alteração');
    head.append('Guindaste desta hora: ',el('b',pretty(eq)||'nenhum · escolha na coluna CRANE'));
    const swapFields=[field('2º guindaste',second),field('LOAD do 2º',load),field('DISCH do 2º',disch)];
    form.append(head,field('O que houve?',type),field('Horário',clock),...swapFields,msg,submit);
    const clockAt=min=>iso(t+min*60000).slice(11);
    const minute=()=>{
      if(!clock.value)return NaN;
      const [h,m]=clock.value.split(':').map(Number);
      return (h*60+m-t/60000%1440+1440)%1440;
    };
    const valid=(a,min)=>Number.isFinite(min)&&min<=(a==='ENTROU'?59:60)&&(min>0||a==='ENTROU');
    function preview(){
      const a=type.value,min=minute(),swap=a==='TROCA';
      clock.disabled=!a;clock.required=!!a;
      for(const n of [second,load,disch])n.disabled=!swap;
      for(const f of swapFields)f.hidden=!swap;
      second.required=swap;
      msg.replaceChildren();msg.className='change-preview';
      if(!a)return;
      if(!eq){msg.classList.add('bad');msg.append(el('span','Escolha o guindaste desta hora na coluna CRANE antes de registrar.'));return;}
      if(!clock.value){msg.append(el('span',a==='ENTROU'?'Informe a hora em que o guindaste entrou.':a==='SAIU'?'Informe a hora em que o guindaste saiu.':'Informe a hora da troca.'));return;}
      if(!valid(a,min)){msg.classList.add('bad');msg.append(el('span','O horário deve estar dentro de '+label+(a==='ENTROU'?' (de '+clockAt(0)+' a '+clockAt(59)+').':' (de '+clockAt(1)+' a '+clockAt(60)+').')));return;}
      const line=(text,strong)=>{const p=el('span');p.append(el('b',strong),' '+text);return p;};
      if(a==='SAIU'){
        msg.append(line('trabalhou de '+clockAt(0)+' até '+clockAt(min)+' ('+min+' min). Os outros '+(60-min)+' min ficam fora do terno.',pretty(eq)),
          el('small','Se ele foi para outro terno, registre ENTROU lá às '+clockAt(min)+'. Depois de salvar, o VOS sugere isso.'));
      }else if(a==='ENTROU'){
        msg.append(line('entrou às '+clockAt(min)+' e trabalhou até '+clockAt(60)+' ('+(60-min)+' min). Os '+min+' min anteriores ficam fora do terno.',pretty(eq)),
          el('small','Se ele veio de outro terno, registre SAIU lá às '+clockAt(min)+'. Depois de salvar, o VOS sugere isso.'));
      }else{
        const other=pretty(second.value)||'2º guindaste';
        msg.append(line('de '+clockAt(0)+' a '+clockAt(min)+' → ',pretty(eq)),line('de '+clockAt(min)+' a '+clockAt(60)+'.',other),
          el('small','Na grade, LOAD e DISCH são só do '+pretty(eq)+'. Informe aqui os movimentos do '+other+'.'));
      }
    }
    for(const n of [type,clock,second])for(const ev of ['input','change'])n.addEventListener(ev,preview);
    type.onchange=preview;preview();
    form.onsubmit=e=>{
      e.preventDefault();
      const min=minute(),a=type.value,swap=a==='TROCA';
      if(a&&!eq){preview();return;}
      if(a&&!valid(a,min)){preview();return;}
      const mph={...old,change:a,changeMinute:a?min:undefined,second:swap?second.value:'',share:swap?min/60:1,
        load2:swap?+load.value:0,disch2:swap?+disch.value:0,manualTime:false,outside:0,gut:undefined};
      if(!E.saveMph(k,mph)){msg.className='change-preview bad';msg.textContent='Não foi possível salvar a alteração.';return;}
      const steps=a?followUps(r,eq,a,min,second.value,ship):[];
      if(!steps.length){dialog.close();return;}
      showFollowUps(a,min,steps,clockAt);
    };
    dialog.append(form);
  }
  // Próximos passos depois de salvar: o par SAIU/ENTROU no outro terno
  // e o guindaste das horas seguintes deste terno.
  function followUps(r,eq,a,min,secondEq,ship){
    const steps=[],gangs=Math.max(1,Math.min(5,Number(ship?.gangs)||1));
    const slotOf=g=>({...r,gang:g}),keyFor=g=>A.keyOf(slotOf(g));
    const context=g=>({id:r.id,gang:g,equipment:ship?.equipment?.[g-1]||''});
    const craneAt=(g,key)=>E.equipmentFor(context(g),key);
    const clockAt=m=>iso(A.stamp(r)+m*60000).slice(11);
    const nextKey=E.nextHourKey(keyFor(r.gang));
    const pair=(want,crane)=>{
      let found=false;
      for(let g=1;g<=gangs;g++){
        if(g===r.gang||craneAt(g,keyFor(g))!==crane)continue;
        found=true;
        const k=keyFor(g),other=E.mphData(k)||{};
        if(other.change===want&&other.changeMinute===min){steps.push({done:true,text:want+' do '+pretty(crane)+' no '+gangName(g)+' já está às '+clockAt(min)+'.'});continue;}
        if(other.change&&other.change!==want){steps.push({note:true,text:'O '+gangName(g)+' tem '+other.change+' nesta hora. Confira se o '+pretty(crane)+' passou por lá.'});continue;}
        steps.push({text:'Registrar '+want+' do '+pretty(crane)+' no '+gangName(g)+' às '+clockAt(min),run:()=>E.saveMphFor(context(g),k,
          {...other,change:want,changeMinute:min,second:'',share:1,load2:0,disch2:0,manualTime:false,outside:0,gut:undefined})});
        // O terno do par também precisa da sequência certa nas horas seguintes.
        const after=E.nextHourKey(k),then=after&&craneAt(g,after);
        if(want==='ENTROU'&&after&&then!==crane)steps.push({text:'Seguir com '+pretty(crane)+' nas próximas horas do '+gangName(g),run:()=>E.setEquipment(context(g),after,crane)});
        if(want==='SAIU'&&after&&then===crane)steps.push({text:'Tirar o '+pretty(crane)+' das próximas horas do '+gangName(g),run:()=>E.setEquipment(context(g),after,'')});
      }
      return found;
    };
    if(a==='SAIU'){
      if(!pair('ENTROU',eq))steps.push({note:true,text:'Se o '+pretty(eq)+' foi para outro terno, escolha '+pretty(eq)+' na coluna CRANE desse terno em '+A.label(A.stamp(r))+' e registre ENTROU às '+clockAt(min)+'.'});
      if(nextKey&&craneAt(r.gang,nextKey)===eq)steps.push({text:'Tirar o '+pretty(eq)+' das próximas horas do '+gangName(r.gang),run:()=>E.setEquipment(context(r.gang),nextKey,'')});
    }else if(a==='ENTROU'){
      if(!pair('SAIU',eq))steps.push({note:true,text:'Se o '+pretty(eq)+' veio de outro terno, registre SAIU lá às '+clockAt(min)+' (com '+pretty(eq)+' na coluna CRANE nessa hora).'});
      if(nextKey&&craneAt(r.gang,nextKey)!==eq)steps.push({text:'Seguir com '+pretty(eq)+' nas próximas horas do '+gangName(r.gang),run:()=>E.setEquipment(context(r.gang),nextKey,eq)});
    }else if(a==='TROCA'&&secondEq){
      pair('SAIU',secondEq);
      if(nextKey&&craneAt(r.gang,nextKey)!==secondEq)steps.push({text:'Seguir com '+pretty(secondEq)+' nas próximas horas do '+gangName(r.gang),run:()=>E.setEquipment(context(r.gang),nextKey,secondEq)});
    }
    return steps;
  }
  function showFollowUps(a,min,steps,clockAt){
    const box=el('div','','change-next');
    box.append(el('p','Salvo · '+a+' às '+clockAt(min)+'. Próximos passos:','change-saved'));
    const list=el('div','','change-steps');
    for(const s of steps){
      const item=el('div','',s.done?'done':s.note?'note':'todo');
      if(s.run){
        const go=btn(s.text,()=>{
          if(!s.run()){item.append(el('small','Não foi possível aplicar. Faça pela grade.'));return;}
          announce();window.dispatchEvent(new Event('vos-equipment-updated'));
          item.className='done';item.replaceChildren(el('span','✓ '+s.text));
        });
        item.append(go);
      }else item.append(el('span',s.text));
      list.append(item);
    }
    box.append(list,btn('Concluir',()=>dialog.close(),'change-finish'));
    dialog.querySelector('.change-form')?.replaceWith(box);
  }
  function card(name,items){
    const box=el('section','','book-card');
    box.append(el('h4',name));
    for(const [key,value] of items){
      const row=el('div');
      row.append(el('span',key),el('b',value));box.append(row);
    }
    return box;
  }
  // Preenche sozinho o que tem fonte confiável, só em campo vazio. Um campo que
  // ainda tem o último valor automático continua atualizando (ex.: Last Move a
  // cada importação do N4); se você editar, o seu valor fica.
  const shipKeys=['berth','side','loa'];
  function autoValues(ship){
    const out={},jbs=window.vosJbs?.lookup?.(ship.name);
    if(jbs){
      if(jbs.berth)out.berth=[jbs.berth,'Praticagem'];
      if(jbs.side)out.side=[jbs.side,'Praticagem'];
      if(jbs.loa)out.loa=[jbs.loa,'Praticagem'];
      if(jbs.rank===0&&Number.isFinite(jbs.berthed))out.C13=[iso(jbs.berthed),'Praticagem'];
    }
    let first=Infinity,last=-Infinity;
    for(const [k,list] of Object.entries(window.vosAssistant.snapshot().data.events||{})){
      if(A.decodeKey(k)?.id!==ship.id)continue;
      for(const e of list||[])if(Number.isFinite(e.t)){first=Math.min(first,e.t);last=Math.max(last,e.t);}
    }
    if(first<Infinity){out.C14=[iso(first),'N4'];out.C15=[iso(last),'N4'];}
    return out;
  }
  function autoFill(ship){
    const owned={...ship.vos?.auto},patch={vos:{...ship.vos}};let changed=false;
    for(const [k,[value,source]] of Object.entries(autoValues(ship))){
      const now=String((shipKeys.includes(k)?ship[k]:ship.vos?.[k])??'').trim();
      if(now&&owned[k]?.value!==now)continue;
      if(now===value)continue;
      if(shipKeys.includes(k))patch[k]=value;else patch.vos[k]=value;
      owned[k]={value,source};changed=true;
    }
    if(!changed)return ship;
    patch.vos.auto=owned;
    return window.updateVosShip(ship.id,patch)?currentShip():ship;
  }
  window.vosStatementAuto={autoValues,autoFill};
  function openMain(){
    if(!data)return;
    let ship=currentShip();
    if(!ship)return;
    ship=autoFill(ship);
    setNavigation(true);panel.classList.add('book-open');home.setAttribute('aria-pressed','true');
    const title=el('div','','book-title');
    title.append(el('h2','Vessel Operational Statement'),btn('Conferir pendências',status),btn('Voltar ao terno',leave));
    const form=el('form','','book-form'),saved=el('span');
    function editable(name,fields){
      const box=el('section','','book-card');box.append(el('h4',name));
      for(const [k,text,type='text'] of fields){
        const input=el('input');input.type=type;input.name=k;
        input.value=ship.predicted?.[k]??ship.vos?.[k]??ship[k]??'';
        if(type==='number'){input.step=1;input.min=0;input.max=9999999;}
        else input.maxLength=100;
        if(k==='name')input.required=true;
        const label=field(text,input),own=ship.vos?.auto?.[k];
        if(own&&input.value&&own.value===input.value){
          const tag=el('small',own.source==='N4'?'N4':'PRATICAGEM','book-auto'+(type==='datetime-local'?' on-date':''));
          input.title='Preenchido automaticamente ('+own.source+'). Edite para fixar o seu valor.';
          input.addEventListener('input',()=>tag.remove(),{once:true});
          label.append(tag);
        }
        box.append(label);
      }
      form.append(box);
    }
    editable('Vessel information',[['name','Vessel Name'],['line','Line Operator'],['voyage','Voyage'],['service','Service'],['berth','Pier'],['side','Berthing Side'],['loa','LOA']]);
    editable('Predicted volume',[['DISCH','Total Discharge','number'],['LOAD','Total Loading','number'],['HCM','Hatch Cover Moves','number']]);
    editable('Berthing information',['Pilot on Board (at pier)','Berthed at Pier','First Move','Last Move','Pilot on Board (at bar)','Unberthed from Pier'].map((s,i)=>['C'+(12+i),s,'datetime-local']));
    saved.setAttribute('role','status');
    const charts=el('section','','book-results'),action=el('div','','book-save');
    action.append(saved,el('button','Salvar dados do navio'));
    const draw=()=>{
      const s=currentShip(),tot=data.totals,v=tot.volume,forecast=s.predicted||{};
      const count=k=>v[k]+(forecast[k]?'  /  '+Math.round(v[k]*100/forecast[k])+'%':'');
      const moves=tot.STS.moves+tot.MHC.moves,minutes=tot.STS.minutes+tot.MHC.minutes;
      const group=el('div','','book-metrics');
      group.append(card('Operational resume',[['Total moves completed',v.LOAD+v.DISCH],['Total hatch covers moved',v.HCM],['Loaded units',count('LOAD')],['Discharged units',count('DISCH')],['Hatch cover status',count('HCM')]]),
        card('Operational time',[[tot.exactSpan?'Worked hours':'Worked hours (est.)',duration(tot.worked)],['STS hours',duration(tot.STS.minutes)],['MHC hours',duration(tot.MHC.minutes)]]),
        card('Moves by crane · CNTR + HC',E.equipmentOptions.filter(Boolean).map(eq=>[eq,tot.cranes.get(eq)?.moves??0])),
        card('Gross productivity',[['STS MPH',rate(tot.STS.moves,tot.STS.minutes)],['MHC MPH',rate(tot.MHC.moves,tot.MHC.minutes)],['GMPH',rate(moves,minutes)],[tot.exactSpan?'BMPH':'BMPH (est.)',fmt(tot.bmph)]]));
      const rows=window.vosExport.records(s).filter(r=>requested(r,true,s));
      const balance=window.vosRecords.hatchBalances(rows,A.initialHatches(s.id),A.bayFor(s.id));
      const open=balance.bays.filter(b=>b.open);
      const hatches=el('p', 'Tampas em aberto · '+(open.map(b=>'Bay '+b.bay+' ('+b.open+')').join('  ·  ')||'Nenhuma')+
        (balance.unknown||balance.bays.some(b=>b.unmatched)?' · Confira o histórico de tampas':''),'port-hatches');
      charts.replaceChildren(hatches,group,data.gauges(s));
      if(tot.skipped)charts.append(el('small',tot.skipped+' hora(s) sem equipamento ou com dados inválidos.'));
    };
    const inputs=Object.fromEntries([...form.querySelectorAll('input')].map(n=>[n.name,n]));
    form.append(action);
    let dirty=false;
    form.oninput=()=>{dirty=true;saved.textContent='Alterações ainda não salvas';};
    function patchFor(current){
      const patch={vos:{...current.vos},predicted:{}};
      for(const [k,n] of Object.entries(inputs)){
        const v=n.value.trim();
        if(n.type==='number'){if(v)patch.predicted[k]=+v;}
        else if(['name','berth','loa','side'].includes(k))patch[k]=v;
        else patch.vos[k]=v;
      }
      if(!patch.name||patch.vos.C14&&patch.vos.C15&&patch.vos.C15<patch.vos.C14)return null;
      if(!Object.keys(patch.predicted).length)patch.predicted=undefined;
      return patch;
    }
    pendingBook={dirty:()=>dirty,save(){
      const current=A.fleet().find(s=>s.id===ship.id),patch=current&&patchFor(current);
      if(!patch||!window.updateVosShip(ship.id,patch))return false;
      dirty=false;return true;
    }};
    form.onsubmit=e=>{
      e.preventDefault();
      const current=currentShip();
      if(current.id!==ship.id)return;
      const patch={vos:{...current.vos},predicted:{}};
      for(const [k,n] of Object.entries(inputs)){
        const v=n.value.trim();
        if(n.type==='number'){if(v)patch.predicted[k]=+v;}
        else if(['name','berth','loa','side'].includes(k))patch[k]=v;
        else patch.vos[k]=v;
      }
      if(!patch.name||patch.vos.C14&&patch.vos.C15&&patch.vos.C15<patch.vos.C14){
        saved.textContent='Confira o nome e a ordem de First e Last Move.';return;
      }
      if(!Object.keys(patch.predicted).length)patch.predicted=undefined;
      if(save(patch)){
        dirty=false;
        if(patch.name!==ship.name){
          window.setGangPhraseContext({...window.getGangPhraseContext(),name:patch.name});openMain();return;
        }
        draw();saved.textContent='Salvo neste navegador';
      }
    };
    main.replaceChildren(title,form,charts);draw();
  }
  const fill=btn('Repetir DRIVER ↓',()=>{
    const r=ctx(),name=H.driverAt(r);
    if(!name)return;
    H.setDriver(r,name,true);
  });
  const swap=btn('Troca de guindaste',change);
  function render(context,ship,points,entries,totals,gauges,times,items){
    if(!ship)return;
    const r=ctx(),now=start(r);
    const origin=ship.vos?.start??Math.min(...times,...entries.map(start));
    data={id:r.id,origin,entries,totals,gauges,items,keys:new Set(entries.map(p=>p.key))};
    if(!summary.isConnected){
      const strip=panel.querySelector('.period-strip');
      strip.querySelector('.mph-panel').before(summary);H.bar.after(warning);
      // "Repetir DRIVER" e "Troca de guindaste" saíram da barra do terno.
    }
    for(const tab of tabs.querySelectorAll('button[data-gang]')){
      const gang=Number(tab.dataset.gang);
      const eq=E.equipmentFor({equipment:ship.equipment?.[gang-1]||''},A.keyOf({...r,gang}));
      const small=tab.querySelector('small');
      if(small)small.textContent=eq?eq.replace(/(\d+)$/,' $1'):'—';
      tab.classList.toggle('port-unused',!entries.some(p=>p.gang===gang)&&!requested({...r,gang},false,ship));
    }
    const req=requested(r,!!items.get(now)?.hours,ship);
    warning.hidden=true;
    if(!req&&items.get(now)?.hours){
      warning.hidden=false;warning.replaceChildren(el('span','NOT REQUESTED · Lançamentos preservados, fora dos totais e do Excel.'),btn('Marcar REQUESTED',()=>request(true)));
    }else if(now<origin||now>=origin+16*block){
      warning.hidden=false;warning.replaceChildren(el('span','Fora dos 16 períodos do Excel.'),btn('Ajustar início',periods));
    }
    const name=H.driverAt(r);
    fill.disabled=!name; // botão fora da tela; mantido para não quebrar referências
    fill.title=name?'Repetir '+name+' de '+A.label(A.stamp(r))+' até o fim da escala ou a próxima troca':'Escolha o operador da hora';
    const moves={cntrs:0,total:0,weighted:0,work:0,gross:0,net:0};
    for(const p of points){
      const v=p.row.values,m=p.row.minutes,a=p.adjust,n=(v.LOAD||0)+(v.DISCH||0)+(a.load2||0)+(a.disch2||0);
      moves.cntrs+=n;moves.total+=n+(v.HCM||0)+(v.GBM||0)+(v.HLL||0);
      moves.weighted+=n+1.5*(v.HCM||0);
      if(!p.row.equipment)continue;
      moves.work+=60-(a.outside||0);moves.gross+=p.minutes;
      moves.net+=60-(a.outside||0)-Object.values(m).reduce((x,y)=>x+y,0);
    }
    const speed=t=>moves.cntrs?rate(moves.weighted,t):'—';
    summary.replaceChildren(card(names[r.gang-1]+' GANG · Times',[['Worked H.',duration(moves.work)],['Gross hours',duration(moves.gross)],['Net H.',duration(moves.net)]]),
      card('Gang productivity',[['Work (MPH)',speed(moves.work)],['Gross (MPH)',speed(moves.gross)],['Net (MPH)',speed(moves.net)]]),
      card('General',[['Shifts',shifts(ship,entries,r.gang)],['Moves',moves.total],['CNTRs',moves.cntrs]]));
    // GANG L7:M9 uses fixed bands, independent of the hourly crane target.
    if(moves.cntrs){
      for(const cell of summary.children[1].querySelectorAll('b')){
        const value=Number(cell.textContent.replaceAll('.','').replace(',','.'));
        if(Number.isFinite(value)){
          cell.className=value>34?'at-goal':value>=28?'near-goal':'under-goal';
          cell.title='Faixas do Excel · abaixo de 28, de 28 a 34 e acima de 34 MPH';
        }
      }
    }
  }
  window.vosStatement={review,status,openMain,confirmRequest,render,close,periods,requested,request,shifts,slots,change,gut,operator};
})();
