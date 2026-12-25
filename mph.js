(()=>{
  'use strict';
  const {el,btn,period}=window.vosAssistant,E=window.vosExcel,A=window.vosAnalysis;
  const fmt=new Intl.NumberFormat('pt-BR',{maximumFractionDigits:2});
  const discount=['HLT','SFT','WTH','JDL'];
  // PRODUCTION CALCULATOR rows 18–27. The deductions above are already
  // removed from gross minutes and must never explain the deficit again.
  const nd=['HCT','CMO','HSC','CBR','WCH','WCY','WCB','UNS','WR','OTH'];
  const rate=eq=>/^STS0[12]$/.test(eq)?30:/^MHC0[356]$/.test(eq)?15:null;
  function justification({moves,minutes,target,stops}){
    if(!(minutes>0&&target>0))return null;
    const stopped=nd.reduce((s,k)=>s+(stops[k]||0),0);
    const deficit=Math.max(0,target*minutes/60-moves);
    const explained=target*stopped/60;
    const coverage=deficit>1e-9?Math.min(1,explained/deficit):null;
    const state=coverage===null?'met':coverage>=1-1e-9?'full':coverage>=.5-1e-9?'partial':'low';
    const label={met:'Meta atingida',full:'Justificada',partial:'Parcial',low:'Não justificada'}[state];
    const missingMinutes=Math.max(0,Math.ceil((deficit-explained)*60/target-1e-9));
    return {deficit,explained,coverage,state,label,stopped,missingMinutes,net:minutes>stopped?60*moves/(minutes-stopped):null};
  }
  // GANG: I178 / (K178 * 24). K178 comes from BB19, not BA19.
  function calculate(row,adjust={}){
    const {values:v,minutes:m,equipment:eq}=row;
    const target=rate(eq);
    const {outside=0,load2=0,disch2=0,error}=adjust;
    const moves=(v.LOAD||0)+(v.DISCH||0)+(v.GBM||0)+(v.HLL||0)+1.5*(v.HCM||0)+load2+disch2;
    const minutes=60-outside-discount.reduce((sum,k)=>sum+(m[k]||0),0);
    const invalid=row.invalid?.some(k=>[...discount,'LOAD','DISCH','GBM','HLL','HCM'].includes(k));
    const reason=error?'Erro no Excel':!row.hasData?'Sem registros':!target?'Defina o guindaste':
      invalid?'Confira os valores':minutes<=0?'Sem tempo útil':'';
    return {target,moves,minutes,reason,value:reason?null:moves*60/minutes};
  }
  // Cabeçalho: hora · leitura (MPH x meta · minutos úteis) · um único veredito.
  const panel=el('section','','mph-panel'),head=el('div','','mph-head'),status=el('strong','','mph-reading');
  const chart=el('div','','mph-chart'),adjust=btn('Ajustar hora',edit);
  const hourChip=el('span','','mph-hour'),legend=el('span','','mph-goal'),useful=el('span','','mph-minutes');
  const goals=btn('Metas do navio',showGoals);goals.classList.add('mph-goals');goals.title='Metas do navio · Ctrl+M';
  const note=el('span','','mph-verdict');
  head.append(el('b','MPH por hora'),hourChip,status,legend,useful,note,goals); // 'Ajustar hora' removido do cabeçalho a pedido; o botão segue criado para o restante do código.
  panel.append(head,chart);
  const dialog=el('dialog','','mph-dialog'),form=el('form');
  dialog.append(form);document.body.append(dialog);
  let current,signature;
  let totals;
  function remaining(p,extra=0){
    return Math.max(0,Math.ceil((p.minutes+extra)*p.target/60-p.moves-1e-9));
  }
  // PRODUCTION CALCULATOR C29/D29: sum AJ + AI and AL + AK by crane family.
  // The hourly GBM and HLL credits do not enter GROSS.
  function gross(entries){
    const cranes=new Map(),periods=new Map();
    const volume={LOAD:0,DISCH:0,HCM:0};
    const sums={STS:{target:30,moves:0,minutes:0},MHC:{target:15,moves:0,minutes:0},skipped:0,cranes,periods,volume};
    function add(map,key,moves,minutes,target,stops){
      if(!map.has(key))map.set(key,{moves:0,minutes:0,expected:0,stops:{}});
      const item=map.get(key);
      item.moves+=moves;item.minutes+=minutes;item.expected+=target*minutes/60;
      item.target=item.minutes?item.expected*60/item.minutes:target;
      if(stops)for(const k of nd)item.stops[k]=(item.stops[k]||0)+(stops[k]||0);
    }
    for(const {row,adjust,date,shift,gang} of entries){
      const first=sums[row.equipment?.slice(0,3)],second=sums[adjust.second?.slice(0,3)];
      const share=adjust.second?adjust.share:1;
      const {minutes}=calculate(row,adjust);
      const v=row.values,other=(adjust.load2||0)+(adjust.disch2||0);
      volume.LOAD+=(v.LOAD||0)+(adjust.load2||0);
      volume.DISCH+=(v.DISCH||0)+(adjust.disch2||0);
      volume.HCM+=v.HCM||0;
      if(!rate(row.equipment)||minutes<0||!Number.isFinite(share)||share<0||share>1||(adjust.second&&!rate(adjust.second))||
        row.invalid?.some(k=>[...discount,...nd,'LOAD','DISCH','HCM'].includes(k))){
        sums.skipped++;continue;
      }
      const primary=(v.LOAD||0)+(v.DISCH||0)+1.5*(v.HCM||0)+(second?0:other);
      const key=JSON.stringify([date,shift,gang]);
      // Excel assigns all ND minutes to H, while splitting hours and moves
      // across both machines. The period uses a time-weighted target.
      add(cranes,row.equipment,primary,minutes*share,first.target,row.minutes);
      add(periods,key,primary,minutes*share,first.target,row.minutes);
      first.moves+=primary;
      first.minutes+=minutes*share;
      if(second){
        add(cranes,adjust.second,other,minutes*(1-share),second.target);
        add(periods,key,other,minutes*(1-share),second.target);
        second.moves+=other;second.minutes+=minutes*(1-share);
      }
    }
    return sums;
  }
  function verdict(j){
    if(j.coverage===null)return j.label;
    const pct=Math.round(j.coverage*100);
    const shown=j.state==='partial'&&pct===100?'<100':j.state==='low'&&pct===50?'<50':pct;
    return j.label+' · '+shown+'%';
  }
  function explainRow(title,p){
    const j=justification(p),box=el('details','','mph-explanation'),line=el('summary');
    line.append(el('strong',title));
    if(!j){line.append(el('small','Sem tempo útil'));box.append(line);return box;}
    line.append(el('span',fmt.format(p.moves*60/p.minutes)+' / '+fmt.format(p.target)+' MPH'),
      el('b',verdict(j)+(j.missingMinutes?' · '+j.missingMinutes+' min a conferir':''),'mph-state '+j.state));
    const causes=nd.filter(k=>p.stops[k]>0).sort((a,b)=>p.stops[b]-p.stops[a]);
    box.append(line,el('p',j.stopped+' min de paradas não dedutíveis · MPH líquido '+(j.net==null?'—':fmt.format(j.net))));
    if(j.deficit>1e-9)box.append(el('p','Déficit de '+fmt.format(j.deficit)+' mov. · Paradas explicam '+fmt.format(Math.min(j.deficit,j.explained))+' mov. · Sem explicação '+fmt.format(Math.max(0,j.deficit-j.explained))+' mov.'));
    if(j.missingMinutes)box.append(el('small',j.missingMinutes+' min sem justificativa · Equivalência do déficit restante, arredondada para cima. Confira as ocorrências reais.'));
    if(causes.length)box.append(el('small',causes.map(k=>k+' · '+E.descriptions[k]+' ('+p.stops[k]+' min)').join('  /  ')));
    return box;
  }
  function gauges(ship){
    const grid=el('div','','mph-gauges');
    function dial(name,value,limits,hint){
      const progress=!limits,known=Number.isFinite(value),max=progress?100:limits[3];
      const ratio=known?Math.min(1,Math.max(0,value/max)):0;
      const card=el('div'),svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
      svg.setAttribute('viewBox','0 0 200 100');
      svg.setAttribute('aria-hidden','true');
      function arc(color,start,end){
        const path=document.createElementNS(svg.namespaceURI,'path');
        for(const [k,v] of Object.entries({d:'M 15 96 A 85 85 0 0 1 185 96',pathLength:100,fill:'none',stroke:color,'stroke-width':25,'stroke-dasharray':'0 '+start+' '+(end-start)+' 101'}))path.setAttribute(k,v);
        svg.append(path);
      }
      if(progress){
        for(let i=0;i<100;i++)arc(i<Math.round(ratio*100)?'var(--green)':'var(--surface-4)',i,i+.74);
      }else{
        limits.forEach((v,i)=>arc(['var(--red)','var(--amber)','color-mix(in srgb,var(--green) 55%,var(--surface))','var(--green)'][i],(limits[i-1]||0)*100/max,v*100/max-.45));
        if(known){
          const needle=document.createElementNS(svg.namespaceURI,'path');
          needle.setAttribute('d','M 5 96 L 40 91 L 40 99 Z');
          needle.setAttribute('transform','rotate('+ratio*180+' 100 96)');
          needle.setAttribute('fill','var(--text)');svg.append(needle);
        }
      }
      const number=el('b',known?fmt.format(value)+(progress?'%':''):'—');
      card.append(svg,number,el('strong',name),el('small',hint));
      grid.append(card);
    }
    const {LOAD,DISCH}=ship.predicted||{},v=totals.volume;
    const planned=Number.isFinite(LOAD)&&Number.isFinite(DISCH)?LOAD+DISCH:0;
    dial('Vessel progress',planned>0?100*(v.LOAD+v.DISCH)/planned:null,null,planned>0?(v.LOAD+v.DISCH)+' de '+planned+' contêineres':'Sem previsão');
    dial('BMPH',totals.bmph,[40,60,75,85],totals.exactSpan?'MPH':'MPH estimado');
    for(const family of ['STS','MHC']){
      const p=totals[family];
      dial('GROSS '+family,p.minutes>0?p.moves*60/p.minutes:null,family==='STS'?[20,30,35,45]:[5,15,20,30],'Meta '+p.target+' MPH');
    }
    return grid;
  }
  function showGoals(){
    const ship=window.vosAssistant.ship();
    const title=el('h3','Metas · '+ship.name);
    title.id='mph-title';dialog.setAttribute('aria-labelledby',title.id);
    const header=el('div','','goal-header'),caption=el('div');
    caption.append(title,el('small','Todos os ternos e períodos'));
    header.append(caption);
    form.replaceChildren(header,gauges(ship));

    const volumes=el('details','','goal-more');
    if(totals.skipped)form.append(el('strong','Parcial · '+totals.skipped+' hora(s) sem equipamento ou com dados inválidos.'));
    if(ship.predicted){
      const section=el('section','','mph-volume'),expected={...ship.predicted},done={...totals.volume};
      section.append(el('b','Registrado no site / previsto no Excel'));
      if(Number.isSafeInteger(expected.LOAD)&&Number.isSafeInteger(expected.DISCH)){
        expected.total=expected.LOAD+expected.DISCH;
        done.total=done.LOAD+done.DISCH;
      }
      for(const [key,label] of Object.entries({total:'Contêineres',LOAD:'Carga',DISCH:'Descarga',HCM:'Tampas (mov.)'})){
        if(!Number.isSafeInteger(expected[key]))continue;
        const delta=done[key]-expected[key],line=el('div');
        line.append(el('span',label),el('b',done[key]+' / '+expected[key]),
          el('span',delta>0?'Excede em '+delta:delta<0?'Restam '+(-delta):'Confere','mph-state '+(delta>0?'low':delta<0?'full':'met')));
        section.append(line);
      }
      volumes.append(el('summary','Volumes previstos'),section);
    }
    if(!current.reason&&remaining(current)){
      const hour=el('section','','mph-analysis');
      const detail=explainRow('Hora '+A.label(current.time),{...current,stops:current.row.minutes});
      hour.append(el('b','Hora selecionada · '+current.gang+'º terno · '+current.row.equipment),detail);
      const {missingTimes,missingPhrases}=current.row;
      if(missingTimes.length)hour.append(el('small','Falta tempo · '+missingTimes.join(', ')));
      if(missingPhrases.length)hour.append(el('small','Falta descrição · '+missingPhrases.join(', ')));
      form.append(hour);
    }
    if(totals.cranes.size){
      const analysis=el('section','','mph-analysis');
      analysis.append(el('b','Paradas por guindaste'),el('small','A porcentagem indica quanto da diferença para a meta as paradas explicam.'));
      for(const eq of [...totals.cranes.keys()].sort())analysis.append(explainRow(eq,totals.cranes.get(eq)));
      const shifts=el('details','','mph-shifts');
      shifts.append(el('summary','Conferir por período e terno'));
      for(const [k,p] of [...totals.periods].sort(([a],[b])=>{
        const [d,s,g]=JSON.parse(a),[e,t,h]=JSON.parse(b);
        return d.localeCompare(e)||s-t||g-h;
      })){
        const [date,shift,gang]=JSON.parse(k);
        const pad=h=>String(h%24).padStart(2,'0');
        shifts.append(explainRow(date.slice(5).split('-').reverse().join('/')+' · '+pad(shift)+'–'+pad(shift+6)+' · '+gang+'º terno',p));
      }
      analysis.append(shifts);
      form.append(analysis);
    }

    if(volumes.childElementCount)form.append(volumes);
    form.append(btn('Fechar',()=>dialog.close()));
    form.onsubmit=e=>e.preventDefault();form.oninput=null;
    dialog.showModal();
    dialog.scrollTop=0;
  }
  function edit(){
    const p=current;
    if(!p)return;
    const title=el('h3',p.gang+'º terno · '+A.label(p.time)+' · '+(p.row.equipment||'Sem guindaste'));
    title.id='mph-title';dialog.setAttribute('aria-labelledby',title.id);
    form.replaceChildren(title,el('p','Cada tampa vale 1,5 movimento. Somam-se carga, descarga, gearboxes, excessos e movimentos do segundo guindaste.'));
    const fields={};
    function field(k,name,max){
      const label=el('label',name),input=el('input');
      input.type='number';input.min=0;input.max=max;input.step=1;input.name=k;
      input.value=p.adjust[k]||'';input.placeholder='0';fields[k]=input;
      label.append(input);form.append(label);
    }
    field('outside','Minutos fora da operação (AM)',60);
    form.append(el('small','Exemplo: início às 01:23 → 23 min fora. Fim às 16:20 → 40 min fora. Na troca sem interrupção, não desconte a troca.'));
    // An N4 export may start mid-operation or end before the gang finishes.
    // Offer the timestamps as shortcuts only, never as automatic cutoffs.
    let events;
    try{events=JSON.parse(localStorage.getItem('vos-n4-moves-v1')||'{}')[p.key];}catch{}
    const times=(Array.isArray(events)?events:[]).filter(e=>e.eq===p.row.equipment&&e.t>=p.time&&e.t<p.time+3600000).map(e=>e.t).sort((a,b)=>a-b);
    if(times.length){
      const clock=t=>new Date(t).toISOString().slice(11,16);
      const first=times[0],last=times.at(-1);
      const set=n=>{fields.outside.value=n;preview();};
      const choices=el('div','','mph-shortcuts');
      choices.append(btn('Início '+clock(first),()=>set(Math.round((first-p.time)/60000))),
        btn('Fim '+clock(last),()=>set(60-Math.round((last-p.time)/60000))));
      form.append(el('small','Use o horário do N4 apenas se confirmar o início ou fim real do terno.'),choices);
    }
    field('load2','Carga do 2º guindaste (AK)',999);
    field('disch2','Descarga do 2º guindaste (AL)',999);
    const out=el('output'),info=el('p'),actions=el('footer'),save=el('button','Salvar ajuste');
    const deductions=discount.map(k=>k+' '+(p.row.minutes[k]||0)).join(' · ');
    form.append(el('p','Descontos em minutos · '+deductions),out,info,actions);
    actions.append(btn('Cancelar',()=>dialog.close()),save);
    const data=()=>Object.fromEntries(Object.entries(fields).map(([k,input])=>[k,Number(input.value)]));
    function preview(){
      const c=calculate(p.row,data());
      out.textContent=fmt.format(c.moves)+' mov. × 60 ÷ '+c.minutes+' min = '+(c.reason||fmt.format(c.value)+' MPH');
      info.textContent=p.adjust.error?'A fórmula original tem erro. Salvar recalcula esta hora com os dados do site.':'';
      save.disabled=c.minutes<0;
      if(c.minutes<0)info.textContent='Os descontos ultrapassam 60 minutos.';
    }
    form.oninput=preview;preview();
    form.onsubmit=e=>{
      e.preventDefault();
      if(!E.saveMph(p.key,{...p.adjust,...data(),manualTime:true,error:false})){info.textContent='Não foi possível salvar. Confira a hora selecionada.';return;}
      dialog.close();
    };
    dialog.showModal();
  }
  function render(ctx,times,items,now,others=[]){
    const ship=window.vosAssistant.ship(),report=window.vosStatement;
    const selected=now+window.getVosSchedule().hour*3600000,points=[];
    for(const t of times)items.get(t).mph.forEach((row,i)=>{
      const time=t+i*3600000;
      if(time!==selected&&!row.hasData)return;
      const slot=period(ctx.id,ctx.gang,time),key=A.keyOf(slot);
      const options=window.gangHours.adjust(key);
      const p={...slot,key,row,adjust:options,...calculate(row,options)};
      if(time===selected)current=p;
      if(row.hasData&&report.requested(slot,true,ship))points.push(p);
    });
    const entries=[...others.filter(p=>report.requested({...p,id:ctx.id},true,ship)),...points];
    totals=gross(entries);
    if(entries.length&&!totals.skipped){
      const times=entries.map(p=>A.stamp(A.decodeKey(p.key)));
      const interval=(Date.parse(ship?.vos?.C15+'Z')-Date.parse(ship?.vos?.C14+'Z'))/3600000;
      totals.exactSpan=interval>0;
      const span=interval>0?interval:(Math.max(...times)-Math.min(...times))/3600000+1;
      const periods=report.shifts(ship,entries);
      const deducted=entries.reduce((sum,p)=>sum+discount.reduce((n,k)=>n+(p.row.minutes[k]||0),0),0);
      const hours=span-deducted*Math.ceil(span/6)/periods/60;
      if(hours>0){
        totals.worked=hours*60;
        totals.bmph=(totals.STS.moves+totals.MHC.moves)/hours;
      }
    }
    report.render(ctx,ship,points,entries,totals,gauges,times,items);
    const sig=JSON.stringify([current.key,current.target,points.map(p=>[p.time,p.row.equipment,p.moves,p.minutes,p.reason,p.row.minutes])]);
    if(signature===sig)return;
    signature=sig;
    const sameHour=hourChip.textContent===A.label(selected);
    hourChip.textContent=A.label(selected);
    const shown=status.querySelector('.mph-value')?.textContent;
    status.replaceChildren();
    status.hidden=legend.hidden=useful.hidden=!!current.reason;
    if(!current.reason){
      status.append(el('span',fmt.format(current.value),'mph-value'),document.createTextNode(' MPH'));
      if(sameHour&&shown&&shown!==status.firstChild.textContent)window.vosUi?.pulse(status.firstChild);
      status.title=fmt.format(current.moves)+' movimentos em '+current.minutes+' min úteis';
      legend.textContent='meta '+current.target;
      legend.title='Linha tracejada no gráfico';
      useful.textContent=current.minutes+' min';
      useful.title='Tempo útil da hora: 60 min menos HLT, SFT, WTH, JDL e o tempo fora da escala.';
    }
    const missing=current.reason?0:remaining(current);
    const j=!current.reason&&justification({...current,stops:current.row.minutes});
    const short=n=>n===1?'Falta 1 movimento':'Faltam '+n+' movimentos';
    let tone,text,title;
    if(current.reason){tone='idle';text=current.reason;title='';}
    else if(!missing||!j||j.state==='met'){tone='met';text='Meta atingida';title=fmt.format(current.moves)+' movimentos · meta de '+current.target+' MPH.';}
    else if(j.state==='full'){
      tone='full';text=short(missing)+' · justificado';
      title=j.stopped+' min de paradas registradas explicam a diferença.';
    }else{
      tone=j.state;text=short(missing)+' · justificar '+j.missingMinutes+' min';
      title='Para '+current.target+' MPH nesta hora: '+missing+(missing===1?' movimento':' movimentos')+' a mais, ou mais '+j.missingMinutes+' min de paradas registradas (CMO, HCT, WCH…). '+
        (j.stopped?'Já registrado: '+j.stopped+' min ('+Math.round(j.coverage*100)+'% da diferença).':'Nenhuma parada registrada nesta hora.');
    }
    note.className='mph-verdict '+tone;
    note.textContent=text;
    note.title=title?title+' Veja a análise completa em Metas do navio.':'';
    adjust.disabled=!current.row.hasData;
    chart.replaceChildren();
    if(!points.length){
      chart.append(el('span','O gráfico aparece ao registrar movimentos ou tempos.','mph-empty'));return;
    }
    const peak=Math.max(1,...points.flatMap(p=>[p.value,p.target]));
    const y=v=>Math.round(42-33*v/peak);
    function line(x1,y1,x2,y2,goal){
      const n=document.createElementNS('http://www.w3.org/2000/svg','line');
      for(const [key,value] of Object.entries({x1,y1,x2,y2,stroke:goal?'var(--text-4)':'var(--blue)','stroke-width':goal?1.3:2,'vector-effect':'non-scaling-stroke'}))n.setAttribute(key,value);
      if(goal)n.setAttribute('stroke-dasharray','4 3');
      return n;
    }
    points.forEach((p,i)=>{
      const prev=points[i-1],next=points[i+1];
      const point=btn('',()=>window.vosRecords.switchHour(p.date,p.shift,p.hour),'mph-point'+(p.value==null||!p.target?'':p.value+1e-9>=p.target?' is-above':' is-below'));
      const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
      svg.setAttribute('viewBox','0 0 100 48');svg.setAttribute('preserveAspectRatio','none');
      if(p.target)svg.append(line(0,y(p.target),100,y(p.target),true));
      if(p.value!=null){
        for(const [neighbor,x] of [[prev,0],[next,100]]){
          if(neighbor?.value!=null&&Math.abs(neighbor.time-p.time)===3600000)
            svg.append(line(50,y(p.value),x,(y(p.value)+y(neighbor.value))/2,false));
        }
      }
      point.style.setProperty('--y',(p.value==null?28:y(p.value))+'px');
      const label=A.label(p.time);
      const detail=p.reason||fmt.format(p.value)+' MPH · '+fmt.format(p.moves)+' mov. em '+p.minutes+' min';
      point.title=A.dateLabel(p.time)+' · '+label+' · '+p.row.equipment+' · '+detail+(p.target?' · Meta '+p.target:'');
      point.setAttribute('aria-label',point.title);
      if(p.time===selected)point.setAttribute('aria-current','true');
      point.append(svg,el('span',p.value==null?'—':fmt.format(p.value)),el('small',label));
      if(p.value!=null)point.append(el('i'));
      chart.append(point);
    });
    const active=chart.querySelector('[aria-current]');
    if(active)active.prepend(el('em','','mph-mark'));
    // No mesmo quadro, depois do layout: a página não é medida duas vezes por clique.
    (window.requestAnimationFrame||(fn=>fn()))(()=>follow(active));
  }
  // A marca da hora desliza até o ponto novo. O gráfico mantém a rolagem e só anda, e
  // devagar, se a hora escolhida estiver fora da vista.
  let markAt=null,slide=null;
  function follow(active){
    const go=(left,behavior)=>chart.scrollTo?chart.scrollTo({left,behavior}):chart.scrollLeft=left;
    if(!active){markAt=null;go(chart.scrollWidth,'instant');return;}
    if(!active.isConnected)return;
    const width=active.offsetWidth,at=active.offsetLeft,edge=width*1.5;
    if(!width)return;
    const left=slide?.move?.effect?.getComputedTiming().progress;
    const from=markAt==null?0:markAt+(left==null?0:slide.from*(1-left))-at;
    if(markAt==null)go(at-(chart.clientWidth-width)/2,'instant');
    else if(at-edge<chart.scrollLeft)go(Math.max(0,at-edge),'smooth');
    else if(at+width+edge>chart.scrollLeft+chart.clientWidth)go(at+width+edge-chart.clientWidth,'smooth');
    markAt=at;slide=null;
    const mark=active.querySelector('.mph-mark');
    if(Math.abs(from)>=1&&mark?.animate&&!window.matchMedia?.('(prefers-reduced-motion: reduce)').matches)
      slide={from,move:mark.animate([{transform:'translateX('+from+'px)'},{transform:'none'}],{duration:190,easing:'cubic-bezier(.3,.75,.25,1)'})};
  }
  window.vosMph={render,calculate,panel,gross,remaining,justification,edit,showGoals};
  // Ctrl+M abre (ou fecha) as metas do navio selecionado.
  document.addEventListener('keydown',e=>{
    if(!(e.ctrlKey||e.metaKey)||e.altKey||e.shiftKey||e.isComposing||e.key.toLowerCase()!=='m')return;
    e.preventDefault();
    if(dialog.open&&dialog.querySelector('#mph-title')){dialog.close();return;}
    if(document.querySelector('dialog[open]'))return;
    if(!window.vosAssistant.ship()){window.vosAssistant.notify?.('Selecione um navio para ver as metas.');return;}
    showGoals();
  });
})();
