(()=>{
  'use strict';
  const {el,btn,period}=window.vosAssistant,E=window.vosExcel,A=window.vosAnalysis;
  const fmt=new Intl.NumberFormat('pt-BR',{maximumFractionDigits:2});
  const discount=['HLT','SFT','WTH','JDL'];
  // GANG: I178 / (K178 * 24). K178 comes from BB19, not BA19.
  function calculate(row,adjust={}){
    const {values:v,minutes:m,equipment:eq}=row;
    const target=/^STS0[12]$/.test(eq)?30:/^MHC0[356]$/.test(eq)?15:null;
    const {outside=0,load2=0,disch2=0,error}=adjust;
    const moves=(v.LOAD||0)+(v.DISCH||0)+(v.GBM||0)+(v.HLL||0)+1.5*(v.HCM||0)+load2+disch2;
    const minutes=60-outside-discount.reduce((sum,k)=>sum+(m[k]||0),0);
    const invalid=row.invalid?.some(k=>[...discount,'LOAD','DISCH','GBM','HLL','HCM'].includes(k));
    const reason=error?'Erro no Excel':!row.hasData?'Sem registros':!target?'Defina o guindaste':
      invalid?'Confira os valores':minutes<=0?'Sem tempo útil':'';
    return {target,moves,minutes,reason,value:reason?null:moves*60/minutes};
  }
  const panel=el('section','','mph-panel'),head=el('div','','mph-head'),status=el('strong');
  const chart=el('div','','mph-chart'),adjust=btn('Ajustar hora',edit);
  const legend=el('span','','mph-goal');
  const gap=el('span','','mph-gap'),goals=btn('Metas do navio',showGoals);
  head.append(el('b','MPH por hora'),status,gap,legend,adjust,goals);
  panel.append(head,chart);
  const dialog=el('dialog','','mph-dialog'),form=el('form');
  dialog.append(form);document.body.append(dialog);
  let current,signature;
  let totals;
  function remaining(p,extra=0){
    return Math.max(0,Math.ceil((p.minutes+extra)*p.target/60-p.moves-1e-9));
  }
  function message(n){
    return n===0?'Meta atingida':n===1?'Falta 1 movimento':'Faltam '+n+' movimentos';
  }
  // PRODUCTION CALCULATOR C29/D29: sum AJ + AI and AL + AK by crane family.
  // The hourly GBM and HLL credits do not enter GROSS.
  function gross(entries){
    const sums={STS:{target:30,moves:0,minutes:0},MHC:{target:15,moves:0,minutes:0},skipped:0};
    for(const {row,adjust} of entries){
      const first=sums[row.equipment?.slice(0,3)],second=sums[adjust.second?.slice(0,3)];
      const share=adjust.second?adjust.share:1;
      const {minutes}=calculate(row,adjust);
      const v=row.values,other=(adjust.load2||0)+(adjust.disch2||0);
      if(!first||minutes<0||!Number.isFinite(share)||share<0||share>1||(adjust.second&&!second)||
        row.invalid?.some(k=>[...discount,'LOAD','DISCH','HCM'].includes(k))){
        sums.skipped++;continue;
      }
      first.moves+=(v.LOAD||0)+(v.DISCH||0)+1.5*(v.HCM||0)+(second?0:other);
      first.minutes+=minutes*share;
      if(second){second.moves+=other;second.minutes+=minutes*(1-share);}
    }
    return sums;
  }
  function showGoals(){
    const title=el('h3','Metas · '+window.vosAssistant.ship().name);
    title.id='mph-title';dialog.setAttribute('aria-labelledby',title.id);
    form.replaceChildren(title,el('p','Todos os ternos e períodos registrados. O GROSS considera carga, descarga e 1,5 por tampa. GBM e HLL só entram no MPH por hora.'));
    if(totals.skipped)form.append(el('strong','Parcial · '+totals.skipped+' hora(s) sem equipamento ou com dados inválidos.'));
    for(const family of ['STS','MHC']){
      const p=totals[family],box=el('section','','mph-family');
      box.append(el('strong','GROSS '+family+' · Meta '+p.target+' MPH'));
      form.append(box);
      if(!p.minutes){box.append(el('small','Sem tempo útil registrado'));continue;}
      const n=remaining(p);
      const result=el('b',message(n),'mph-gap');
      result.classList.toggle('reached',!n);
      box.append(el('p',fmt.format(p.moves)+' mov. em '+E.format(Math.round(p.minutes))+' h · '+fmt.format(60*p.moves/p.minutes)+' MPH'),result);
      const label=el('label','Minutos adicionais de guindaste'),extra=el('input');
      extra.type='number';extra.min=0;extra.step=1;extra.value=0;
      const forecast=el('small','Com o tempo já registrado.');
      extra.oninput=()=>{
        const min=extra.valueAsNumber;
        if(!Number.isSafeInteger(min)||min<0){forecast.textContent='Informe minutos inteiros a partir de zero.';result.textContent='—';return;}
        const count=remaining(p,min);
        forecast.textContent=min?'Simulação com mais '+min+' min no total de '+family+'.':'Com o tempo já registrado.';
        result.textContent=message(count);result.classList.toggle('reached',!count);
      };
      label.append(extra);box.append(forecast,label);
    }
    form.append(el('small','A simulação não altera o VOS. Dois guindastes trabalhando mais 30 min cada somam 60 min.'),btn('Fechar',()=>dialog.close()));
    form.onsubmit=e=>e.preventDefault();form.oninput=null;
    dialog.showModal();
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
      if(!E.saveMph(p.key,{...p.adjust,...data(),error:false})){info.textContent='Não foi possível salvar. Confira a hora selecionada.';return;}
      dialog.close();
    };
    dialog.showModal();
  }
  function render(ctx,times,items,now,others=[]){
    const selected=now+window.getVosSchedule().hour*3600000,points=[];
    for(const t of times)items.get(t).mph.forEach((row,i)=>{
      const time=t+i*3600000;
      if(time!==selected&&!row.hasData)return;
      const slot=period(ctx.id,ctx.gang,time),key=A.keyOf(slot);
      const options=E.mphData(key)||{};
      const p={...slot,key,row,adjust:options,...calculate(row,options)};
      if(time===selected)current=p;
      if(row.hasData)points.push(p);
    });
    totals=gross([...others,...points]);
    const sig=JSON.stringify([current.key,current.target,points.map(p=>[p.time,p.row.equipment,p.moves,p.minutes,p.reason])]);
    if(signature===sig)return;
    signature=sig;
    status.textContent=A.label(selected)+' · '+(current.reason||fmt.format(current.value)+' MPH · '+current.minutes+' min');
    status.title=current.reason||fmt.format(current.moves)+' movimentos em '+current.minutes+' min';
    gap.hidden=!!current.reason;
    gap.textContent=current.reason?'':message(remaining(current));
    gap.classList.toggle('reached',!remaining(current));
    gap.title='Para a hora selecionada, mantendo o tempo registrado.';
    legend.textContent=current.target?'Meta '+current.target:'Sem meta';
    adjust.disabled=!current.row.hasData;
    chart.replaceChildren();
    if(!points.length){
      chart.append(el('span','O gráfico aparece ao registrar movimentos ou tempos.','mph-empty'));return;
    }
    const peak=Math.max(1,...points.flatMap(p=>[p.value,p.target]));
    const y=v=>Math.round(42-33*v/peak);
    function line(x1,y1,x2,y2,goal){
      const n=document.createElementNS('http://www.w3.org/2000/svg','line');
      for(const [key,value] of Object.entries({x1,y1,x2,y2,stroke:goal?'#8295a8':'#1670ac','stroke-width':goal?1.3:2,'vector-effect':'non-scaling-stroke'}))n.setAttribute(key,value);
      if(goal)n.setAttribute('stroke-dasharray','4 3');
      return n;
    }
    points.forEach((p,i)=>{
      const prev=points[i-1],next=points[i+1];
      const point=btn('',()=>window.vosRecords.switchHour(p.date,p.shift,p.hour),'mph-point');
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
    chart.scrollLeft=active?active.offsetLeft-(chart.clientWidth-active.offsetWidth)/2:chart.scrollWidth;
  }
  window.vosMph={render,calculate,panel,gross,remaining};
})();
