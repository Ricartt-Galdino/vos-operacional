(() => {
  'use strict';
  const engine=window.vosAnalysis,excel=window.vosExcel,api=window.vosRecords;
  const keys={fleet:'vos-auto-ships-v1',texts:'vos-hourly-phrases-v1',values:'vos-valores-excel-v1',
    bases:'vos-calculation-basis-v1',timelines:'vos-equipment-timeline-v1'};
  const hour=3600000;
  const dateAt=t=>new Date(t).toISOString().slice(0,10);
  const when=t=>engine.dateLabel(t)+' · '+engine.label(t);
  const normalize=s=>s.trim().replace(/\s+/g,' ').toUpperCase();
  const eq=s=>s?s.replace(/^([A-Z]+)(\d+)$/,'$1 $2'):'—';
  const period=t=>{
    const h=new Date(t).getUTCHours(),i=(h+23)%6,start=t-i*hour;
    return {date:dateAt(start),shift:new Date(start).getUTCHours(),hour:i};
  };
  function snapshot(){
    const data={},original={};
    for(const [part,key] of Object.entries(keys)){
      original[key]=localStorage.getItem(key);
      data[part]=JSON.parse(original[key]??'{}');
      if(!data[part]||typeof data[part]!=='object'||Array.isArray(data[part]))throw Error('Confira os dados salvos no navegador antes de importar.');
    }
    if(!data.fleet.ships)throw Error('Não foi possível acessar os navios salvos no navegador.');
    return {data,original};
  }
  function commit(plan){
    const {data,original,ship}=plan;
    if(Object.keys(original).some(k=>localStorage.getItem(k)!==original[k]))throw Error('Os dados mudaram durante a prévia. Reabra a importação.');
    window.vosSafety?.checkpoint('Antes de importar do Excel');
    const changed=[];
    try{
      for(const [part,key] of Object.entries(keys)){
        localStorage.setItem(key,JSON.stringify(data[part]));changed.push(key);
      }
    }catch{
      for(const key of changed.reverse()){
        if(original[key]===null)localStorage.removeItem(key);else localStorage.setItem(key,original[key]);
      }
      throw Error('Sem espaço para salvar no navegador. A importação foi cancelada.');
    }
    excel.applyImport(data.values,data.bases,data.timelines);
    api.applyImport(data.texts);
    window.vosLaunch?.imported(plan.rows);
    window.applyImportedFleet(data.fleet,ship.id);
  }
  // Hora já lançada: o que o Excel tem e está vazio no site. Conta como preenchido
  // também o que o site calcula pelas frases. Nada que já aparece na grade é trocado.
  function missingIn(row,site,text){
    if(row.invalid)return null;
    if(site.equipment&&row.equipment&&site.equipment!==row.equipment){
      row.issues=['guindaste diferente no Excel ('+eq(row.equipment)+'), nada foi completado'];return null;
    }
    const values={};
    for(const [code,v] of Object.entries(row.values))
      if(!/^0+(:0+)?$/.test(v)&&!site.invalid.includes(code)&&site.values[code]==null&&site.minutes[code]==null)values[code]=v;
    const cells=window.gangHours.read(row).cells||{};
    const driver=row.mph?.driver&&!Object.hasOwn(cells,row.key)&&!window.gangHours.driverAt(row)?row.mph.driver:'';
    const phrases=text.trim()?'':row.text;
    return Object.keys(values).length||driver||phrases?{values,driver,text:phrases}:null;
  }
  // Grava só os campos vazios em data (cópia) e devolve a hora como vai ficar.
  function complete(row,site,context,data){
    const {texts,values,bases}=data,{key,fill}=row,manual={...values[key],...fill.values};
    const text=fill.text||texts[key]||'',total=api.summarizeOccurrences(text);
    const basis={...(bases[key]||{...excel.importBasis(site.equipment),imported:undefined})};
    if(fill.driver)basis.mph={...basis.mph,driver:fill.driver};
    const shown={...fill.values};
    for(const [code,v] of Object.entries(site.values))shown[code]??=String(v);
    for(const [code,v] of Object.entries(site.minutes))shown[code]??=excel.format(v);
    const staged={basis,values:shown,text};
    const check=excel.snapshot(context,key,text,total,true,staged);
    if(fill.text){
      // As frases que chegam já estão contadas nos valores: não somam de novo.
      for(const [code,auto] of Object.entries(check.automatic))if(auto&&!Object.hasOwn(manual,code))manual[code]='';
      basis.imported=true;basis.importStart=excel.importStart(text,total,manual);
    }else if(basis.importStart)basis.importStart={...basis.importStart,values:{...basis.importStart.values,...fill.values}};
    if(fill.text)texts[key]=text;
    if(Object.keys(manual).length)values[key]=manual;
    bases[key]=basis;
    row.issues.push(...check.issues);
    return staged;
  }
  function prepare(book,form,source){
    const data=JSON.parse(JSON.stringify(source.data)),{fleet,texts,values,bases,timelines}=data;
    const name=normalize(form.name);
    if(!name||name.length>100)throw Error('Confira o nome do navio.');
    const existing=form.target!=='new';
    let ship=fleet.ships.slice(0,fleet.count).find(s=>s.id===form.target);
    if(existing&&(!ship||normalize(ship.name)!==name))throw Error('O nome precisa corresponder ao navio selecionado.');
    if(!existing){
      const slot=fleet.ships.findIndex(s=>!s.name.trim()&&!Object.keys(texts).some(k=>k.startsWith('['+JSON.stringify(s.id)+',')&&texts[k]?.trim())&&!Object.keys(values).some(k=>k.startsWith('['+JSON.stringify(s.id)+',')&&Object.keys(values[k]||{}).length));
      if(slot<0)throw Error('Já existem três navios. Escolha uma operação existente com o mesmo nome ou libere uma vaga.');
      ship={...book.ship,vos:{...book.ship.vos},name,berth:form.berth,imported:true,gangs:1,id:form.id,equipment:[]};
      fleet.ships[slot]=ship;fleet.count=Math.max(fleet.count,slot+1);
    }else{
      if(ship.vos?.voyage&&book.ship.vos?.voyage&&normalize(ship.vos.voyage)!==normalize(book.ship.vos.voyage))
        throw Error('Viagem diferente. Selecione outra operação ou crie uma nova.');
      if(ship.berth&&form.berth&&ship.berth!==form.berth)throw Error('O berço difere do cadastro. Confira a operação antes de juntar os horários.');
      ship.berth ||= form.berth;
      ship.side ||= book.ship.side;ship.loa ||= book.ship.loa;
      ship.vos={...book.ship.vos,...ship.vos};
      if(book.ship.predicted)ship.predicted={...ship.predicted,...book.ship.predicted};
      ship.equipment ||= [];
    }
    const rows=[],preview=new Map(),summary=[],notes=[...book.warnings];
    const extra=engine.prefs(ship.id).extra||{};
    const occupied=k=>texts[k]?.trim()||Object.keys(values[k]||{}).length||extra[k];
    const protectedHours=new Map();
    for(const key of new Set([...Object.keys(texts),...Object.keys(values),...Object.keys(extra)])){
      if(!occupied(key))continue;
      let parts;try{parts=JSON.parse(key);}catch{continue;}
      if(!Array.isArray(parts)||parts[0]!==ship.id)continue;
      const [,gang,date,shift,hour]=parts;
      const time=engine.stamp({date,shift,hour});
      if(!protectedHours.has(gang))protectedHours.set(gang,new Map());
      protectedHours.get(gang).set(time,excel.equipmentFor({equipment:ship.equipment[gang-1]},key));
    }
    for(const group of book.groups){
      const {gang}=group,choice=form.groups[gang];
      if(!choice.enabled)continue;
      const start=engine.stamp(choice);
      if(!choice.date||!choice.shift||!Number.isFinite(start)||dateAt(start)!==choice.date||+choice.date.slice(0,4)<1970||+choice.date.slice(0,4)>2200)
        throw Error('Informe a data e a primeira escala do '+gang+'° terno.');
      const groupKey=JSON.stringify([ship.id,gang]);
      const timeline=timelines[groupKey]||{initial:ship.equipment[gang-1]||'',changes:[]};
      const changes=new Map(timeline.changes.map(c=>[c.time,c.equipment]));
      const reserved=new Set(changes.keys());
      const kept=protectedHours.get(gang)||new Map();
      const equipmentAt=t=>{
        let best=-Infinity,value=timeline.initial;
        for(const [time,equipment] of changes)if(time<=t&&time>best){best=time;value=equipment;}
        return value;
      };
      const list=[];
      // Keep the original equipment at existing hours even when the import
      // fills gaps both before and after those hours.
      const boundaries=[...kept].sort((a,b)=>a[0]-b[0]);
      let boundary=0;
      function preserveUntil(limit){
        while(boundary<boundaries.length&&boundaries[boundary][0]<=limit){
          const [time,value]=boundaries[boundary++];
          if(equipmentAt(time)!==value)changes.set(time,value);
        }
      }
      for(const item of group.rows){
        if(choice.excluded.has(item.n))continue;
        const time=start+(item.block*6+item.hour)*hour;
        const row={...item,id:ship.id,time,...period(time),issues:[...item.issues]};
        row.key=engine.keyOf(row);row.skip=Boolean(occupied(row.key));
        list.push(row);rows.push(row);
        if(row.skip){
          const context={id:ship.id,gang,equipment:kept.get(time)||''},own=texts[row.key]||'';
          const site=excel.snapshot(context,row.key,own,api.summarizeOccurrences(own),true);
          row.issues=[];row.fill=missingIn(row,site,own);
          if(!row.fill)continue;
          row.skip=false;
          preview.set(row.key,complete(row,site,context,data));
          continue;
        }
        ship.vos ||= {};
        ship.vos.start ??= start;
        if(row.mph?.requested!=null){
          ship.vos.requests ||= {};
          ship.vos.requests[gang+'/'+row.date+'/'+row.shift] ??= row.mph.requested;
        }
        preserveUntil(time);
        const assigned=equipmentAt(time);
        if(reserved.has(time)&&row.equipment&&row.equipment!==assigned)row.issues.push('troca local preservada');
        const equipment=reserved.has(time)?assigned:row.equipment||assigned;
        if(equipment!==assigned)changes.set(time,equipment);
        if(item.after&&!reserved.has(time+hour)&&!kept.has(time+hour))changes.set(time+hour,item.after);
        const basis=excel.importBasis(equipment);
        if(row.mph)basis.mph=row.mph;
        const manual={...row.values},total=api.summarizeOccurrences(row.text);
        const staged={basis,values:manual,text:row.text};
        const check=excel.snapshot({id:ship.id,gang,equipment},row.key,row.text,total,true,staged);
        // An empty source time stays empty even if a phrase has a local default.
        for(const [code,auto] of Object.entries(check.automatic))if(auto&&!Object.hasOwn(manual,code))manual[code]='';
        basis.importStart=excel.importStart(row.text,total,manual);
        row.issues.push(...check.issues);
        if(row.text)texts[row.key]=row.text;
        if(Object.keys(manual).length)values[row.key]=manual;
        bases[row.key]=basis;
        preview.set(row.key,staged);
      }
      if(!list.length)continue;
      if(list.some(r=>!r.skip)){
        ship.gangs=Math.max(ship.gangs,gang);
        preserveUntil(Infinity);
        const before=new Map(timeline.changes.map(c=>[c.time,c]));
        timeline.changes=[...changes].sort((a,b)=>a[0]-b[0]).map(([time,equipment])=>before.get(time)?.equipment===equipment?before.get(time):{time,equipment});
        timelines[groupKey]=timeline;
      }
      const last=list.at(-1);
      let next=last.time+hour;
      while(kept.has(next))next+=hour;
      summary.push({gang,last,next,equipment:equipmentAt(next),added:list.filter(r=>!r.skip).length});
    }
    if(!rows.length)throw Error('Selecione pelo menos um terno e um horário.');
    const end=Math.max(...rows.map(r=>r.time));
    const model=engine.analyze(ship,period(end),false,preview);
    return {ship,data,original:source.original,summary,rows,notes,model,count:preview.size,filled:rows.filter(r=>r.fill).length};
  }
  const el=(type,text='',cls='')=>{
    const node=document.createElement(type);node.className=cls;node.textContent=text;return node;
  };
  const $=id=>document.getElementById(id);
  const launch=el('button','Continuar VOS do Excel');launch.id='import-open';launch.type='button';
  const picker=el('input');picker.type='file';picker.id='import-file';picker.hidden=true;picker.accept='.xlsm,.xlsx';
  const bar=document.querySelector('#ships-view .ship-source');
  bar.firstElementChild.replaceWith(launch,picker);
  const dialog=el('dialog','','av-dialog');dialog.id='import-dialog';dialog.setAttribute('aria-labelledby','import-title');
  dialog.innerHTML='<form><div class="av-form-head"><div class="av-split"><h2 id="import-title">Importar operação do Excel</h2><button type="button" class="av-close" aria-label="Fechar">×</button></div><small id="import-source"></small></div><div class="av-form-body" id="import-body"></div><div class="av-actions"><span role="alert" id="import-error" class="av-error"></span><button type="button" id="import-cancel">Cancelar</button><button type="submit" class="av-primary" id="import-confirm" disabled>Importar e continuar</button></div></form>';
  document.body.append(dialog);
  const body=$('import-body'),error=$('import-error'),confirm=$('import-confirm');
  launch.onclick=()=>window.vosLink?.continueShip()??pick();
  function pick(){picker.value='';picker.click();}
  dialog.querySelector('.av-close').onclick=$('import-cancel').onclick=()=>dialog.close();
  let token=0;
  dialog.addEventListener('close',()=>{token++;body.replaceChildren();dialog.querySelector('form').onsubmit=null;picker.value='';});
  const field=(title,node)=>{
    const wrap=el('label','','av-field');wrap.append(el('span',title),node);return wrap;
  };
  const input=(id,value,type='text')=>{
    const node=el('input');node.type=type;node.id=id;node.value=value;return node;
  };
  const select=(id,choices)=>{
    const node=el('select');node.id=id;
    for(const [key,name] of choices)node.add(new Option(name,key));
    return node;
  };
  // Início do 1º período do navio no site, ou null se ele ainda não tem lançamentos.
  function firstPeriod(data,id){
    const ship=data.fleet.ships.find(s=>s.id===id);
    if(!ship)return null;
    if(Number.isFinite(ship.vos?.start))return ship.vos.start;
    let first=Infinity;
    for(const part of [data.texts,data.values])for(const [key,value] of Object.entries(part)){
      if(!(typeof value==='string'?value.trim():Object.keys(value||{}).length))continue;
      let parts;try{parts=JSON.parse(key);}catch{continue;}
      if(!Array.isArray(parts)||parts[0]!==id)continue;
      const t=engine.stamp({date:parts[2],shift:parts[3],hour:0});
      if(Number.isFinite(t))first=Math.min(first,t);
    }
    return first<Infinity?first:null;
  }
  // Aviso no rodapé: o que entrou e, em seguida, onde o Ctrl+S vai gravar.
  async function announce(message,guarding){
    document.querySelector('.imp-toast')?.remove();
    const toast=el('div','','imp-toast');toast.setAttribute('role','status');
    toast.append(el('strong',message));document.body.append(toast);
    let timer;const last=ms=>{clearTimeout(timer);timer=setTimeout(()=>toast.remove(),ms);};
    if(!guarding)return last(3800);
    const result=await guarding;
    if(!toast.isConnected)return;
    if(!result)return last(3800);
    const line=el('span',result.text);toast.append(line);last(result.undo?10000:7000);
    if(!result.undo)return;
    const back=el('button','Não usar esta planilha');back.type='button';
    back.onclick=async()=>{back.remove();line.textContent=await result.undo();last(5000);};
    // Não some enquanto o ponteiro ou o teclado estiver no aviso.
    for(const name of ['pointerenter','focusin'])toast.addEventListener(name,()=>clearTimeout(timer));
    for(const name of ['pointerleave','focusout'])toast.addEventListener(name,()=>last(5000));
    toast.append(back);
  }
  function showPreview(book,file,handle,targetId){
    const source=snapshot(),fleet=source.data.fleet;
    const id=crypto.randomUUID?.()||'import-'+Date.now();
    body.replaceChildren();
    const name=input('import-name',book.ship.name),berth=window.vosBerth.input(book.ship.berth);berth.id='import-berth';
    name.required=true;name.maxLength=100;name.placeholder='Nome do navio';
    const target=select('import-target',[]);
    const header=el('div','','imp-fields');
    header.append(field('Navio',name),field('Berço',berth),field('Destino',target));
    function targets(){
      const matches=fleet.ships.slice(0,fleet.count).filter(s=>s.name.trim()&&normalize(s.name)===normalize(name.value));
      target.replaceChildren();
      for(const ship of matches)target.add(new Option('Completar '+ship.name+' · '+(ship.berth?'berço '+window.vosBerth.label(ship.berth):'sem berço'),ship.id));
      target.add(new Option('Criar nova operação','new'));
    }
    targets();
    if(targetId&&[...target.options].some(o=>o.value===targetId))target.value=targetId;
    const choose=el('div','','imp-groups'),result=el('div','','imp-result'),controls={};
    body.append(header,el('h3','Primeira escala de cada aba'),el('small','Confira a data do bloco que começa na linha 19, inclusive se os primeiros horários estiverem vazios. As datas sugeridas vêm dos horários salvos no Excel.'),choose,result);
    for(const group of book.groups){
      const g=group.gang,row=el('div','','imp-group');
      const enabled=input('import-use-'+g,'','checkbox');enabled.checked=true;
      const lab=el('label','','av-check');lab.append(enabled,el('strong',window.vosGangLabel(g)));
      const date=input('import-date-'+g,group.date,'date');
      const shift=select('import-shift-'+g,[['','Selecione'],[7,'07–13'],[13,'13–19'],[19,'19–01'],[1,'01–07']]);shift.value=group.shift||'';
      date.setAttribute('aria-label','Data da primeira escala do '+g+'° terno');shift.setAttribute('aria-label','Primeira escala do '+g+'° terno');
      const count=el('small',group.rows.length+(group.rows.length===1?' horário':' horários'));
      const align=el('div','','imp-align');align.hidden=true;
      controls[g]={enabled,date,shift,align,excluded:new Set(),fileDate:group.date||'',fileShift:group.shift||'',touched:false};
      row.append(lab,count,date,shift);choose.append(row);
      if(book.groups.length>1){
        const copy=el('button','Aplicar aos demais');copy.type='button';
        copy.onclick=()=>{for(const c of Object.values(controls)){c.date.value=date.value;c.shift.value=shift.value;c.touched=true;}update();};
        row.append(copy);
      }
      const details=el('details','','imp-lines');details.append(el('summary','Conferir e selecionar horários'));
      for(const item of group.rows){
        const line=el('label'),box=input('import-row-'+g+'-'+item.n,'','checkbox');box.checked=true;
        const label=el('span'),info=el('span'),numbers=Object.entries(item.values).map(([k,v])=>k+' '+v).join(' · ');
        info.append(label,el('small',numbers),el('small',item.text));
        line.append(box,info);details.append(line);
        box.onchange=()=>{if(box.checked)controls[g].excluded.delete(item.n);else controls[g].excluded.add(item.n);update();};
        item.label=label;
      }
      choose.append(align,details);
      enabled.onchange=()=>{date.disabled=shift.disabled=details.hidden=!enabled.checked;update();};
      date.onchange=shift.onchange=()=>{controls[g].touched=true;update();};
    }
    // Planilha sem data: a linha 19 é o 1º período, então vale o 1º período do navio escolhido.
    function suggestDates(){
      const first=firstPeriod(source.data,target.value),slot=first==null?null:period(first);
      for(const c of Object.values(controls)){
        if(c.touched||c.fileDate)continue;
        const fits=slot&&(!c.fileShift||c.fileShift===slot.shift);
        c.date.value=fits?slot.date:'';c.shift.value=c.fileShift||(fits?slot.shift:'');
      }
    }
    // A data escolhida não é a do 1º período do navio: os horários entrariam em outro período.
    function checkStart(c){
      const first=firstPeriod(source.data,target.value),chosen=engine.stamp({date:c.date.value,shift:+c.shift.value,hour:0});
      c.align.replaceChildren();
      c.align.hidden=first==null||!c.enabled.checked||!c.date.value||!c.shift.value||!Number.isFinite(chosen)||chosen===first;
      if(c.align.hidden)return;
      const slot=period(first),name=engine.dateLabel(first)+' · '+c.shift.querySelector('option[value="'+slot.shift+'"]').textContent;
      c.align.append(el('span','No site, o 1º período deste navio é '+name+'. Com a data escolhida, os horários entram em outro período.'));
      if(!c.fileShift||c.fileShift===slot.shift){
        const use=el('button','Usar '+name);use.type='button';
        use.onclick=()=>{c.date.value=slot.date;c.shift.value=slot.shift;c.touched=true;update();};
        c.align.append(use);
      }
    }
    let plan,continuation='',delay;
    dialog.addEventListener('close',()=>clearTimeout(delay),{once:true});
    function update(){
      clearTimeout(delay);result.replaceChildren();error.textContent='';confirm.disabled=true;plan=null;
      const groups={};
      for(const group of book.groups){
        const g=group.gang,ctrl=controls[g];
        checkStart(ctrl);
        const choice=groups[g]={date:ctrl.date.value,shift:+ctrl.shift.value,enabled:ctrl.enabled.checked,excluded:ctrl.excluded};
        for(const item of group.rows){
          const time=engine.stamp(choice)+(item.block*6+item.hour)*hour;
          item.label.textContent='Linha '+item.n+' · '+(choice.shift&&Number.isFinite(time)?when(time)+' · ':'')+eq(item.equipment);
          item.label.parentElement.querySelectorAll('.imp-note').forEach(n=>n.remove());
        }
      }
      try{
        plan=prepare(book,{id,name:name.value,berth:berth.value.trim().replace(/^(?:JBS\s*)?0*([1-4])$/i,'0$1'),target:target.value,groups},source);
      }catch(e){error.textContent=e.message;return;}
      const {summary,rows,count,filled,model,notes}=plan;
      const kept=rows.length-count;
      const title=el('div','','av-split');title.append(el('h3','Prévia da operação'),el('strong',[(count-filled||!filled)&&(count-filled)+' para importar',filled&&filled+' para completar',(kept||!filled)&&kept+' já salvos'].filter(Boolean).join(' · ')));
      result.append(title);
      if(book.verification?.length){
        const audit=el('details','','imp-audit');
        const count=error=>book.verification.filter(i=>!!i.error===error).reduce((s,i)=>s+i.count,0);
        audit.append(el('summary','Verificação do Excel · '+count(true)+' para corrigir · '+count(false)+' avisos'),
          el('small','Arquivo completo na última gravação. A seleção abaixo não altera estes resultados.'));
        for(const item of book.verification){
          const line=el('div');
          line.append(el('b',(item.error?'Corrigir':'Conferir')+' · '+item.title+(item.count>1?' ('+item.count+')':'')));
          if(item.detail)line.append(el('small',item.detail));
          audit.append(line);
        }
        result.append(audit);
      }
      // Hora já salva é mantida por inteiro: mostra o que o Excel tem de diferente nela.
      const saved=new Map(model.records.map(r=>[engine.keyOf(r),r.row]));
      const differs=row=>Object.entries(row.values).filter(([code,v])=>{
        const own=saved.get(row.key),n=own?.values[code]??own?.minutes[code];
        const there=/:/.test(v)?v.split(':').reduce((h,m)=>h*60+ +m,0):+v;
        return (n??0)!==there;
      }).map(([code,v])=>code+' '+v).join(' · ');
      if(filled)result.append(el('small','Nas horas já lançadas, só os campos vazios serão completados. Desmarque em Conferir e selecionar horários as que não quiser.'));
      if(kept||filled){
        const n=rows.filter(r=>(r.skip||r.fill)&&differs(r)).length;
        result.append(el('small','O que já está preenchido no site não muda.'+(n?' '+n+(n===1?' deles tem':' deles têm')+' valores diferentes no Excel. Veja em Conferir e selecionar horários.':'')));
      }
      for(const row of rows){
        const other=(row.skip||row.fill)&&differs(row),kept=other?' Mantém o do site; no Excel está '+other+'.':'';
        const issues=row.issues.join(' · ');
        const note=row.skip?'Já salvo no site. Será mantido.'+kept+(issues?' '+issues[0].toUpperCase()+issues.slice(1)+'.':''):issues;
        if(row.fill){
          const parts=[...Object.entries(row.fill.values).map(([k,v])=>k+' '+v),row.fill.driver&&'DRIVER '+row.fill.driver,row.fill.text&&'observações'].filter(Boolean);
          row.label.parentElement.append(el('small','Completa '+parts.join(' · ')+'.'+kept,'imp-note imp-fill'));
          const list=row.label.closest('details');
          if(!list.dataset.shown){list.dataset.shown='1';list.open=true;}
        }
        if(note)row.label.parentElement.append(el('small',note,'imp-note'));
      }
      const grid=el('div','','imp-table');
      for(const text of ['Terno','Equipamento','Último no arquivo','Novos'])grid.append(el('small',text));
      for(const s of summary)grid.append(el('b',s.gang+'°'),el('span',eq(s.last.equipment)),el('span',when(s.last.time)),el('span',s.added));
      result.append(grid);
      const {hatch,gear,places}=model.overview;
      const open=hatch.bays.filter(b=>b.open).map(b=>'bay '+b.bay+' ('+b.open+')');
      const problems=rows.filter(r=>!r.skip&&r.issues.length);
      const hatchUncertain=problems.some(r=>r.issues.some(s=>/tampas|observa/i.test(s)))||hatch.unknown||hatch.shortages.length;
      const uncertain=hatchUncertain||problems.some(r=>r.issues.some(s=>/gearbox/i.test(s)))||gear[20].unmatched||gear[40].unmatched;
      const balances=el('div','','imp-balances');
      balances.append(el('strong','Saldo pelas frases reconhecidas'),el('span','Tampas abertas · '+(open.join(', ')||(hatchUncertain?'a conferir':'nenhuma registrada'))),
        el('span','Gearboxes em terra · '+[20,40].map(size=>size+' pés ('+gear[size].balance+')').join(' · ')));
      const positions=Object.entries(places).map(([name,p])=>eq(name)+' na bay '+p.bay);
      if(positions.length)balances.append(el('span','Última posição conhecida · '+positions.join(', ')));
      if(uncertain)balances.append(el('small','Saldo parcial. Confira as observações e os saldos iniciais em Conferência.','imp-note'));
      result.append(balances);
      if(problems.length||notes.length){
        const review=el('details','','imp-warnings');review.append(el('summary','Conferir antes de continuar · '+(problems.length+notes.length)));
        for(const row of problems)review.append(el('div',row.gang+'° terno · '+when(row.time)+' · '+row.issues.join(' · ')));
        for(const note of notes)review.append(el('div',note));
        result.append(review);
      }
      if(!count){
        error.textContent='Todos os horários selecionados já estão salvos.';
        // Nada novo para importar: ainda dá para guardar a planilha deste navio.
        const ship=plan.ship&&window.vosAnalysis.fleet().find(s=>s.id===plan.ship.id);
        if(ship&&/\.xlsm$/i.test(file.name)&&window.vosLink){
          const keep=el('button','Guardar esta planilha para '+ship.name,'av-primary');keep.type='button';
          keep.onclick=()=>{
            const starts=Object.values(controls).filter(c=>c.enabled.checked).map(c=>({date:c.date.value,shift:+c.shift.value}));
            const latest=plan.summary.reduce((a,b)=>a.last.time>b.last.time?a:b);
            dialog.close();api.open(ship,{...period(latest.last.time),gang:latest.gang});
            announce(ship.name,window.vosLink.offer(ship,file,handle,starts));
          };
          error.append(' ',keep);
        }
        return;
      }
      if(problems.some(row=>row.invalid)){
        error.textContent='Há células inválidas. Corrija o arquivo ou desmarque os horários indicados.';return;
      }
      const choices=summary.filter(s=>s.added).map(s=>[s.gang,s.gang+'° terno · '+when(s.next)+' · '+eq(s.equipment)]);
      const resume=select('import-resume',[...choices,['analysis','Abrir Conferência']]);
      if(Array.from(resume.options).some(o=>o.value===continuation))resume.value=continuation;
      resume.onchange=()=>{continuation=resume.value;};
      result.append(field('Continuar em',resume));
      confirm.disabled=false;
    }
    name.oninput=()=>{targets();suggestDates();confirm.disabled=true;clearTimeout(delay);delay=setTimeout(update,180);};
    berth.oninput=update;target.onchange=()=>{suggestDates();update();};suggestDates();
    dialog.querySelector('form').onsubmit=event=>{
      event.preventDefault();if(!plan||confirm.disabled)return;
      confirm.disabled=true;
      const resume=$('import-resume').value;
      try{commit(plan);}catch(e){error.textContent=e.message;return;}
      const latest=plan.summary.reduce((a,b)=>a.last.time>b.last.time?a:b);
      const chosen=plan.summary.find(g=>g.gang===+resume)||latest;
      const start=period(resume==='analysis'?latest.last.time:chosen.next);
      dialog.close();
      api.open(plan.ship,{...start,gang:chosen.gang});
      if(resume==='analysis')$('nav-analysis').click();
      let guarding;
      if(/\.xlsm$/i.test(file.name)&&window.vosLink){
        const starts=Object.values(controls).filter(c=>c.enabled.checked).map(c=>({date:c.date.value,shift:+c.shift.value}));
        guarding=window.vosLink.offer(plan.ship,file,handle,starts);
      }
      announce(plan.ship.name+' · '+[plan.count-plan.filled&&(plan.count-plan.filled)+(plan.count-plan.filled===1?' horário importado':' horários importados'),plan.filled&&plan.filled+(plan.filled===1?' horário completado':' horários completados')].filter(Boolean).join(' · '),guarding);
    };
    update();
  }
  picker.onchange=()=>openFile(picker.files[0]);
  async function openFile(file,handle,targetId){
    if(!file)return;
    const loading=++token;
    confirm.disabled=true;error.textContent='';
    $('import-source').textContent=file.name+' · Leitura local, sem executar macros.';
    body.textContent='Lendo os ternos e horários…';dialog.showModal();
    try{
      const book=await window.vosWorkbook.read(file);
      if(token===loading&&dialog.open)showPreview(book,file,handle,targetId);
    }catch(e){
      if(token!==loading||!dialog.open)return;
      body.textContent=e.name==='Error'?e.message:'Não foi possível ler esta planilha. Confira se o arquivo está salvo e sem senha.';
      const retry=el('button','Escolher outro arquivo');retry.type='button';
      retry.onclick=()=>{dialog.close();launch.click();};
      body.append(retry);
      // Arquivo do N4 escolhido aqui por engano: levar direto para a importação certa.
      if(await window.vosWorkbook.kind(file)==='sheet'&&token===loading&&dialog.open){
        try{
          await window.vosAutomatic.readFiles([file]);
          if(token!==loading||!dialog.open)return;
          body.textContent='Este arquivo é um MoveEvent do N4, não uma planilha VOS.';
          const go=el('button','Abrir em Importar N4');go.type='button';go.className='av-primary';
          go.onclick=()=>{dialog.close();window.vosAutomatic.inline(targetId||window.vosAssistant.ship()?.id,[file]);};
          body.append(go,retry);
        }catch{}
      }
    }
  }
  window.vosImport={openFile,pick};
})();
