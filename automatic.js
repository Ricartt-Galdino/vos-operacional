(()=>{
  'use strict';
  const P=window.vosAssistant,N=window.vosMoves,A=window.vosAnalysis,E=window.vosExcel,R=window.vosRecords;
  const {el,btn,label}=P,hour=3600000;
  const page=document.getElementById('automatic-view');
  const clock=t=>new Date(t).toISOString().slice(11,16);
  const equipment=s=>s.replace(/(\d+)$/,' $1');
  // Older drafts use date:shift:hour and cannot be attributed to a ship.
  const stampKey=key=>{
    const r=A.decodeKey(key);
    return r&&{...r,key,time:A.stamp(r)};
  };
  const sorted=list=>list.slice().sort((a,b)=>a.t-b.t);
  const count=(events,code)=>events.filter(e=>e.code===code).length;
  const current=(ship,r)=>E.equipmentFor({id:ship.id,gang:r.gang,equipment:ship.equipment?.[r.gang-1]||''},A.keyOf(r));
  const fields=['time','code','equipment','unit','from','to','visit','eventId','eventType','exclude'];
  async function readFiles(files){
    const records=[],cranes=new Map(),visits=new Set(),positions=new Set();
    let epoch,signature,map;
    for(const file of files){
      let found=false;
      for(const table of await window.vosWorkbook.moves(file)){
        const i=table.rows.slice(0,20).findIndex(row=>Object.values(row).some(x=>/^crane che$/i.test(String(x).trim())));
        if(i<0)continue;
        const columns={};
        for(const [name,,pattern] of N.fields){
          const col=Object.entries(table.rows[i]).find(([,text])=>pattern.test(String(text).trim().toUpperCase()));
          if(col)columns[name]=col[0];
        }
        if(!fields.slice(0,6).every(k=>columns[k]))continue;
        const layout=fields.filter(k=>columns[k]).join(',');
        if(signature&&(layout!==signature||epoch!==table.epoch))throw Error('Há formatos diferentes. Importe um arquivo por vez.');
        signature=layout;epoch=table.epoch;
        map=Object.fromEntries(fields.filter(k=>columns[k]).map(k=>[k,k]));
        for(const row of table.rows.slice(i+1)){
          const item=Object.fromEntries(Object.keys(map).map(k=>[k,row[columns[k]]]));
          records.push(item);
          if(map.exclude&&!/^(no|n|false|não|nao|0)$/i.test(String(item.exclude).trim()))continue;
          const id=N.craneCode(item.equipment),time=N.parseDate(item.time,epoch);
          if(item.visit)visits.add(String(item.visit).trim().toUpperCase());
          for(const slot of [item.from,item.to]){
            const match=/^V-(.+)-\d{6,7}$/i.exec(String(slot).trim());
            if(match)positions.add(match[1].toUpperCase());
          }
          if(!id||!Number.isFinite(time))continue;
          if(!cranes.has(id))cranes.set(id,{id,eq:N.suggestion(id),times:new Set(),first:time,last:time});
          const c=cranes.get(id);
          c.first=Math.min(c.first,time);c.last=Math.max(c.last,time);c.times.add(Math.floor(time/hour)*hour);
        }
        found=true;
      }
      if(!found)throw Error(file.name+' · Selecione o MoveEvent com Crane CHE, From Position e To Position. Para outros formatos, use Lançamentos → Mais → Outros formatos N4.');
    }
    if(!visits.size)for(const pos of positions)visits.add(pos);
    if(visits.size>1)throw Error('Há viagens diferentes. Escolha arquivos de uma única viagem.');
    if(!cranes.size||cranes.size>30)throw Error('Confira as colunas de horário, equipamento e exclusão.');
    return {records,cranes,epoch,map,visit:[...visits][0]};
  }
  function matches(ship,c){
    const gangs=new Set();
    for(const t of c.times){
      const ids=[];
      for(let g=1;g<=5;g++)if(current(ship,P.period(ship.id,g,t))===c.eq)ids.push(g);
      if(!c.eq||ids.length!==1)return '';
      gangs.add(ids[0]);
    }
    return gangs.size===1?[...gangs][0]:'auto';
  }
  // Reuse an observed link only when the target hours are still unassigned.
  function recentGang(ship,c,events){
    if(!c.eq)return '';
    const first=Math.floor(c.first/hour)*hour;
    let last=0,gang=0;
    for(const [key,list] of Object.entries(events)){
      const r=A.decodeKey(key);
      if(r?.id!==ship.id||r.gang>5||!list.some(e=>e.eq===c.eq))continue;
      const t=A.stamp(r);
      if(t>first||first-t>6*hour||t<last)continue;
      gang=t===last&&gang!==r.gang?0:r.gang;last=t;
    }
    if(!gang)return '';
    for(const t of c.times)for(let n=1;n<=5;n++){
      const eq=current(ship,P.period(ship.id,n,t));
      if(eq&&(n===gang?eq!==c.eq:eq===c.eq))return '';
    }
    return gang;
  }
  function preview(ship,input){
    const aliases=new Map(),assignments=new Map(),used=new Set();
    for(const c of input.cranes.values()){
      if(c.gang==='skip'){aliases.set(c.id,'');continue;}
      if(!c.eq||!c.gang)throw Error('Escolha o equipamento e o terno de '+c.id+'.');
      if(used.has(c.eq))throw Error('Equipamento repetido. Confira os vínculos do N4.');
      used.add(c.eq);aliases.set(c.id,c.eq);
      if(c.gang!=='auto')assignments.set(c.id,Number(c.gang));
    }
    if(!used.size)throw Error('Vincule pelo menos um equipamento.');
    const cpd=localStorage.getItem('vos-cpd-v1:'+ship.id);
    const visit=JSON.parse(cpd||'{}').visit;
    const result=N.prepare(ship,input.records,input.map,input.epoch,visit==='Viagem não informada'?'':visit,aliases,assignments);
    const {data}=result.plan,groups=result.groups;
    const keys=new Set(groups.map(g=>g.r.key));
    // A previously imported hour may still need phrases, never add its counts twice.
    for(const k of result.touched){
      if(keys.has(k))continue;
      const r=stampKey(k),events=data.events[k],eq=events[0].eq;
      if(!r||r.gang>5||!used.has(eq))continue;
      groups.push({r,eq,events,values:data.values[k]||{},load:count(events,'LOAD'),disch:count(events,'DISCH'),added:0});
    }
    groups.sort((a,b)=>a.r.time-b.r.time||a.r.gang-b.r.gang);
    for(const g of groups){
      const k=g.r.key,was=current(ship,g.r),basis=data.bases[k];
      g.events=sorted(g.events);g.before=data.texts[k]||'';g.actions=[];g.notes=[];
      g.rates=basis?.rates||E.configuredRates();
      if(g.events.some(e=>e.eq!==g.eq)||basis?.equipment&&basis.equipment!==g.eq&&
        (g.before||Object.keys(g.values).length)||!g.added&&was!==g.eq){
        g.blocked='Confira o equipamento já registrado em Lançamentos.';
      }
      if(was&&was!==g.eq){g.conflict=true;g.notes.push('Trocar '+equipment(was)+' nesta hora');}
      if(g.conflict&&g.added)g.notes.push('Substitui LOAD '+(g.values.LOAD??'—')+' e DISCH '+(g.values.DISCH??'—'));
      g.selected=!g.blocked&&!g.conflict;
    }
    const savedHours=new Map();
    for(const [key,list] of Object.entries(data.events)){
      const r=stampKey(key);
      if(!r||r.id!==ship.id)continue;
      for(const e of list)savedHours.set(e.eq+'@'+r.time,r.gang);
    }
    for(const g of groups){
      const prior=data.events[g.r.key]||[];
      const previousGang=savedHours.get(g.eq+'@'+g.r.time);
      if(previousGang&&previousGang!==g.r.gang&&g.added){
        g.selected=false;
        g.blocked=equipment(g.eq)+' já tem movimentos no '+previousGang+'º terno nesta hora. Confira o vínculo antes de atualizar.';
      }
      const differences=['LOAD','DISCH'].filter(k=>Number(g.values[k]??0)!==count(prior,k));
      if(prior.length&&differences.length){
        g.conflict=true;g.selected=false;
        g.notes.push('VOS diferente do N4 anterior · '+differences.map(k=>k+' '+(g.values[k]??'—')+' no VOS / '+count(prior,k)+' no N4').join(' · '));
      }
      if(prior.length&&g.added)g.notes.push('Atualização · '+prior.length+' anteriores + '+g.added+' novos');
    }
    infer(ship,result);
    const resolve=A.bayFor(ship.id);
    for(const g of groups){
      const places=[];
      for(const e of g.events){
        if(!e.bay)continue;
        const bay=resolve(e.bay);
        if(!bay)continue;
        const zone=e.tier>=80?'deck':e.tier>=2?'porão':'';
        const action=e.code==='LOAD'?'Carga':'Descarga';
        const name=action+' na bay '+bay;
        if(places.at(-1)?.name!==name)places.push({name,zones:[]});
        const zones=places.at(-1).zones;
        if(zone&&zones.at(-1)!==zone)zones.push(zone);
      }
      const uncertain=g.notes.some(n=>n.startsWith('Bays simultâneas'));
      g.route=places.length&&!uncertain?places.map(({name,zones})=>
        name+(zones.length?' ('+zones.join(' → ')+')':'')).join(' → ')+'.':'';
    }
    return {...result,ship,cpd};
  }
  function infer(ship,result){
    const {groups,plan:{data}}=result,resolve=A.bayFor(ship.id),prefs=A.prefs(ship.id);
    const stream=[],prior=new Map(),holds=new Map(),seenHatches=new Set(),manual=new Map();
    const keys=new Set(groups.map(g=>g.r.key));
    for(const [key,list] of Object.entries(data.events)){
      if(keys.has(key)||A.decodeKey(key)?.id!==ship.id)continue;
      for(const e of list)stream.push({...e});
    }
    for(const g of groups)for(const e of g.events)stream.push({...e,g});
    for(const [raw,qty] of Object.entries(prefs.initial||{})){
      const bay=resolve(raw);holds.set(bay,(holds.get(bay)||0)+Number(qty));
    }
    for(const [key,text] of Object.entries(data.texts)){
      const r=stampKey(key);
      if(r?.id!==ship.id||typeof text!=='string'||!text)continue;
      for(const line of text.split('\n')){
        if(!/^\s*HCT\s*:/i.test(line))continue;
        for(const h of R.parseHatchMovements(line)){
          if(!h.bay)continue;
          const bay=resolve(h.bay),k=r.time+'@'+bay;
          manual.set(k,(manual.get(k)||0)+(h.action==='opened'?1:-1)*h.quantity);
        }
      }
    }
    const balances=Array.from(manual,([k,delta])=>{const [t,bay]=k.split('@');return {t:+t,bay,delta};}).sort((a,b)=>a.t-b.t);
    const ambiguous=new Map();
    for(const e of stream){
      if(!e.bay)continue;
      const key=e.eq+'@'+e.t;
      if(!ambiguous.has(key))ambiguous.set(key,new Set());
      ambiguous.get(key).add(resolve(e.bay));
    }
    let cursor=0;
    const lastZone=new Map();
    for(const e of sorted(stream)){
      const {g,eq,t,tier}=e,bay=resolve(e.bay);
      if(!bay)continue;
      while(balances[cursor]?.t<=t){
        const m=balances[cursor++];holds.set(m.bay,Math.max(0,(holds.get(m.bay)||0)+m.delta));
      }
      const last=prior.get(eq),uncertain=ambiguous.get(eq+'@'+t).size>1;
      prior.set(eq,{bay,t,uncertain});
      const zone=tier>=80?'deck':tier>=2?'porão':'';
      const old=lastZone.get(bay);
      if(zone)lastZone.set(bay,zone);
      if(!g||g.blocked)continue;
      if(!last&&!prefs.positions?.[eq])g.start=bay;
      if(uncertain){if(!g.notes.includes('Bays simultâneas · confira a sequência'))g.notes.push('Bays simultâneas · confira a sequência');continue;}
      const from=last?.bay||resolve(prefs.positions?.[eq]);
      if(from&&from!==bay&&!last?.uncertain){
        const done=[...g.before.matchAll(/^\s*CMO\s*:.*?bay\s*(\d+)\s+(?:para|p\/)\s*(?:a\s+)?(?:bay\s*)?(\d+)/gim)]
          .some(m=>resolve(m[1])===from&&resolve(m[2])===bay);
        if(!done){
          const manualCMO=g.values.CMO!=null||/^\s*CMO\s*:/im.test(g.before);
          g.actions.push({code:'CMO',from,bay,t,on:!manualCMO&&!!last&&t-last.t<=hour,casaria:false});
        }
      }
      const key=g.r.time+'@'+bay;
      if(!zone||manual.has(key)||seenHatches.has(key+'@'+zone))continue;
      const open=holds.get(bay)||0;
      const opening=zone==='porão'&&old!=='porão'&&!open;
      const closing=zone==='deck'&&old==='porão';
      if(opening||closing){
        seenHatches.add(key+'@'+zone);
        g.actions.push({code:'HCT',bay,t,opening,qty:'',open});
      }
    }
  }
  function phrases(g){
    return g.actions.flatMap(a=>{
      if(a.code==='CMO')return a.on?['CMO: Translado da bay '+a.from+' para a bay '+a.bay+(a.casaria?', com passagem de casaria':'')+'.']:[];
      if(!a.qty)return [];
      if(!/^[1-9]\d?$/.test(a.qty))throw Error(P.name(g.r)+' · confira a quantidade de tampas.');
      return ['HCT: '+(a.opening?'Abertura':'Fechamento')+' de '+a.qty+(a.qty==='1'?' tampa':' tampas')+' bay '+a.bay+'.'];
    });
  }
  // Tempo digitado na prévia (CMO, HCT) vira ajuste manual da hora.
  // Aceita minutos ("5") ou hh:mm ("00:05"), até 60 min.
  function toTime(value){
    const text=String(value??'').trim();let minutes;
    if(/^\d{1,2}$/.test(text))minutes=Number(text);
    else{const m=/^(\d{1,2}):([0-5]\d)$/.exec(text);if(!m)return null;minutes=Number(m[1])*60+Number(m[2]);}
    return minutes>60?null:String(Math.floor(minutes/60)).padStart(2,'0')+':'+String(minutes%60).padStart(2,'0');
  }
  function times(g){
    const codes=new Set(phrases(g).map(line=>line.split(':')[0])),out={};
    for(const [code,value] of Object.entries(g.times||{})){
      if(!codes.has(code))continue;
      const time=toTime(value);
      if(time===null)throw Error(P.name(g.r)+' · confira o tempo de '+code+' (minutos ou hh:mm, até 60 min).');
      out[code]=time;
    }
    return out;
  }
  // Restrict equipment substitutions to the chosen hours, keeping later assignments.
  function linkHours(ship,d,chosen){
    const slots=new Map();
    for(const g of chosen){
      const id=JSON.stringify([ship.id,g.r.gang]);
      if(!slots.has(id))slots.set(id,new Map());
      slots.get(id).set(g.r.time,g);
    }
    for(const [id,items] of slots){
      const gang=JSON.parse(id)[1];
      const timeline=d.timeline[id]||{initial:ship.equipment?.[gang-1]||'',changes:[]};
      const changes=new Map(timeline.changes.map(x=>[x.time,x.equipment]));
      for(const [time,g] of items){
        if(current(ship,g.r)===g.eq)continue;
        changes.set(time,g.eq);
        const next=P.period(ship.id,gang,time+hour);
        if(!changes.has(next.time))changes.set(next.time,current(ship,next));
      }
      if(changes.size)d.timeline[id]={...timeline,changes:[...changes].sort((a,b)=>a[0]-b[0]).map(([time,equipment])=>({time,equipment}))};
    }
    for(const g of chosen){
      for(let gang=1;gang<=5;gang++){
        if(gang===g.r.gang)continue;
        const other=slots.get(JSON.stringify([ship.id,gang]))?.get(g.r.time);
        if((other?.eq??current(ship,{...g.r,gang}))===g.eq)
          throw Error(P.name(g.r)+' · '+equipment(g.eq)+' já está no '+gang+'º terno. Ajuste os vínculos.');
      }
    }
  }
  const changed=g=>g.selected&&!g.blocked&&(g.added||phrases(g).length||g.setStart);
  function remarks(g,lines){
    const existing=g.before?g.before.split('\n'):[];
    return R.groupSameCodes([existing.join('\n'),...lines].filter(Boolean).join('\n'));
  }
  function apply(result){
    const {ship,groups}=result,chosen=groups.filter(changed);
    if(!chosen.length)throw Error('Nenhuma alteração selecionada.');
    if(localStorage.getItem('vos-cpd-v1:'+ship.id)!==result.cpd)throw Error('O planejamento mudou. Gere uma nova prévia.');
    const plan=JSON.parse(JSON.stringify(result.plan)),d=plan.data;
    linkHours(ship,d,chosen);
    for(const g of chosen){
      const k=g.r.key,lines=phrases(g);
      if(g.added){
        d.events[k]=g.events;
        d.values[k]={...g.values,LOAD:String(g.load),DISCH:String(g.disch)};
      }
      d.bases[k]={...d.bases[k],rates:g.rates,equipment:g.eq};
      if(lines.length)d.texts[k]=remarks(g,lines);
      const fixed=times(g);
      if(Object.keys(fixed).length)d.values[k]={...d.values[k],...fixed};
      if(g.setStart&&g.start){
        const prefs=d.analysis[ship.id]??={};
        (prefs.positions??={})[g.eq]??=g.start;
      }
    }
    P.commit(plan);
    window.dispatchEvent(new Event('vos-equipment-updated'));
    return chosen;
  }
  window.vosAutomatic={readFiles,matches,preview,phrases,apply};
  function select(options,value,caption){
    const node=el('select');
    for(const [key,text] of options)node.add(new Option(text,key));
    node.value=value;node.setAttribute('aria-label',caption);return node;
  }
  function check(on,title,change){
    const node=el('input');node.type='checkbox';node.checked=on;
    node.setAttribute('aria-label',title);node.onchange=()=>change(node.checked);return node;
  }
  function toggle(node,text){
    const wrap=el('label','','af-inline');wrap.append(node,document.createTextNode(text));return wrap;
  }
  const dateTime=t=>A.dateLabel(t)+' · '+clock(t);
  const color=['','var(--terno-1)','var(--terno-2)','var(--terno-3)','var(--terno-4)','var(--terno-5)'];
  let version=0,requestedShip='';
  window.vosAutomatic.open=(id,pick=false)=>{
    requestedShip=id;
    window.showVosView('automatic');window.scrollTo({top:0});
    if(pick)page.querySelector('.af-file input')?.click();
  };
  // Reuse the MoveEvent preview in place. Keep the current ship, gang
  // and schedule mounted behind it, including unsaved choices in the sheet.
  const drawer=el('dialog','','deck-import'),anchor=document.createComment('N4');
  drawer.setAttribute('aria-label','Atualizar movimentos N4');
  page.before(anchor);document.body.append(drawer);
  const back=btn('← Voltar ao preenchimento',()=>drawer.close());
  drawer.append(back);
  function restore(){
    if(page.parentNode!==drawer)return;
    version++;anchor.after(page);page.hidden=true;
    window.dispatchEvent(new CustomEvent('vos-analysis-ship',{detail:''}));
    P.refresh();
  }
  drawer.addEventListener('close',restore);
  window.vosAutomatic.inline=(id,files)=>{
    requestedShip=id;drawer.append(page);page.hidden=false;
    start(files);drawer.showModal();drawer.scrollTop=0;
  };
  function knownShips(fleet,visit){
    if(!visit)return [];
    const ids=new Set();
    for(const [key,list] of Object.entries(JSON.parse(localStorage.getItem('vos-n4-moves-v1')||'{}'))){
      if(list.some(event=>event.route===visit))ids.add(A.decodeKey(key)?.id);
    }
    return fleet.filter(s=>ids.has(s.id)||JSON.parse(localStorage.getItem('vos-cpd-v1:'+s.id)||'{}').visit===visit);
  }
  function start(dropped){

    const generation=++version;
    const fleet=A.fleet();
    const head=el('div','','af-head'),title=el('div');
    title.append(el('small','OPERAÇÃO PORTUÁRIA  /  N4'),el('h1','Importar N4'));
    head.append(title);page.replaceChildren(head);
    if(!fleet.length){
      const empty=el('div','','af-box');
      empty.append(el('strong','Cadastre um navio antes de importar.'),btn('Ir para Navios',()=>window.showVosView('ships'),'af-primary'));
      page.append(empty);return;
    }
    const active=requestedShip||P.ship()?.id||document.getElementById('global-ship-select').value;
    requestedShip='';
    const picker=select(fleet.map(s=>[s.id,s.name]),fleet.find(s=>s.id===active)?.id||fleet[0].id,'Navio');
    picker.disabled=page.parentNode===drawer&&!dropped;
    head.append(label('Navio',picker));
    const source=el('div','','af-box af-file'),intro=el('div'),file=el('input'),status=el('div','','af-error');
    file.type='file';file.multiple=true;file.accept='.xlsx,.xlsm';file.hidden=true;
    status.setAttribute('role','alert');
    const open=btn('Selecionar MoveEvent',()=>file.click(),'af-primary');
    const desc=el('span','Arraste os arquivos .xlsx ou .xlsm da mesma viagem. A leitura é local.');
    intro.append(el('strong','Movimentos realizados · N4'),desc);
    source.append(intro,file,open);
    const content=el('div'),help=el('div','','af-help');
    for(const [name,detail] of [['01   Equipamentos','Confira o equipamento do N4 e escolha o terno.'],['02   Produção','Carga e descarga são separadas por data e hora.'],['03   Ocorrências','Revise os translados e informe quantas tampas movimentou.']]){
      const block=el('div');block.append(el('strong',name),el('span',detail));help.append(block);
    }
    page.append(source,status,content);content.append(help);
    let input,loadId=0,activeId;
    const applied=new Set(),drafts=new Map();
    function render(keepLinks=false){

      const ship=fleet.find(s=>s.id===picker.value);
      window.dispatchEvent(new CustomEvent('vos-analysis-ship',{detail:ship.id}));
      if(!input)return;
      if(input.matches.length&&!input.matches.includes(ship.id)){
        content.replaceChildren(el('p','Viagem vinculada a '+fleet.filter(s=>input.matches.includes(s.id)).map(s=>s.name).join(' / ')+'. Confira o navio.','af-error'));
        return;
      }
      const cranes=[...input.cranes.values()];
      if(!keepLinks){activeId=cranes[0].id;applied.clear();drafts.clear();}
      const panel=el('section','','af-box'),grid=el('div','','af-cranes'),review=el('div');
      const h=el('div','','af-head');
      h.append(el('h2','Escolha o equipamento'),el('span',ship.name));
      const tabs=el('div','','af-picker');
      panel.append(h,tabs,grid);content.replaceChildren(panel,review);
      const choices=[['','Escolher terno'],...Array.from({length:5},(_,i)=>[i+1,(i+1)+'° TERNO']),['auto','Seguir horários do VOS'],['skip','Ignorar equipamento']];
      const active=input.cranes.get(activeId);
      function switchTo(id){
        activeId=id;render(true);if(drawer.open)drawer.scrollTop=0;else window.scrollTo({top:0});
      }
      let previous={};
      try{previous=JSON.parse(localStorage.getItem('vos-n4-moves-v1')||'{}');}catch{}
      for(const c of cranes){
        if(!keepLinks||Number(c.gang)>5)c.gang=matches(ship,c)||recentGang(ship,c,previous);
        const tab=btn('',()=>{if(c!==active)switchTo(c.id);});
        tab.setAttribute('aria-pressed',String(c===active));
        tab.dataset.crane=c.id;
        tabs.append(tab);
        const rename=()=>{tab.textContent=(applied.has(c.id)?'✓ ':'')+(c.eq?equipment(c.eq)+' · ':'')+c.id;};
        rename();
        if(c!==active)continue;
        const box=el('div','','af-link'),meta=el('div');
        meta.append(el('strong',c.id),el('span',clock(c.first)+' – '+clock(c.last)));
        const eq=select(E.equipmentOptions.map(id=>[id,id?equipment(id):'Equipamento']),c.eq,'Equipamento '+c.id);
        const gang=select(choices,c.gang,'Terno de '+c.id);
        const refresh=()=>{box.style.setProperty('--gang',color[c.gang]||'var(--line-3)');rename();};
        eq.onchange=()=>{c.eq=eq.value;c.gang=matches(ship,c);gang.value=c.gang;refresh();run();};
        gang.onchange=()=>{c.gang=gang.value;refresh();run();};
        refresh();box.append(meta,eq,gang);grid.append(box);
      }

      function run(){
        review.replaceChildren();status.textContent='';
        if(!active.gang||active.gang==='skip'){
          review.append(el('div',active.gang==='skip'?'Equipamento ignorado. Selecione outro acima.':'Escolha o terno de '+active.id+' para conferir os horários.','af-prompt'));return;
        }
        try{
          const records=input.records.filter(row=>N.craneCode(row.equipment)===active.id);
          const result=preview(ship,{...input,records,cranes:new Map([[active.id,active]])});
          const token=[active.id,active.eq,active.gang].join('/');
          // Rebuild against the latest stored balances, carrying only unsaved choices.
          const previous=drafts.get(token);
          for(const g of result.groups){
            const prior=previous?.get(g.r.key);
            if(!prior||g.blocked||prior.blocked||g.conflict&&!prior.conflict)continue;
            g.selected=prior.selected;
            if(g.start)g.setStart=prior.setStart;
            for(const a of g.actions){
              const old=prior.actions.find(b=>b.code===a.code&&b.t===a.t&&b.bay===a.bay&&b.opening===a.opening&&b.from===a.from);
              if(old)Object.assign(a,a.code==='CMO'?{on:old.on,casaria:old.casaria}:{qty:old.qty});
            }
          }
          drafts.set(token,new Map(result.groups.map(g=>[g.r.key,g])));
          renderReview(review,result,active,done=>{
            drafts.delete(token);
            applied.add(active.id);
            tabs.querySelector('[aria-pressed=true]').textContent='✓ '+equipment(active.eq)+' · '+active.id;
            const next=cranes.find(c=>!applied.has(c.id)&&c.gang!=='skip');
            if(next)done.prepend(btn('Próximo equipamento · '+(next.eq?equipment(next.eq):next.id)+' →',()=>switchTo(next.id),'af-primary'));
          });
        }catch(e){status.textContent=e.message;}
      }
      run();
    }
    async function load(files){
      if(!files.length)return;
      const token=++loadId;
      status.textContent='';input=null;content.replaceChildren();
      open.disabled=true;desc.textContent='Lendo movimentos…';
      try{
        const parsed=await readFiles(files);
        if(generation!==version||token!==loadId)return;
        input=parsed;
        const matches=knownShips(fleet,input.visit);
        input.matches=matches.map(s=>s.id);
        if(matches.length===1&&!picker.disabled)picker.value=matches[0].id;
        const all=[...input.cranes.values()],first=Math.min(...all.map(c=>c.first)),last=Math.max(...all.map(c=>c.last));
        desc.textContent=(input.visit?'Viagem '+input.visit+' · ':'')+dateTime(first)+' até '+(A.dateLabel(first)===A.dateLabel(last)?clock(last):dateTime(last));
        open.textContent='Trocar arquivo';
        if(dropped&&matches.length!==1&&fleet.length>1){
          const choose=el('div','','af-box');
          choose.append(el('strong','Confirme o navio desta viagem'));
          for(const s of matches.length?matches:fleet)choose.append(btn(s.name,()=>{picker.value=s.id;render();},'af-primary'));
          content.replaceChildren(choose);
        }else render();
      }catch(e){
        desc.textContent='Confira o arquivo do N4.';status.textContent=e.message;
        const vos=files.length===1&&await window.vosWorkbook.kind(files[0])==='vos';
        if(vos&&token===loadId){
          status.textContent='Este arquivo é uma planilha VOS, não um MoveEvent. ';
          status.append(btn('Continuar VOS do Excel',()=>window.vosImport.openFile(files[0],null,picker.value),'af-primary'));
        }
      }
      finally{if(token===loadId)open.disabled=false;}
    }
    picker.onchange=()=>render();
    file.onchange=()=>{const files=Array.from(file.files);file.value='';return load(files);};
    source.ondragover=e=>{e.preventDefault();source.classList.add('over');};
    source.ondragleave=()=>source.classList.remove('over');
    source.ondrop=e=>{e.preventDefault();source.classList.remove('over');load(Array.from(e.dataTransfer.files));};
    render();
    if(dropped)load(dropped);
  }
  function renderReview(root,result,active,onApplied){
    const {groups,ship,duplicates,skipped}=result;
    const box=el('section','','af-box'),top=el('div','','af-head'),summary=el('span');
    top.append(el('h2',equipment(active.eq)+' · Conferir por horário'),summary);box.append(top);root.append(box);
    if(skipped.length){
      const details=el('details','','af-warn');
      details.append(el('summary',skipped.length+' registros ignorados · ver motivos'),...skipped.slice(0,50).map(t=>el('div',t)));
      box.append(details);
    }
    const addedEvents=groups.flatMap(g=>g.added?g.events.filter(e=>!result.plan.data.events[g.r.key]?.includes(e)):[]);
    summary.textContent='Novos movimentos · Carga '+count(addedEvents,'LOAD')+' · Descarga '+count(addedEvents,'DISCH')+'    /    '+duplicates+' repetidos';
    if(!groups.length){box.append(el('div','Nenhum movimento disponível para estes vínculos.','af-prompt'));return;}
    const conflicts=groups.filter(g=>g.conflict||g.blocked);
    const repeated=groups.filter(g=>!g.added&&!g.conflict&&!g.blocked).length;
    const delta=el('div','','deck-delta');
    delta.append(el('b',addedEvents.length?'+'+addedEvents.length+' novos':'Nenhum movimento novo'));
    if(repeated)delta.append(el('span',repeated+(repeated===1?' horário já importado':' horários já importados')));
    if(conflicts.length)delta.append(el('strong',conflicts.length+' para conferir'),el('span','Divergências ficam desmarcadas. Confira antes de substituir valores.'));
    box.append(delta);
    const note=el('div','O percurso aparece apenas para conferência. Confira os translados e informe quantas tampas foram movimentadas, se houver.','af-note');
    box.append(note);
    const footer=el('div','','af-bottom'),total=el('div'),error=el('div','','af-error');
    error.setAttribute('role','alert');
    const submit=btn('Aplicar no VOS',()=>{
      try{
        const rows=apply(result);
        const done=el('section','','af-box af-done');
        done.append(el('h2',ship.name+' · '+rows.length+(rows.length===1?' linha atualizada':' linhas atualizadas')),
          el('span','Dados salvos neste navegador. Abra um horário para continuar o preenchimento.'));
        const links=el('div','','af-shortcuts');
        const first=rows.at(-1);
        done.append(btn('Continuar · '+P.name(first.r)+' →',()=>R.open(ship,first.r),'af-primary'));
        for(const g of rows){
          const link=btn(P.name(g.r)+' · '+equipment(g.eq)+' →',()=>R.open(ship,g.r));
          link.style.setProperty('--gang',color[g.r.gang]);links.append(link);
        }
        done.append(links,btn('Nova importação',()=>page.querySelector('.af-file input')?.click()));
        root.replaceChildren(done);onApplied(done);if(drawer.open)drawer.scrollTop=0;else window.scrollTo({top:0});
      }catch(e){error.textContent=e.message;}
    },'af-primary');
    const hatches=[];
    function refresh(){
      error.textContent='';
      try{
        const extra=new Map();
        for(const {g,a,fill} of hatches){
          const open=Math.max(0,a.open+(extra.get(a.bay)||0));
          if(fill){
            fill.hidden=!open||!!a.qty||!g.selected;
            fill.textContent='Usar saldo · '+open;
            fill.dataset.qty=open;
          }
          if(g.selected&&/^[1-9]\d?$/.test(a.qty))
            extra.set(a.bay,(extra.get(a.bay)||0)+(a.opening?1:-1)*Number(a.qty));
        }
        const selected=groups.filter(changed);
        const added=selected.reduce((n,g)=>n+g.added,0);
        const lines=selected.flatMap(phrases);
        selected.forEach(times);
        total.textContent=ship.name+' · '+equipment(active.eq)+' · '+added+' movimentos novos · '+lines.length+' frases';
        submit.disabled=!selected.length;
        submit.textContent=selected.length?'Aplicar '+selected.length+(selected.length===1?' linha':' linhas')+' no VOS':'Sem alterações';
      }catch(e){submit.disabled=true;error.textContent=e.message;}
    }
    footer.append(total,submit);
    const grid=el('div','','af-grid');
    const prior=new Set(groups.filter(g=>!g.added&&!g.blocked&&!g.notes.length&&!g.actions.length));
    if(prior.size){
      const showAll=check(false,'Mostrar horas sem novos movimentos',on=>{
        for(const node of grid.querySelectorAll('.af-previous'))node.hidden=!on;
        for(const day of grid.querySelectorAll('.af-day')){
          let n=day.nextElementSibling;
          while(n?.classList.contains('af-row')&&n.hidden)n=n.nextElementSibling;
          day.hidden=!n?.classList.contains('af-row');
        }
      });
      box.append(toggle(showAll,'Mostrar horários sem alterações ('+prior.size+')'));
      grid.classList.add('af-filter');
      grid.refreshFilter=showAll.onchange;
    }
    const header=el('div','','af-row af-labels');
    for(const t of ['Horário','Terno / equipamento','Carga','Descarga','Bays e ocorrências'])header.append(el('span',t));
    grid.append(header);
    let day='';
    for(const g of groups){
      if(day!==A.dateLabel(g.r.time)){day=A.dateLabel(g.r.time);grid.append(el('div',day,'af-day'));}
      const row=el('div','','af-row'),info=el('div'),actions=el('div','','af-actions');
      if(prior.has(g))row.classList.add('af-previous');
      row.style.setProperty('--gang',color[g.r.gang]);
      const main=check(g.selected,P.name(g.r),on=>{g.selected=on;update();});
      main.disabled=!!g.blocked;
      info.append(el('strong',g.r.gang+'° TERNO'),el('span',equipment(g.eq)));
      const cell=(n,title)=>{const v=el('div',String(n),'af-count');v.prepend(el('span',title));return v;};
      row.append(toggle(main,A.label(g.r.time)),info,cell(g.load,'Carga'),cell(g.disch,'Descarga'),actions);
      actions.append(el('span',clock(g.events[0].t)+' – '+clock(g.events.at(-1).t),'af-route'));
      const threshold=P.gapMinutes(ship.id,g.r.gang)*60000;
      for(let i=1;i<g.events.length;i++){
        const prev=g.events[i-1],next=g.events[i];
        if(next.t-prev.t>=threshold)actions.append(el('span','Intervalo entre movimentos · '+clock(prev.t)+' – '+clock(next.t)+' · conferir','af-route'));
      }
      if(g.blocked)actions.append(el('div',g.blocked,'af-warn'));
      if(!g.added)actions.append(el('span','Produção já importada','af-route'));
      for(const text of g.notes)actions.append(el('div',text,'af-warn'));
      const fields=el('fieldset');
      if(g.route)fields.append(el('span',g.route,'af-route'));
      else fields.append(el('span','Confira as bays. Percurso automático indisponível.','af-warn'));
      if(g.start)fields.append(toggle(check(!!g.setStart,'Bay inicial',on=>{g.setStart=on;update();}),'Usar bay '+g.start+' como posição inicial'));
      for(const a of g.actions){
        const line=el('div','','af-action');
        if(a.code==='CMO'){
          const text='Translado '+a.from+' → '+a.bay;
          const c=check(a.on,text,on=>{a.on=on;cas.disabled=!on;update();});
          const cas=check(a.casaria,'Casaria',on=>{a.casaria=on;update();});cas.disabled=!a.on;
          line.append(toggle(c,text));
          if(g.eq.startsWith('STS'))line.append(toggle(cas,'Casaria'));
        }else{
          const text=(a.opening?'Abrir':'Fechar')+' · bay '+a.bay;
          const q=el('input');q.type='text';q.inputMode='numeric';q.maxLength=2;q.placeholder='Qtd.';q.setAttribute('aria-label',text+' · quantidade de tampas');
          q.value=a.qty;q.oninput=()=>{a.qty=q.value.trim();update();};
          line.append(el('strong',text),q,el('span','tampas'));
          const fill=a.opening?null:btn('',()=>{q.value=fill.dataset.qty;q.oninput();});
          if(fill)line.append(fill);
          hatches.push({g,a,fill});
        }
        fields.append(line);
      }
      const output=el('div','','af-output');actions.append(fields,output);
      function update(initial=false){
        row.classList.toggle('af-off',!g.selected);fields.disabled=!g.selected;
        output.replaceChildren();
        if(g.selected){
          try{
            const lines=phrases(g);
            for(const text of lines)output.append(el('div',text));
            if(lines.length){
              const text=remarks(g,lines),all=R.summarizeOccurrences(text);
              const row=E.previewOperations({id:ship.id,gang:g.r.gang,equipment:g.eq},g.r.key,text,all);
              const edits=el('div','','af-times');
              if(all.moves)edits.append(timeField('CMO',row.CMO));
              if(all.opened+all.closed)edits.append(el('span','HCM '+row.HCM,'af-time-count'),timeField('HCT',row.HCT));
              if(edits.childElementCount)output.append(edits);
              if(['HCT','CMO','HCM'].some(key=>g.values[key]!=null&&!g.times?.[key]))output.append(el('div','Ajustes já lançados serão mantidos.','af-warn'));
            }
          }catch(e){output.textContent=e.message;}
        }
        if(!initial)refresh();
      }
      // Campo de tempo editável. Vazio ou igual ao calculado volta ao automático.
      function timeField(code,calculated){
        const auto=toTime(calculated)||'';
        const box=el('div','','af-time'),input=el('input');
        input.type='text';input.inputMode='numeric';input.maxLength=5;input.placeholder=auto||'hh:mm';
        input.setAttribute('aria-label','Tempo de '+code+' · '+P.name(g.r));
        input.title='Minutos ou hh:mm. Apague para voltar ao calculado.';
        const edited=()=>Object.hasOwn(g.times||{},code);
        input.value=edited()?(toTime(g.times[code])||g.times[code]):auto;
        const reset=btn(auto?'Voltar a '+auto:'Limpar',()=>{delete g.times[code];input.value=auto;sync();refresh();},'af-reset');
        reset.title='Voltar ao tempo calculado';
        function sync(){
          const text=input.value.trim();
          box.classList.toggle('af-edited',edited());
          box.classList.toggle('af-invalid',!!text&&toTime(text)===null);
          reset.hidden=!edited();
        }
        input.oninput=()=>{
          const text=input.value.trim();g.times??={};
          if(!text||toTime(text)===auto)delete g.times[code];else g.times[code]=text;
          sync();
          if(!text||toTime(text)!==null)refresh();
        };
        input.onchange=()=>{refresh();};
        input.onblur=()=>{const time=toTime(input.value);if(time){input.value=time;if(edited())g.times[code]=time;}else if(!input.value.trim())input.value=auto;sync();};
        input.onkeydown=e=>{if(e.key==='Enter')input.blur();};
        box.append(el('span',code),input,reset);sync();
        return box;
      }
      grid.append(row);update(true);
    }
    grid.refreshFilter?.();
    box.append(grid);root.append(error,footer);refresh();
  }
  window.addEventListener('vos-view',e=>{if(drawer.open){drawer.close();restore();}if(e.detail==='automatic'){page.hidden=false;start();}else{version++;}});
  window.addEventListener('vos-fleet-updated',()=>{if(!page.hidden)start();});
  const dropHint=el('div','Solte o arquivo: MoveEvent do N4, planilha VOS ou backup','n4-drop-hint');
  dropHint.hidden=true;document.body.append(dropHint);
  const fileDrag=e=>Array.from(e.dataTransfer?.types||[]).includes('Files');
  let hideHint;
  document.addEventListener('dragover',e=>{
    if(e.defaultPrevented||!fileDrag(e))return;
    e.preventDefault();
    if(document.querySelector('dialog[open]')||!A.fleet().length)return;
    dropHint.hidden=false;clearTimeout(hideHint);hideHint=setTimeout(()=>dropHint.hidden=true,500);
  });
  document.addEventListener('drop',async e=>{
    dropHint.hidden=true;
    if(e.defaultPrevented||!fileDrag(e))return;
    e.preventDefault();
    if(document.querySelector('dialog[open]'))return;
    const files=Array.from(e.dataTransfer.files);
    if(!files.length)return;
    // Pedir já o acesso ao arquivo: depois do primeiro await o navegador não entrega mais.
    const item=Array.from(e.dataTransfer.items||[]).find(i=>i.kind==='file');
    const access=files.length===1&&item?.getAsFileSystemHandle?item.getAsFileSystemHandle().catch(()=>null):null;
    // Cada arquivo vai para o lugar certo: backup, planilha VOS ou MoveEvent.
    const kinds=await Promise.all(files.map(f=>window.vosWorkbook.kind(f)));
    if(kinds.length===1&&kinds[0]==='backup'){window.vosSafety?.open();return P.notify('Para restaurar o backup, use "Restaurar de arquivo" em Dados e backup.');}
    if(kinds.length===1&&kinds[0]==='vos'){
      const handle=await access;
      return window.vosImport.openFile(files[0],handle?.kind==='file'?handle:null);
    }
    if(!A.fleet().length)return P.notify('Cadastre um navio antes de importar o MoveEvent.');
    if(kinds.some(k=>k!=='sheet'))return P.notify('Solte um MoveEvent (.xlsx), uma planilha VOS (.xlsm) ou um backup (.json).');
    if(document.body.dataset.view==='automatic')start(files);
    else window.vosAutomatic.inline(P.ship()?.id,files);
  });
})();
