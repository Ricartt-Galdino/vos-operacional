(()=>{
  'use strict';
  const A=window.vosAnalysis,P=window.vosAssistant,R=window.vosRecords,S=window.vosStatement;
  const {el,btn}=P;
  const colors=['','#245ed2','#108156','#b65608','#8050b7','#007d91'];
  const eqName=eq=>eq?eq.replace(/(\d+)$/,' $1'):'—';
  const clock=t=>new Date(t).toISOString().slice(11,16);
  const pad=x=>String(x).padStart(2,'0');
  const count=(n,s,p)=>n+' '+(n===1?s:p);
  const root=el('section','','deck-panel'),bar=el('div','','deck-bar'),body=el('div','','deck-body');
  root.setAttribute('aria-label','Painel da operação');
  document.querySelector('.book-nav').after(root);root.append(bar,body);
  const buttons={},label=el('span','','deck-time');
  let mode='map',selected='',context='',state;
  try{mode=localStorage.getItem('vos-deck-folded')==='1'?'':'map';}catch{}
  for(const [key,title,icon] of [
    ['map','Mapa e ternos','M2 6l5-3 6 3 5-3v11l-5 3-6-3-5 3zM7 3v11M13 6v11'],
    ['gaps','Intervalos','M18 10a8 8 0 1 1-16 0 8 8 0 1 1 16 0M10 5v5l3 2'],
    ['review','Revisão','M3 5l2 2 3-4M10 5h7M3 13l2 2 3-4M10 13h7']
  ]){
    const b=btn(title,()=>switchMode(mode===key?'':key));
    b.insertAdjacentHTML('afterbegin','<svg width="16" height="16" viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="'+icon+'"/></svg>');
    b.dataset.pane=key;buttons[key]=b;b.append(el('small'));bar.append(b);
  }
  const update=btn('Atualizar N4',()=>window.vosAutomatic.inline(P.ship().id),'deck-update');
  const fold=btn('',()=>switchMode(mode?'':'map'),'deck-fold');
  bar.append(label,update,fold);
  function switchMode(next,persist=true){
    mode=next;
    if(persist)try{localStorage.setItem('vos-deck-folded',mode?'0':'1');}catch{}
    P.refresh();
  }
  function setField(id,value){
    const f=document.getElementById(id);
    if(f){f.value=value;f.dispatchEvent(new Event('input',{bubbles:true}));}
  }
  function openForm(code,bay,qty,from){
    const b=document.querySelector('#phrase-buttons [data-code="'+code+'"]');
    if(!b)return P.notify('Ative '+code+' em Personalizar frases.');
    b.click();
    if(code==='CMO'){
      if(from)setField('cmo-from',from);
      setField('cmo-to',bay);
    }else{
      document.querySelector('[name=hct-operation][value="'+(qty?'Fechamento':'Abertura')+'"]')?.click();
      setField('hct-bay',bay);setField('hct-quantity',qty||'');
      document.getElementById('hct-quantity')?.select();
    }
  }
  // Bays are operational groups, never inferred physical slots. N4 counts
  // are independent of manual VOS totals. Preserve the original positions.
  function model(ship,m,o,r){
    const resolve=A.bayFor(ship.id),bays=new Map(),latest=new Map(),evidence=new Map();
    function get(value){
      const key=String(+value);
      if(!/^\d{1,3}$/.test(key)||!+value)return;
      if(!bays.has(key))bays.set(key,{key,load:0,disch:0,deck:0,hold:0,open:0,work:false,positions:new Set(),pins:[],history:new Map()});
      return bays.get(key);
    }
    function visit(b,row){
      if(!b.history.has(row.key))b.history.set(row.key,{row,load:0,disch:0,opened:0,closed:0,routes:[]});
      return b.history.get(row.key);
    }
    for(const [eq,value] of Object.entries(m.options.positions||{})){
      const b=get(resolve(value));
      if(b)(b.starts??=[]).push(eqName(eq));
    }
    for(const [k,plan] of Object.entries(window.vosPlan.bays(ship.id)||{})){
      const b=get(k);if(b)b.plan=plan;
    }
    for(const h of o.hatch.bays){
      const b=get(h.bay);if(b){b.open=h.open;b.check=!!h.unmatched;b.work=!!(h.opened||h.closed);}
    }
    for(const row of m.records){
      if(row.time>r.time)continue;
      if(row.equipment&&(row.places.size||row.routes.length||row.n4.length))evidence.set(row.equipment,row.time);
      for(const bay of row.places){const b=get(bay);if(b){b.work=true;visit(b,row);}}
      for(const {from,to} of row.routes){
        for(const b of [get(from),get(to)])if(b)visit(b,row).routes.push(from+' → '+to);
      }
      if(row.total.codes.HCT)for(const line of row.lines.filter(l=>l.code==='HCT')){
        for(const e of R.parseHatchMovements(line.line)){
          const b=e.bay&&get(resolve(e.bay));if(b)visit(b,row)[e.action]+=e.quantity;
        }
      }
      for(const e of row.n4){
        const b=get(resolve(e.bay));if(!b)continue;
        b.positions.add(e.bay);b.work=true;
        const v=visit(b,row);
        if(e.code==='LOAD'){b.load++;v.load++;}
        if(e.code==='DISCH'){b.disch++;v.disch++;}
        if(e.tier>=80)b.deck++;else if(e.tier>=2)b.hold++;
        if(e.eq!==row.equipment)continue;
        const last=latest.get(e.eq);
        if(!last||e.t>last.t)latest.set(e.eq,{t:e.t,bay:b.key,row});
        else if(e.t===last.t&&last.bay!==b.key)last.ambiguous=true;
      }
    }
    const crews=m.current.filter(x=>x.time===r.time).map(row=>{
      const eq=row.equipment,known=o.lastKnown.get(eq),event=latest.get(eq);
      let bay=known?.bay,source=known?.record?'VOS '+A.label(known.record.time):'Inicial';
      const shared=m.current.some(x=>x!==row&&x.time===r.time&&x.data&&row.data&&eq&&eq===x.equipment);
      if(event&&event.row.time===evidence.get(eq)&&(known||o.uncertain.has(eq))&&
          (!known?.record||event.row.time>known.record.time||event.row.time===known.record.time&&!known.record.routes.length)){
        bay=event.ambiguous?'':event.bay;
        source='N4 '+(A.dateLabel(event.t)!==A.dateLabel(r.time)?A.dateLabel(event.t)+' ':'')+clock(event.t);
      }
      const mismatch=row.n4.some(e=>e.eq!==eq);
      if(shared||!eq||mismatch)bay='';
      const b=get(bay),crew={row,eq,bay:b?.key,source:b?source:shared||mismatch||event?.ambiguous||o.uncertain.has(eq)?'Conferir':'—'};
      if(b)b.pins.push(crew);
      return crew;
    });
    return {bays:[...bays.values()].sort((a,b)=>+b.key-Number(a.key)),crews,active:crews.find(c=>c.row.gang===r.gang)};
  }
  function mirror(box,{crews}){
    const line=el('div','','deck-crew deck-cols');
    for(const title of ['Terno','Guindaste / Operador','Bay','Carga','Desc.','MPH'])line.append(el('span',title));
    box.append(line);
    for(const {row,eq,bay,source} of crews){
      const b=btn('',()=>{if(row.gang!==state.r.gang)R.open(state.ship,row);},'deck-crew');
      b.style.setProperty('--crew',colors[row.gang]);b.setAttribute('aria-pressed',String(row.gang===state.r.gang));
      const driver=window.gangHours.driverAt(row),adj=window.gangHours.adjust(row.key);
      const mph=window.vosMph.calculate(row.row,adj),v=row.row.values;
      const name=el('span',eqName(eq)),place=el('span',bay?pad(bay):'—');
      name.append(el('small',driver||(eq?'Sem operador':'')));
      place.append(el('small',source==='—'?'':source));place.title=source;
      const rate=el('b',mph.reason?'—':mph.value.toLocaleString('pt-BR',{maximumFractionDigits:1}));
      if(!mph.reason&&mph.value<mph.target)rate.className='deck-low';
      rate.title=mph.reason||'Meta '+mph.target+' MPH';
      const value=(k,n)=>v[k]==null&&!n?'—':String((v[k]||0)+(n||0));
      b.append(el('strong',row.gang+'º'),name,place,el('span',value('LOAD',adj.load2)),el('span',value('DISCH',adj.disch2)),rate);
      b.title='Abrir '+row.gang+'º terno · '+A.label(row.time)+(row.data&&!S.requested(row,true,state.ship)?' · NOT REQUESTED':'');
      if(row.data&&!S.requested(row,true,state.ship))name.lastChild.textContent='Fora do REQ';
      box.append(b);
    }
  }
  function mapPanel(){
    const {ship,r,m,o}=state,modelData=model(ship,m,o,r),{bays,active}=modelData;
    const layout=el('div','','deck-split'),left=el('div','','deck-map'),right=el('div','','deck-mirror');
    layout.append(left,right);mirror(right,modelData);
    const side=String(ship.side||'').trim().toUpperCase();
    const base=side==='BB'?'BB':'BE',pref='vos-mapa-v1:'+ship.id;
    let options={};
    try{options=JSON.parse(localStorage.getItem(pref))||{};}catch{}
    const flipped=options.side===side&&options.flipped,port=flipped?base!=='BB':base==='BB';
    function change(patch){
      try{localStorage.setItem(pref,JSON.stringify({...options,side,flipped,...patch}));}
      catch{return P.notify('Não foi possível salvar a visualização.');}
      draw();
    }
    const known=bays[0]?.key||0,limit=Math.max(+known,Number(options.last)||0);
    // A sequência é uma referência operacional, não um plano estrutural do navio.
    const existing=new Set(bays.map(b=>+b.key));
    const split=!!m.options.bayGroups?.separate;
    for(let i=split?1:2;i<=Math.min(999,limit);i+=split?1:4){
      if(!existing.has(i))bays.push({key:String(i),empty:true,pins:[],positions:[],history:new Map()});
    }
    bays.sort((a,b)=>port?a.key-b.key:b.key-a.key);
    const chosen=bays.find(b=>b.key===selected)||bays.find(b=>b.key===active?.bay)||bays.find(b=>b.open)||bays.find(b=>b.work)||bays.find(b=>!b.empty)||bays[0];
    const head=el('div','','deck-legend');
    const heading=el('b','Bays do navio');
    heading.title='Esquema até a última bay informada. Os espaços sem registro são estimados pela numeração.';
    const flip=btn((port?'← Proa':'Proa →')+(!flipped&&['BB','BE'].includes(side)?' · '+side:''),()=>change({flipped:!flipped}),'deck-flip');
    flip.title='Girar navio · altera apenas o mapa. '+(side?'Bordo cadastrado: '+side:'Bordo não cadastrado.');
    flip.setAttribute('aria-pressed',String(!!flipped));
    flip.setAttribute('aria-label','Girar navio. Proa à '+(port?'esquerda':'direita'));
    const end=el('label','Última bay ','deck-end'),field=el('input');
    field.type='number';field.min=1;field.max=999;field.placeholder=known?pad(known):'—';
    field.value=options.last||'';field.title='Para mostrar espaços além da última bay conhecida. Apague para usar o limite automático.';
    field.onchange=()=>{if(field.checkValidity())change({last:Number(field.value)});else field.reportValidity();};
    field.onkeydown=e=>{if(e.key==='Enter')field.blur();};
    end.append(field);
    head.append(heading,flip,end,el('span','Prevista','plan'),el('span','Trabalhada','work'),el('span','Tampas abertas','hatch'));
    left.append(head);
    if(!chosen){
      const empty=el('div','','deck-empty');
      empty.append(el('strong','Onde o guindaste começou?'),el('span','Defina a bay inicial ou importe o MoveEvent para montar o mapa.'),btn('Definir bay inicial',()=>A.openInitialBays(ship,r.equipment)));
      left.append(empty);return layout;
    }
    const rail=el('div','','deck-scroll'),shipBox=el('div','','deck-ship'),grid=el('div','','deck-bays');
    const diagram=el('div','','deck-diagram'),axis=el('div','','deck-axis');
    axis.append(el('span','Deck'),el('span','Porão'),el('span','Bay'));
    diagram.append(axis,rail);
    shipBox.classList.toggle('is-bb',port);
    shipBox.style.minWidth=(bays.reduce((s,b)=>s+Math.max(b.key.length>2?34:29,b.pins.length*28+3),0)+94)+'px';
    shipBox.innerHTML='<svg viewBox="0 0 800 100" preserveAspectRatio="none" aria-hidden="true"><path fill="#294e67" d="M2 40H745L758 33H799L777 72Q761 95 731 95H42Q20 95 10 69Z"/><path fill="#137e87" d="M15 79H771Q756 98 733 98H43Q24 98 15 79"/><path fill="#e1edf3" d="M34 53H764L750 81H45Z"/><circle cx="778" cy="44" r="3.5" fill="#b9d0dd"/><g fill="#f1f6fa" stroke="#728fa3" stroke-width="1.5"><path d="M12 40V13H35V40ZM8 13V5H40V13Z"/><path stroke="#31576c" stroke-width="4" stroke-dasharray="5 2" d="M10 9H39M15 21H33M15 29H33"/></g></svg>';
    const info=el('div','','deck-detail'),history=el('div','','deck-history');
    function selectBay(item,button,manual=true){
      if(manual)selected=item.key;
      history.replaceChildren();history.hidden=true;
      for(const c of grid.children)c.setAttribute('aria-pressed',String(c===button));
      const title=el('b','Bay '+pad(item.key));
      const parts=[];
      if(item.load+item.disch)parts.push('N4 · Carga '+item.load+' / Descarga '+item.disch,[item.hold&&'Porão '+item.hold,item.deck&&'Deck '+item.deck].filter(Boolean).join(' · '));
      if(item.plan)parts.push('Previsto · Carga '+item.plan.LOAD+' / Descarga '+item.plan.DISCH);
      if(item.starts?.length)parts.push('Bay inicial · '+item.starts.join(', '));
      if(item.open)parts.push(count(item.open,'tampa aberta','tampas abertas'));
      if(item.check)parts.push('Conferir fechamentos');
      const sources=new Set([...item.positions,...(item.plan?.sources||[])].map(Number));
      if(sources.size>1||sources.size&& !sources.has(+item.key))parts.push('Posições '+[...sources].sort((a,b)=>a-b).join('/'));
      if(item.plan)parts.push('Deck '+item.plan.deck+' / Porão '+item.plan.hold);
      const text=el('span',parts.filter(Boolean).join('   ·   ')||item.pins.map(c=>eqName(c.eq)+' · '+c.source).join(' / ')||(item.empty?'Espaço estimado · sem registro':'Referência do VOS'));
      info.replaceChildren(title,text);
      if(item.history.size){
        const toggle=btn('Histórico',()=>{
          history.hidden=!history.hidden;
          toggle.setAttribute('aria-expanded',String(!history.hidden));
          if(history.hidden||history.childElementCount)return;
          for(const h of [...item.history.values()].reverse()){
            const {row}=h;
            const entries=[h.load&&'Carga '+h.load,h.disch&&'Descarga '+h.disch,
              h.opened&&'Abriu '+h.opened,h.closed&&'Fechou '+h.closed,...h.routes].filter(Boolean);
            const link=btn('',()=>R.open(ship,row),'deck-issue');
            link.style.setProperty('--crew',colors[row.gang]);
            link.append(el('strong',row.gang+'º · '+eqName(row.equipment)),el('b',A.dateLabel(row.time)+' · '+A.label(row.time)),
              el('span',entries.join(' · ')||'Bay registrada'),el('b','Abrir →'));
            history.append(link);
          }
        });
        toggle.setAttribute('aria-expanded','false');info.append(toggle);
      }
      if(active?.eq&&item.key!==active.bay)info.append(btn('Transladar → '+pad(item.key),()=>openForm('CMO',item.key,0,active.bay)));
      if(item.starts?.length&&!item.work)info.append(btn('Editar início',()=>A.openInitialBays(ship,r.equipment)));
      info.append(btn(item.open?'Fechar tampas':'Abrir tampas',()=>openForm('HCT',item.key,item.open)));
    }
    for(const b of bays){
      const cell=btn('',()=>selectBay(b,cell),'deck-slot');
      cell.dataset.bay=b.key;
      cell.classList.toggle('worked',b.work);cell.classList.toggle('opened',!!b.open);
      const pins=el('span','','deck-pins');
      if(b.pins.length>1)cell.style.minWidth=b.pins.length*28+'px';
      for(const c of b.pins){
        const pin=el('i','T'+c.row.gang);pin.style.setProperty('--crew',colors[c.row.gang]);
        if(b.pins.length===1)pin.append(el('span',' · '+c.eq));
        pins.append(pin);
      }
      const hatch=el('span',b.open||'','deck-cover');
      const level=k=>{
        const n=b[k]||0,plan=b.plan?.[k]||0;
        const node=el('span',n||'','deck-tier'+(n?' actual':plan?' planned':''));
        node.title=(k==='deck'?'Deck':'Porão')+' · '+n+' movimentos N4'+(plan?' · '+plan+' previstos':'');
        return node;
      };
      cell.classList.toggle('empty',!!b.empty);
      cell.append(pins,level('deck'),hatch,level('hold'),el('b',pad(b.key)));
      cell.title=['Bay '+b.key,b.empty?'Espaço estimado':b.open?b.open+' em aberto':b.work?'Trabalhada':b.plan?'Prevista':'Referência','Deck '+(b.deck||0)+' · Porão '+(b.hold||0),...b.pins.map(c=>c.row.gang+'º terno · '+eqName(c.eq)+' · '+c.source)].join(' · ');
      cell.setAttribute('aria-label',cell.title);grid.append(cell);
      if(b===chosen)cell.dataset.chosen='1';
    }
    const target=grid.querySelector('[data-chosen]');
    selectBay(chosen,target,false);shipBox.append(grid);rail.append(shipBox);left.append(diagram,info,history);
    requestAnimationFrameSafe(()=>{
      if(rail.isConnected)rail.scrollLeft=target.getBoundingClientRect().left-rail.getBoundingClientRect().left-rail.clientWidth/2+target.offsetWidth/2;
    });
    return layout;
  }
  function requestAnimationFrameSafe(fn){if(window.requestAnimationFrame)window.requestAnimationFrame(fn);else fn();}

  function timeGaps(){
    const list=el('div','','deck-list'),{gaps,r,ship}=state;
    list.append(el('b','Escala · todos os ternos'),el('span','A partir de 10 min entre movimentos do mesmo equipamento. Confira o motivo antes de lançar.'));
    if(!gaps.length)list.append(el('p',state.m.current.some(x=>x.n4.length)?'Nenhum intervalo a revisar.':'Sem movimentos N4 nesta escala.'));
    for(const g of gaps){
      const b=btn('',()=>{
        if(g.r.key!==r.key)R.open(ship,g.r);
        P.stopDialog('',false,g);
      },'deck-issue');
      b.style.setProperty('--crew',colors[g.r.gang]);
      const info=el('span',g.detail);
      if(g.hint)info.append(el('b',g.hint,'deck-hint'));
      b.append(el('strong',g.r.gang+'º · '+eqName(g.r.equipment)),el('b',clock(g.a)+' – '+clock(g.b)+' · '+(g.b-g.a)/60000+' min'),info,el('b','Conferir →'));
      list.append(b);
    }
    return list;
  }
  function audit(ship,origin){
    const rows=window.vosExport.records(ship),review=S.review(ship,rows,origin);
    if(!rows.length)return review;
    const end={...rows.at(-1),hour:5};
    const model=A.analyze(ship,end,true);
    const handled=new Set(['not-requested','driver','equipment','duration','invalid','missing-time','missing-phrase','future']);
    const seen=new Set();
    for(const item of model.pending){
      if(handled.has(item.rule)||!item.r.data)continue;
      const k=item.r.key+'|'+item.message;
      if(seen.has(k))continue;
      seen.add(k);review.issues.push([item.r,item.message,item]);
    }
    return review;
  }
  function checklist(ship,origin,leave=()=>{}){
    const {issues,completion,checks}=audit(ship,origin);
    const list=el('div','','deck-list');
    list.append(el('b','Todos os ternos e períodos'),el('span',issues.length?count(issues.length,'alerta','alertas'):'Sem alertas nos lançamentos'));
    function rowLink([r,message,issue]){
      const b=btn('',()=>{
        leave();S.close();R.open(ship,r,issue?.field,issue?.code);switchMode('',false);
      },'deck-issue');
      b.style.setProperty('--crew',colors[r.gang]);
      b.append(el('strong',r.gang+'º terno'),el('b',A.dateLabel(r.time)+' · '+A.label(r.time)),el('span',message),el('b','Abrir →'));
      return b;
    }
    for(const item of issues)list.append(rowLink(item));
    if(completion.length||checks.length){
      const details=el('details');details.append(el('summary','Conferir no fechamento · '+(completion.length+checks.length)));
      for(const item of completion)details.append(rowLink(item));
      for(const message of checks)details.append(btn(message+' →',()=>{
        leave();window.resumeVosShip(ship);S.openMain();
      },'deck-issue deck-vessel'));
      list.append(details);
    }
    list.dataset.total=issues.length+completion.length+checks.length;
    return list;
  }
  function draw(){
    if(!state)return;
    const {r,ship,gaps}=state;
    for(const [k,b] of Object.entries(buttons))b.setAttribute('aria-pressed',String(k===mode));
    fold.textContent=mode?'Recolher ↑':'Expandir ↓';
    fold.setAttribute('aria-label',mode?'Recolher painel':'Expandir painel');
    fold.setAttribute('aria-expanded',String(!!mode));
    label.textContent=(mode==='map'?'Últimas posições · até ':'')+A.label(r.time);
    if(!mode){
      const b=state.o.lastKnown.get(r.equipment)?.bay,open=state.o.hatch.bays.reduce((sum,x)=>sum+x.open,0);
      label.textContent=[eqName(r.equipment),b&&'Bay '+b,open&&count(open,'tampa aberta','tampas abertas'),A.label(r.time)].filter(Boolean).join(' · ');
    }
    buttons.gaps.querySelector('small').textContent=gaps.length||'';
    body.hidden=!mode;
    if(mode==='map')body.replaceChildren(mapPanel());
    else if(mode==='gaps')body.replaceChildren(timeGaps());
    else if(mode==='review'){
      const list=checklist(ship);
      list.append(btn('Exportar Excel',()=>document.getElementById('nav-export').click(),'deck-update'));
      body.replaceChildren(list);
    }else body.replaceChildren();
  }
  function refresh(ship,m,o,r){
    const k=r.key;
    if(context!==k){context=k;selected='';}
    const gaps=P.movementGaps(m.records,ship.id).filter(g=>g.r.current);
    state={ship,m,o,r,gaps};draw();
  }
  window.addEventListener('vos-context',()=>{
    state=null;body.replaceChildren();label.textContent='';
    buttons.gaps.querySelector('small').textContent='';
  });
  window.vosDeck={refresh,model,checklist,audit};
})();
