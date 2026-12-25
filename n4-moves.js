(()=>{
  'use strict';
  const P=window.vosAssistant,A=window.vosAnalysis,E=window.vosExcel;
  const {body,status,actions,dialog,el,btn,label}=P;
  const hour=3600000,tidy=v=>String(v??'').trim().toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
  function parseDate(value,epoch=Date.UTC(1899,11,30)){
    const text=tidy(value);
    if(/^\d{5}(?:\.\d+)?$/.test(text)&&+text>30000&&+text<90000)return epoch+Math.round(+text*86400)*1000;
    const m=/^(\d{2,4})[-/]([A-Z]{3}|\d\d?)[-/](\d{2,4})[ T](\d{2}):?(\d{2})(?::?(\d{2}))?(?:\.\d+)?$/.exec(text);
    if(!m)return NaN;
    const mon='JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC'.split(' ').indexOf(m[2])+1||+m[2];
    const first=m[1].length===4||m[3].length===2&&/[A-Z]/.test(m[2]);
    if(!first&&m[3].length!==4)return NaN;
    const y=first?+m[1]:+m[3],day=first?+m[3]:+m[1];
    const t=Date.UTC(y<100?2000+y:y,mon-1,day,+m[4],+m[5],+(m[6]||0));
    return mon>=1&&mon<=12&&new Date(t).getUTCDate()===day&&+m[4]<24&&+m[5]<60&&+(m[6]||0)<60?t:NaN;
  }
  const clock=t=>new Date(t).toISOString().slice(11,16);
  const order=list=>list.slice().sort((a,b)=>a.t-b.t);
  function facts(list,id,showGaps=true,gang){
    const limit=P.gapMinutes(id,gang);
    const sorted=order(list),bays=[];
    const operational=A.bayFor(id);
    for(const item of sorted){
      const bay=operational(item.bay);
      if(bay&&bay!==bays.at(-1))bays.push(bay);
    }
    const gaps=[];
    if(showGaps)for(let i=1;i<sorted.length;i++)if(sorted[i].t-sorted[i-1].t>=limit*60000)gaps.push(clock(sorted[i-1].t)+'–'+clock(sorted[i].t));
    const route=bays.length?(bays.length===1?'Bay ':'Bays ')+bays.join(' → '):'';
    return [sorted.length===1?'Movimento às '+clock(sorted[0].t):'Primeiro '+clock(sorted[0].t)+' · último '+clock(sorted.at(-1).t),route,gaps.length?'Intervalos ≥'+limit+' min a conferir: '+gaps.join(', '):''].filter(Boolean).join(' · ');
  }
  function summary(r,records){
    const list=r.n4;
    if(!list?.length)return;
    const load=list.filter(x=>x.code==='LOAD').length;
    const changed=load!==(r.row.values.LOAD||0)||list.length-load!==(r.row.values.DISCH||0)||list.some(x=>x.eq!==r.equipment);
    const detail=el('span','N4 · '+facts(list,r.id,false)+(changed?' · Diverge do lançamento atual':''),changed?'pa-warning':'');
    detail.title='Posições originais N4 · '+([...new Set(list.map(e=>e.bay).filter(Boolean))].join(', ')||'sem bay');
    return detail;
  }
  const craneCode=v=>tidy(v).replace(/[\s-]/g,'').replace(/^(STS|MHC)(\d)$/,'$10$2');
  function suggestion(code){
    const id=code.replace(/^S0*([12])$/,'STS0$1');
    return id&&E.equipmentOptions.includes(id)?id:'';
  }
  function prepare(ship,records,map,epoch,visit,aliases=new Map(),assignments){
    const plan=P.snapshot(),data=plan.data,groups=new Map(),skipped=[],seen=new Map(),byGkey=new Map();
    const savedKeys=new Map(),touched=new Set();
    let duplicates=0,knownVisit=tidy(visit);
    for(const [k,list] of Object.entries(data.events)){
      if(A.decodeKey(k)?.id!==ship.id)continue;
      for(const event of list){
        seen.set(event.id,event);
        savedKeys.set(event,k);
        if(event.gkey)byGkey.set(event.gkey,event);
        if(event.route&&knownVisit&&knownVisit!==event.route)throw Error('O CPD e os movimentos anteriores têm viagens diferentes. Confira o navio.');
        knownVisit||=event.route;
      }
    }
    const visits=new Set();
    for(const [index,row] of records.entries()){
      const get=k=>map[k]?tidy(row[map[k]]):'';
      const raw=get('code'),unit=get('unit').replace(/\s/g,'');
      const code=['EXPORT','LOAD','CARGA','L','UNIT_LOAD'].includes(raw)?'LOAD':['IMPORT','DISCH','DSCH','DISCHARGE','DESCARGA','D','UNIT_DISCH'].includes(raw)?'DISCH':'';
      const crane=craneCode(get('equipment')),eq=aliases.get(crane)??suggestion(crane);
      const direction=code==='LOAD'?'to':'from';
      const t=parseDate(get('time'),epoch),slot=map[direction]?get(direction):get('bay');
      const match=/^(?:V-(.+)-)?(\d{2,3})\d{2}(\d{2})$/.exec(slot);
      const route=get('visit')||match?.[1]||'';
      const reason=msg=>skipped.push((unit||'Registro '+(index+1))+' · '+msg);
      const gkey=get('eventId'),previous=byGkey.get(gkey);
      if(map.exclude&&!['NO','N','NAO','FALSE','0'].includes(get('exclude'))){
        reason(previous?'Exclusão no N4 de movimento já importado. Confira o lançamento anterior.':'Excluído ou sem confirmação no campo Exclude.');
        continue;
      }
      if(map.eventType&&(!code||get('eventType')!=='UNIT_'+code)){reason('Tipo de evento diferente de carga ou descarga informada.');continue;}
      if(crane&&!eq){reason(crane+' · sem equipamento vinculado.');continue;}
      if(!unit||!code||!eq||!Number.isFinite(t)){reason('Confira unidade, tipo, equipamento ou horário.');continue;}
      if(map[direction]&&!match){reason('Posição a bordo inválida na '+(direction==='to'?'carga':'descarga')+'.');continue;}
      if(map.visit&&!get('visit')&&!match?.[1]){reason('Viagem não informada.');continue;}
      if(match?.[1]&&route!==match[1]){reason('A viagem da posição diverge da viagem informada.');continue;}
      if(route)visits.add(route);
      if(knownVisit&&route&&route!==knownVisit){reason('Viagem diferente de '+knownVisit);continue;}
      const bay=match?String(+match[2]):/^\d{1,3}$/.test(slot)?String(+slot):'';
      const event={t,eq,code,bay,route,tier:match?+match[3]:0,id:JSON.stringify([unit,code,t])};
      if(gkey)event.gkey=gkey;
      const old=previous||seen.get(event.id);
      if(old){
        if(old.id!==event.id||(old.n4eq||old.eq)!==eq||old.bay!==bay||old.tier!==event.tier||old.gkey&&gkey&&old.gkey!==gkey)
          throw Error(unit+' · mesmo movimento com dados divergentes. Confira o arquivo antes de importar.');
        if(savedKeys.has(old))touched.add(savedKeys.get(old));
        duplicates++;
        continue;
      }
      const time=Math.floor(t/hour)*hour;
      const possible=[];
      for(let gang=1;gang<=5;gang++){
        const r=P.period(ship.id,gang,time),key=A.keyOf(r);
        const assigned=E.equipmentFor({id:ship.id,gang,equipment:ship.equipment?.[gang-1]||''},key);
        const choice=assignments?.get(crane);
        if(choice?choice===gang:assigned===eq)possible.push({...r,key});
      }
      if(possible.length!==1){reason(eq+' · '+A.dateLabel(t)+' '+clock(t)+' · '+(possible.length?'mais de um terno':'sem terno correspondente'));continue;}
      const r=possible[0];
      seen.set(event.id,event);
      if(gkey)byGkey.set(gkey,event);
      if(!groups.has(r.key)){
        const saved=data.events[r.key]||[],values=data.values[r.key]||{};
        const count=c=>saved.filter(x=>x.code===c).length;
        const conflict=['LOAD','DISCH'].some(c=>values[c]!=null?(!saved.length||Number(values[c])!==count(c)):count(c)>0)||saved.some(x=>x.eq!==eq);
        groups.set(r.key,{r,eq,events:[...saved],conflict,values,added:0});
      }
      const g=groups.get(r.key);
      if(g.eq!==eq)throw Error(P.name(r)+' · dois equipamentos no mesmo terno. Confira os vínculos.');
      g.events.push(event);g.added++;
    }
    if(!knownVisit&&visits.size>1)throw Error('Há mais de uma viagem no arquivo. Separe por viagem antes de importar.');
    for(const g of groups.values()){
      g.load=g.events.filter(x=>x.code==='LOAD').length;
      g.disch=g.events.length-g.load;
    }
    return {plan,touched,groups:[...groups.values()].sort((a,b)=>a.r.time-b.r.time||a.r.gang-b.r.gang),duplicates,skipped,visit:knownVisit||[...visits][0]};
  }
  function apply(result,selected){
    if(!selected.length)throw Error('Escolha ao menos uma hora.');
    for(const g of selected){
      const d=result.plan.data,k=g.r.key;
      if(g.events.some(e=>e.eq!==g.eq))throw Error('Equipamento anterior divergente. Confira a atribuição do terno.');
      d.events[k]=order(g.events);
      d.bases[k]??={equipment:g.eq,rates:E.configuredRates()};
      const row=d.values[k]??={};
      row.LOAD=String(g.load);row.DISCH=String(g.disch);
    }
    P.commit(result.plan);
  }
  const fields=[
    ['time','Data e hora do movimento',/^(MOVE TIME|TIME COMPLETED|TIME OF MOVE|COMPLETED|MOVETIME|MOVE DATETIME|DATA HORA|DATA E HORA|HORARIO|TIMESTAMP)$/],
    ['equipment','Guindaste',/^(QC|CRANE|CRANE CHE|CHE|EQUIPAMENTO|EQUIPMENT|EQUIP|CHE ID|CRANE ID|QC ID|EQUIP ID|GUINDASTE)$/],
    ['code','Tipo ou categoria',/^(MOVE KIND|MOVE TYPE|MOV|TIPO|CATEGORY|CATEGORIA|TIPO DE MOVIMENTO)$/],
    ['unit','Contêiner',/^(UNIT NBR|UNIT ID|CONTAINER|UNIDADE|UNIT|CONTAINER NBR)$/],
    ['bay','Bay ou posição a bordo',/^(BAY|POSITION|POSICAO|VESSEL POSITION)$/],
    ['visit','Viagem comum',/^(VISIT|VVD|VESSEL VISIT|CARRIER VISIT|VIAGEM)$/],
    ['from','Origem da descarga',/^FROM POSITION$/],
    ['to','Destino da carga',/^TO POSITION$/],
    ['eventId','Identificador do evento',/^EVENT GKEY$/],
    ['eventType','Evento N4',/^EVENT TYPE$/],
    ['exclude','Excluir do cálculo',/^EXCLUDE$/]
  ];
  const required=['time','equipment','code','unit'];
  function open(){
    const ship=P.ship();P.show('Movimentos realizados · N4');
    const file=el('input');file.type='file';file.accept='.xlsx,.xlsm';
    const panel=el('div','','n4-panel'),preview=el('div','','n4-preview');
    body.append(el('div','Escolha o MoveEvent do navio em horário de Brasília. Use movimentos concluídos, com uma unidade por linha.','n4-hint'),file,panel,preview);
    file.onchange=async()=>{
      if(!file.files.length)return;
      panel.replaceChildren();preview.replaceChildren();status.textContent='Lendo…';actions.replaceChildren();file.disabled=true;
      try{
        const tables=await window.vosWorkbook.moves(file.files[0]);
        if(!tables.length)throw Error('Nenhuma tabela encontrada.');
        if(!panel.isConnected)return;
        const sheet=el('select');tables.forEach((t,i)=>sheet.add(new Option(t.name,String(i))));
        const header=el('select'),selectors=el('div','','pa-fields'),mapping={};
        const settings=el('div','','pa-flex');settings.append(label('Aba',sheet),label('Cabeçalho',header));
        const confirm=el('input');confirm.type='checkbox';
        const details=el('details'),cranes=el('div','','pa-fields'),links=new Map();
        details.append(el('summary','Conferir colunas da planilha'),settings,selectors);
        const consent=label('Conferi o navio, os equipamentos e os horários dos movimentos realizados.',confirm);
        consent.prepend(confirm);
        panel.append(details,el('strong','Equipamentos do N4 → '+ship.name),cranes,consent);
        const check=btn('Conferir movimentos',inspect,'pa-primary');
        function reset(){actions.replaceChildren(check);status.textContent='';preview.replaceChildren();}
        const layoutKey='vos-n4-columns-v1';
        const signature=()=>JSON.stringify(Object.entries(tables[sheet.value].rows[+header.value]).map(([c,t])=>[c,tidy(t)]));
        function linkCranes(){
          links.clear();cranes.replaceChildren();
          const col=mapping.equipment.value;
          if(!col)return;
          const counts=new Map();
          for(const row of tables[sheet.value].rows.slice(+header.value+1)){
            const id=craneCode(row[col]);
            if(id)counts.set(id,(counts.get(id)||0)+1);
          }
          if(counts.size>30){cranes.append(el('span','Confira a coluna de guindaste.','pa-warning'));return;}
          for(const [code,count] of counts){
            const select=el('select');
            for(const id of E.equipmentOptions)select.add(new Option(id?id.replace(/(\d+)$/,' $1'):'Ignorar',id));
            select.value=suggestion(code);
            links.set(code,select);cranes.append(label(code+' · '+count+(count===1?' linha':' linhas'),select));
          }
        }
        function columns(){
          reset();selectors.replaceChildren();confirm.checked=false;
          const rows=tables[sheet.value].rows,i=+header.value;
          let saved;
          try{saved=JSON.parse(localStorage.getItem(layoutKey));}catch{}
          const known=saved?.header===signature()?saved.map:null;
          for(const [key,title,pattern] of fields){
            const select=el('select');mapping[key]=select;select.add(new Option(required.includes(key)?'Selecione':'Opcional',''));
            for(const [col,text] of Object.entries(rows[i])){
              select.add(new Option(col+' · '+text+' — '+(rows[i+1]?.[col]||'').slice(0,36),col));
              if(pattern.test(tidy(text))&&(!select.value||key==='code'&&tidy(text)==='MOVE KIND'))select.value=col;
            }
            if(known&&key in known)select.value=known[key];
            selectors.append(label(title,select));
          }
          details.open=required.some(k=>!mapping[k].value);
          linkCranes();
        }
        function headings(){
          header.replaceChildren();
          const rows=tables[sheet.value].rows.slice(0,20);
          let best=-1;
          rows.forEach((r,i)=>{
            const vals=Object.values(r);
            header.add(new Option(vals.join(' · ').slice(0,52),String(i)));
            const score=fields.filter(([, ,pattern])=>vals.some(v=>pattern.test(tidy(v)))).length;
            if(score>best){best=score;header.value=i;}
          });
          columns();
        }
        sheet.onchange=headings;header.onchange=columns;confirm.onchange=reset;
        selectors.onchange=cranes.onchange=e=>{
          reset();confirm.checked=false;
          if(e.target===mapping.equipment)linkCranes();
        };
        headings();
        function inspect(){
          reset();
          try{
            if(!confirm.checked)throw Error('Confirme a origem dos movimentos antes da prévia.');
            const map=Object.fromEntries(Object.entries(mapping).map(([k,v])=>[k,v.value]));
            const cols=Object.values(map).filter(Boolean);
            if(!map.unit||!map.time||!map.equipment||!map.code||new Set(cols).size!==cols.length)throw Error('Selecione colunas distintas para os campos obrigatórios.');
            const table=tables[sheet.value],visit=JSON.parse(localStorage.getItem('vos-cpd-v1:'+ship.id)||'{}').visit;
            if(/^(LAST MOVE|ULTIMA MOVIMENTACAO|YARD LAST MOVE)/.test(tidy(table.rows[+header.value][map.time])))
              throw Error('A última movimentação pode ser de pátio. Selecione a hora de conclusão da operação do navio.');
            const aliases=new Map([...links].map(([id,select])=>[id,select.value]));
            if(![...aliases.values()].some(Boolean))throw Error('Vincule ao menos um equipamento do N4.');
            const result=prepare(ship,table.rows.slice(+header.value+1),map,table.epoch,visit==='Viagem não informada'?'':visit,aliases);
            const {groups,duplicates,skipped}=result;
            const added=groups.reduce((n,g)=>n+g.added,0);
            preview.append(el('strong',added+(added===1?' novo':' novos')+' · '+duplicates+' repetidos · '+skipped.length+' ignorados'));
            const loads=groups.reduce((n,g)=>n+g.events.slice(-g.added).filter(e=>e.code==='LOAD').length,0);
            if(added)preview.append(el('div','Novos movimentos · Carga '+loads+' · Descarga '+(added-loads)));
            preview.append(el('small',result.visit?'Viagem de referência · '+result.visit:'Sem viagem identificada. Confira o navio selecionado.'));
            if(skipped.length){
              if(skipped.some(t=>/sem terno correspondente|mais de um terno/.test(t)))
                preview.append(el('p','Confira o equipamento no horário do movimento. Se começou antes, abra a primeira hora de trabalho do terno, ajuste o equipamento e importe novamente.','pa-warning'));
              const info=el('details');info.append(el('summary','Conferir ignorados (primeiros 50)'),...skipped.slice(0,50).map(t=>el('p',t)));preview.append(info);
            }
            if(!groups.length)return;
            if(groups.some(g=>g.conflict))preview.append(el('div','Linhas com ajustes ficam desmarcadas. Selecioná-las substitui carga e descarga pelos totais acumulados do N4.','pa-warning'));
            for(const g of groups){
              const cb=el('input');cb.type='checkbox';cb.checked=!g.conflict;g.cb=cb;
              const row=el('div','','pa-preview');
              row.append(label(P.name(g.r)+' · '+g.eq+' · LOAD '+(g.values.LOAD??'—')+' → '+g.load+' · DISCH '+(g.values.DISCH??'—')+' → '+g.disch+' ',cb),el('small',facts(g.events,ship.id,true,g.r.gang)));
              if(g.conflict)row.append(el('div','Conferir antes de substituir','pa-warning'));
              preview.append(row);
            }
            const applyButton=btn('Aplicar seleção',()=>{
              try{
                const chosen=groups.filter(g=>g.cb.checked);
                apply(result,chosen);
                try{localStorage.setItem(layoutKey,JSON.stringify({header:signature(),map}));}catch{}
                dialog.close();
                const n=chosen.reduce((sum,g)=>sum+g.added,0);
                P.notify(ship.name+' · N4 · '+n+(n===1?' movimento importado':' movimentos importados')+' · '+chosen.length+(chosen.length===1?' linha atualizada':' linhas atualizadas'));
              }catch(e){P.error(e);}
            },'pa-primary');
            const selected=el('small');
            function selection(){
              const chosen=groups.filter(g=>g.cb.checked);
              const n=chosen.reduce((sum,g)=>sum+g.added,0);
              selected.textContent=n+(n===1?' movimento novo':' movimentos novos');
              applyButton.textContent=chosen.length?'Aplicar '+chosen.length+(chosen.length===1?' linha':' linhas'):'Aplicar seleção';
              applyButton.disabled=!chosen.length;
            }
            for(const g of groups)g.cb.onchange=selection;
            selection();actions.replaceChildren(selected,applyButton);
          }catch(e){P.error(e);}
        }
      }catch(e){P.error(e);}finally{file.disabled=false;}
    };
  }
  // Correção de movimentos baixados no guindaste errado. O arquivo original não muda:
  // o movimento passa para o terno certo, guarda o equipamento do N4 em n4eq e
  // cada correção fica registrada para poder ser desfeita.
  const fixKey='vos-n4-fixes-v1';
  const readFixes=()=>{try{return JSON.parse(localStorage.getItem(fixKey)||'{}');}catch{return {};}};
  function shift(plan,from,to,ids,toEq){
    const d=plan.data,source=d.events[from]||[],moved=source.filter(e=>ids.includes(e.id));
    if(!moved.length||moved.length!==ids.length)throw Error('Os movimentos mudaram. Confira a Conferência novamente.');
    d.events[from]=source.filter(e=>!ids.includes(e.id));
    if(!d.events[from].length)delete d.events[from];
    d.events[to]=order([...(d.events[to]||[]),...moved.map(e=>{
      const next={...e,eq:toEq,n4eq:e.n4eq||e.eq};
      if(next.n4eq===toEq)delete next.n4eq;
      return next;
    })]);
    for(const code of ['LOAD','DISCH']){
      const n=moved.filter(e=>e.code===code).length;if(!n)continue;
      const a=d.values[from]??={},b=d.values[to]??={};
      a[code]=String(Math.max(0,Number(a[code]||0)-n));
      b[code]=String(Number(b[code]||0)+n);
    }
    d.bases[to]??={equipment:toEq,rates:E.configuredRates()};
    return moved;
  }
  function move(fix){
    const plan=P.snapshot(),moved=shift(plan,fix.from,fix.to,fix.ids,fix.toEq);
    P.commit(plan);
    const all=readFixes(),list=all[fix.ship]||[];
    list.push({at:Date.now(),from:fix.from,to:fix.to,ids:fix.ids,fromEq:moved[0].eq,toEq:fix.toEq,bay:fix.bay});
    all[fix.ship]=list.slice(-50);
    try{localStorage.setItem(fixKey,JSON.stringify(all));}catch{}
    return moved.length;
  }
  function undo(ship){
    const all=readFixes(),list=all[ship]||[],last=list.at(-1);
    if(!last)return 0;
    const plan=P.snapshot();
    shift(plan,last.to,last.from,last.ids,last.fromEq);
    P.commit(plan);
    list.pop();all[ship]=list;localStorage.setItem(fixKey,JSON.stringify(all));
    return last.ids.length;
  }
  const fixes=ship=>readFixes()[ship]||[];
  window.vosN4Fix={move,undo,fixes};
  window.vosMoves={open,summary,prepare,apply,parseDate,fields,craneCode,suggestion};
})();
