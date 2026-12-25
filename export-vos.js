(()=>{
  'use strict';
  const W=window.vosWorkbook,A=window.vosAnalysis,E=window.vosExcel,R=window.vosRecords;
  const {el,btn}=window.vosAssistant;
  const hour=3600000,day=24*hour;
  const names=['1ST','2ND','3RD','4TH','5TH','6TH'].map(s=>s+' GANG');
  const starts=[1,7,13,19],pad=n=>String(n%24).padStart(2,'0');
  const label=n=>pad(n)+'00 x '+pad(n+6)+'00';
  const norm=s=>String(s??'').trim().toUpperCase().replace(/\s+/g,' ');
  const messages=condition=>{if(!condition)throw Error('Estrutura incompatível. Use uma cópia do VOS 4.0 em .xlsm.');};
  const dateOf=t=>new Date(t).toISOString().slice(0,10);
  const firstLine=b=>19+b*9;
  const fields=['H','I',...W.cols,'AH','AI','AJ','AK','AL','AO'];
  function records(ship){
    const texts=R.texts(),manual=JSON.parse(localStorage.getItem('vos-valores-excel-v1')||'{}'),rows=[];
    const bases=JSON.parse(localStorage.getItem('vos-calculation-basis-v1')||'{}');
    for(const key of new Set([...Object.keys(texts),...Object.keys(manual),...Object.keys(bases).filter(k=>bases[k]?.mph?.change)])){
      const slot=A.decodeKey(key);
      if(!slot||slot.id!==ship.id)continue;
      const text=texts[key]||'',ctx={id:slot.id,gang:slot.gang,equipment:ship.equipment?.[slot.gang-1]||''};
      const row=E.snapshot(ctx,key,text,R.summarizeOccurrences(text),true);
      if(!row.hasData)continue;
      rows.push({...slot,key,text,row,time:A.stamp(slot),driver:window.gangHours.driverAt(slot),mph:E.mphData(key)||{}});
    }
    return rows.sort((a,b)=>a.time-b.time||a.gang-b.gang);
  }
  async function inspect(file){
    messages(/\.xlsm$/i.test(file.name));
    const zip=await W.archive(file);
    if([...zip.files.keys()].some(k=>k.startsWith('_xmlsignatures/')))throw Error('Esta pasta de trabalho tem assinatura digital. Selecione uma cópia sem assinatura.');
    const wb=await zip.xml('xl/workbook.xml',true),rels=await zip.xml('xl/_rels/workbook.xml.rels');
    const epoch=Date.parse(/^(1|true)$/i.test(W.nodes(wb.doc,'workbookPr')[0]?.getAttribute('date1904'))?'1904-01-01T00:00Z':'1899-12-30T00:00Z');
    const strings=zip.files.has('xl/sharedStrings.xml')?W.nodes(await zip.xml('xl/sharedStrings.xml'),'si').map(W.rich):[];
    const sheets=new Map(),paths=new Map(W.nodes(rels,'Relationship').map(n=>[n.getAttribute('Id'),n.getAttribute('Target')]));
    for(const sheet of W.nodes(wb.doc,'sheet')){
      const name=norm(sheet.getAttribute('name'));
      if(![...names,'OPERATIONAL BREAKDOWN'].includes(name))continue;
      const target=paths.get([...sheet.attributes].find(a=>a.localName==='id')?.value)||'';
      const path=target.startsWith('/')?target.slice(1):'xl/'+target;
      messages(/^xl\/worksheets\/[\w.-]+\.xml$/.test(path));
      const {doc,raw}=await zip.xml(path,true);
      const cells=new Map(),occupied=new Set(),formula=new Set();
      for(const c of doc.querySelectorAll('sheetData > row > c')){
        const ref=c.getAttribute('r');
        if(!ref||+ref.match(/\d+$/)?.[0]>159)continue;
        cells.set(ref,c.getAttribute('s'));
        for(const child of c.children){
          if(child.localName==='f')formula.add(ref);
          if(['f','v','is'].includes(child.localName))occupied.add(ref);
        }
      }
      const values=W.cells(doc,strings).result;
      sheets.set(name,{name,path,raw,values,cells,occupied,formula});
    }
    const main=sheets.get('OPERATIONAL BREAKDOWN'),gangs=names.map(n=>sheets.get(n));
    messages(main&&gangs[0]);
    const anchors=[],dates=[];
    for(const g of gangs.filter(Boolean)){
      const v=g.values;
      messages(norm(v.H14)==='CRANE'&&W.codes.every((code,i)=>norm(v[W.cols[i]+'14'])===code));
      g.shift=starts.find(n=>label(n)===norm(v.D19).replace('×','X').toLowerCase());
      g.busy=new Set();
      let first;
      for(let b=0;b<16;b++){
        const n=firstLine(b);
        for(let j=n;j<n+6;j++){
          if(fields.some(k=>g.occupied.has(k+j)))g.busy.add(b);
          if(first==null&&(+v['K'+j]>0||+v['L'+j]>0))first=b;
        }
      }
      g.used=g.busy.size>0||g.occupied.has('G7')||g.occupied.has('G8')||
        Array.from({length:16},(_,b)=>norm(v['G'+firstLine(b)])).includes('REQUESTED');
      if(g.used){
        messages(g.shift);anchors.push(g.shift);
        const t=W.timestamp(v.G7,epoch);
        if(t!=null&&first!=null)dates.push(W.firstDate(t,g.shift,first));
      }
    }
    // Base vazia (sem navio e sem lançamentos): o REQUESTED que vem marcado no
    // modelo e o D19 de exemplo não travam a escala. O 1º período é escolhido.
    const fresh=!norm(main.values.C4)&&gangs.every(g=>!g||!g.busy.size&&!g.occupied.has('G7')&&!g.occupied.has('G8'));
    if(fresh){for(const g of gangs)if(g)g.used=false;anchors.length=0;dates.length=0;}
    if(new Set(anchors).size>1)throw Error('Os ternos preenchidos começam em escalas diferentes. Confira D19 no Excel.');
    const shift=anchors[0],date=fresh?undefined:dates[0]||W.firstDate(W.timestamp(main.values.C14,epoch),shift);
    return {zip,wb,main,gangs,epoch,shift,date,fresh,ambiguous:new Set(dates).size>1};
  }
  function plan(book,ship,rows,date,shift,activate){
    const {main,gangs,epoch}=book;
    const start=A.stamp({date,shift,hour:0});
    if(!Number.isFinite(start)||!starts.includes(shift)||book.shift&&shift!==book.shift)throw Error('Confira a primeira escala do arquivo.');
    if(norm(main.values.C4)&&norm(main.values.C4)!==norm(ship.name))throw Error('O arquivo pertence a '+main.values.C4+'. Selecione o navio correspondente.');
    const changes=new Map(),notes=new Set(),preserved=[],log=[],settings=[];
    function put(sheet,ref,value,setting=false,display=value){
      if(value==null||value==='')return;
      const id=sheet.name+'!'+ref;
      if(sheet.formula.has(ref)||sheet.occupied.has(ref)&&!setting){
        preserved.push(id);
        const old=sheet.values[ref];
        if(!sheet.formula.has(ref)&&(typeof value==='number'?!(typeof old==='number'&&Math.abs(value-old)<1e-8):String(old)!==value))
          notes.add(id+' já preenchida com outro valor. Mantida.');
        return;
      }
      if(!sheet.cells.has(ref))throw Error('Célula ausente na base: '+id);
      if(typeof value==='number')messages(Number.isFinite(value));
      else if(value.length>32767||/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(value))throw Error('Texto inválido ou longo demais em '+id);
      if(!changes.has(sheet))changes.set(sheet,new Map());
      changes.get(sheet).set(ref,value);
      if(setting)settings.push(id+' → '+value);
      log.push(id+' · '+String(display).slice(0,100));
    }
    const pier=/^(?:JBS\s*)?0*([1-4])$/i.exec(ship.berth||'');
    put(main,'C4',ship.name.trim());put(main,'C8',pier?'JBS '+pier[1]:ship.berth);
    put(main,'C9',ship.side);
    for(const [i,k] of ['line','voyage','service'].entries())put(main,'C'+(5+i),ship.vos?.[k]);
    for(let n=12;n<=17;n++){
      const ref='C'+n,value=ship.vos?.[ref];
      if(value)put(main,ref,(Date.parse(value+'Z')-epoch)/day,false,value.replace('T',' '));
    }
    if(ship.loa)put(main,'C10',Number(String(ship.loa).replace(',','.'))||String(ship.loa));
    for(const [key,ref] of [['LOAD','F5'],['DISCH','F4'],['HCM','F6']])put(main,ref,ship.predicted?.[key]);
    let hours=0;
    for(let gang=1;gang<=5;gang++){
      const group=rows.filter(r=>r.gang===gang&&window.vosStatement.requested(r,true,ship));
      if(group.length!==rows.filter(r=>r.gang===gang).length)notes.add(gang+'º terno · lançamentos NOT REQUESTED ignorados.');
      const empty=window.vosStatement.slots(ship,gang).filter(t=>{
        const r=window.vosAssistant.period(ship.id,gang,t);
        return window.vosStatement.requested(r,false,ship)&&!group.some(x=>x.time>=t&&x.time<t+6*hour);
      });
      if(!group.length&&!empty.length&&gang!==1)continue;
      const g=gangs[gang-1];messages(g);
      const blocks=new Set(),enabled=[];
      for(const t of empty){
        const b=(t-start)/(6*hour),ref='G'+firstLine(b);
        if(Number.isInteger(b)&&b>=0&&b<16&&activate&&!g.busy.has(b)&&!g.formula.has(ref)&&['','NOT REQUESTED'].includes(norm(g.values[ref]))){
          put(g,ref,'REQUESTED',true);blocks.add(b);
        }
      }
      for(const r of group){
        const diff=(r.time-start)/hour,b=Math.floor(diff/6);
        const tag=gang+'º terno · '+A.dateLabel(r.time)+' · '+A.label(r.time);
        if(b<0||b>=16){notes.add(tag+' fora dos 16 períodos. Ignorado.');continue;}
        const n=firstLine(b),req='G'+n;
        if(norm(g.values[req])!=='REQUESTED'){
          if(!activate||g.busy.has(b)||g.formula.has(req)||!['','NOT REQUESTED'].includes(norm(g.values[req]))){
            notes.add(g.name+' · '+(b+1)+'º período não requisitado. Ignorado.');continue;
          }
        }
        if(!blocks.has(b)&&norm(g.values[req])!=='REQUESTED')put(g,req,'REQUESTED',true);
        const j=n+diff%6,v=r.row;
        if(r.row.invalid.length)notes.add(tag+' · Valores inválidos ignorados: '+v.invalid.join(', '));
        if(!v.equipment||!r.driver)notes.add(tag+' · Confira guindaste e operador.');
        if(g.occupied.has('H'+j)&&v.equipment&&norm(g.values['H'+j]).replace(/ /g,'')!==v.equipment){
          notes.add(tag+' · Guindaste diferente no Excel. Linha inteira preservada.');continue;
        }
        blocks.add(b);enabled.push(r);hours++;
        put(g,'H'+j,v.equipment);put(g,'I'+j,r.driver);
        for(const [i,code] of W.codes.entries()){
          const value=v.values[code]??(v.minutes[code]!=null?v.minutes[code]/1440:null);
          put(g,W.cols[i]+j,value,false,v.minutes[code]!=null?E.format(v.minutes[code]):value);
        }
        put(g,'AO'+j,r.text);
        if(r.mph.change&&Number.isFinite(r.mph.changeMinute)){
          const swap=r.mph.change==='TROCA';
          const changed=['AH','AI','AJ','AK','AL'].some(c=>g.occupied.has(c+j));
          if(changed)notes.add(tag+' · Alteração de guindaste existente preservada.');
          else if(!v.equipment||swap&&(!r.mph.second||r.mph.second===v.equipment))notes.add(tag+' · Confira os guindastes. Alteração ignorada.');
          else{
            put(g,'AH'+j,r.mph.change);
            const time=(r.time/60000+r.mph.changeMinute)%1440;
            put(g,'AI'+j,time/1440,false,E.format(time));
            if(swap){
              put(g,'AJ'+j,r.mph.second);
              put(g,'AK'+j,r.mph.load2||null);put(g,'AL'+j,r.mph.disch2||null);
            }
          }
        }else if(r.mph.load2||r.mph.disch2){
          if(norm(g.values['AH'+j])==='TROCA'&&g.values['AJ'+j]&&(!r.mph.second||r.mph.second===g.values['AJ'+j])){
            put(g,'AK'+j,r.mph.load2||null);put(g,'AL'+j,r.mph.disch2||null);
          }else notes.add(tag+' · Confira TROCA e os movimentos do segundo guindaste no Excel.');
        }
      }
      if((enabled.length||blocks.size||gang===1)&&g.shift!==shift){
        if(g.used||g.formula.has('D19')||!activate||(!g.shift&&g.occupied.has('D19')))throw Error('A escala inicial de '+g.name+' não coincide. Confira a escala e a opção para preparar períodos vazios.');
        put(g,'D19',label(shift),true);
      }
      if(!enabled.length)continue;
      const excelTime=key=>group.find(r=>Number.isFinite(r.mph[key]))?.mph[key];
      const chosen=window.gangHours.times(group[0],{first:excelTime('first'),last:excelTime('last')});
      for(const [key,ref] of [['first','G7'],['last','G8']]){
        const t=chosen[key];
        if(Number.isFinite(t)&&t>=start&&t<=start+96*hour)
          put(g,ref,(t-epoch)/day,false,A.dateLabel(t)+' '+new Date(t).toISOString().slice(11,16));
        else if(Number.isFinite(t))notes.add(g.name+' · '+ref+' fora do período. Confira FIRST e LAST CNTR.');
      }
    }
    return {changes,notes:[...notes],preserved,log,settings,hours};
  }
  // Same addresses, types, REQUESTED and date mapping as the one-off export.
  // A blank destination produces the site's desired values, before merging.
  function projection(ship,date,shift,epoch){
    const sheet=name=>({name,values:{},cells:{has:()=>true},occupied:new Set(),formula:new Set(),busy:new Set()});
    const rows=records(ship),book={main:sheet('OPERATIONAL BREAKDOWN'),gangs:names.map(sheet),epoch};
    const result=plan(book,ship,rows,date,shift,true);
    const values={};
    for(const [tab,writes] of result.changes)for(const [ref,value] of writes)values[tab.name+'!'+ref]=value;
    const paused=new Set();
    const start=A.stamp({date,shift});
    for(let i=0;i<5;i++)for(const t of window.vosStatement.slots(ship,i+1)){
      const r=window.vosAssistant.period(ship.id,i+1,t),block=(t-start)/(6*hour);
      if(!Number.isInteger(block)||block<0||block>=16||window.vosStatement.requested(r,false,ship))continue;
      const prefix=names[i]+'!';
      values[prefix+'G'+firstLine(block)]='NOT REQUESTED';
      paused.add(prefix+block);
    }
    return {rows,values,paused,notes:result.notes};
  }
  function patch(sheet,writes){
    const pending=new Map(writes);
    const source=sheet.raw.replace(/<c\s+([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g,(original,attrs)=>{
      const ref=/(?:^|\s)r="([A-Z]+\d+)"/.exec(attrs)?.[1];
      if(!pending.has(ref))return original;
      const value=pending.get(ref);
      pending.delete(ref);
      const open='<c '+attrs.replace(/\s+t="[^"]*"/,'');
      if(value===null)return open+'/>';
      if(typeof value==='number')return open+'><v>'+value+'</v></c>';
      const safe=value.replace(/_x[0-9a-f]{4}_/gi,s=>'_x005F_'+s.slice(1)).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
      return open+' t="inlineStr"><is><t xml:space="preserve">'+safe+'</t></is></c>';
    });
    messages(!pending.size);
    return source;
  }
  async function build(book,preview){
    const parts=new Map();
    for(const [sheet,writes] of preview.changes)parts.set(sheet.path,patch(sheet,writes));
    const workbook=book.wb.raw.replace(/<calcPr\b([^>]*?)\/>/,(_,attrs)=>
      '<calcPr'+attrs.replace(/\s+(?:fullCalcOnLoad|forceFullCalc|calcMode)="[^"]*"/g,'')+' calcMode="auto" fullCalcOnLoad="1"/>');
    parts.set('xl/workbook.xml',workbook);
    return book.zip.rewrite(parts);
  }
  const dialog=el('dialog','','vx-dialog'),picker=el('input'),shipSelect=el('select'),date=el('input'),shift=el('select'),enable=el('input');
  const options=el('section'),preview=el('section'),status=el('p'),controls=el('footer');
  function field(title,node){const label=el('label',title);label.append(node);return label;}
  picker.type='file';picker.accept='.xlsm';date.type='date';enable.type='checkbox';
  for(const n of [7,13,19,1])shift.append(new Option(label(n),n));
  const activate=el('label');activate.append(enable,' Preparar períodos vazios (escala inicial e REQUESTED)');
  options.append(field('Data do 1º período no Excel',date),field('Escala do 1º período',shift),activate);
  const download=btn('Baixar cópia preenchida',save);
  const close=()=>dialog.close(),heading=el('div','','vx-heading'),title=el('h2','Gerar VOS'),exit=btn('×',close,'vx-close');
  title.id='vx-title';dialog.setAttribute('aria-labelledby',title.id);
  exit.title='Fechar (Esc)';exit.setAttribute('aria-label','Fechar');
  heading.append(title,exit);
  controls.append(btn('Voltar ao VOS',close),download);
  dialog.append(heading,el('p','Escolha a base ou um VOS em andamento. O arquivo fica neste navegador. Só os campos vazios recebem dados.'),field('Navio',shipSelect),field('Planilha VOS (.xlsm)',picker),options,status,preview,controls);
  const audit=el('details','','deck-precheck');
  // Caminho principal: a planilha guardada do navio. A cópia avulsa (escolher um
  // .xlsm só para esta exportação) fica recolhida.
  const linked=el('div','','vx-linked'),loose=el('details','','vx-loose');
  const openShip=fn=>{const vessel=ship();if(!vessel)return;close();window.resumeVosShip(vessel);fn(vessel.id);};
  loose.append(el('summary','Preencher outra planilha (cópia avulsa)'));
  shipSelect.parentElement.after(linked);
  picker.parentElement.before(audit);
  audit.after(loose);loose.append(picker.parentElement,options,status,preview);
  dialog.querySelector(':scope > p').textContent='Revise as pendências e grave na planilha VOS do navio.';
  let linkToken=0;
  async function showLink(){
    const s=ship(),token=++linkToken;
    linked.replaceChildren();linked.hidden=!s;if(!s)return;
    const info=window.indexedDB&&window.vosLink?.describe?await window.vosLink.describe(s.id).catch(()=>null):null;
    if(token!==linkToken||!dialog.isConnected)return;
    const text=el('div');
    if(info){
      text.append(el('strong',info.name),el('small',info.status));
      linked.append(text,btn(info.direct?'Salvar no Excel':'Baixar planilha atualizada',()=>openShip(id=>window.vosLink.save(id)),'vx-primary'),
        btn('Trocar planilha',()=>openShip(id=>window.vosLink.manage(id))));
      loose.open=false;
    }else{
      text.append(el('strong','Nenhuma planilha guardada para este navio'),el('small','Escolha a base vazia ou o VOS em andamento uma vez. Depois é só salvar.'));
      linked.append(text,btn('Escolher planilha do navio',()=>openShip(id=>window.vosLink.manage(id)),'vx-primary'));
    }
    download.hidden=!loose.open;
  }
  loose.addEventListener('toggle',()=>{download.hidden=!loose.open;});
  function precheck(origin){
    const s=ship();audit.hidden=!s;
    if(!s)return;
    const list=window.vosDeck.checklist(s,origin,close);
    audit.replaceChildren(el('summary','Revisão antes da exportação · '+list.dataset.total+' itens'),list);
  }
  document.body.append(dialog);
  let book,prepared,version=0;
  const clear=()=>{prepared=null;preview.replaceChildren();download.disabled=true;status.textContent='';};
  const ship=()=>A.fleet().find(s=>s.id===shipSelect.value);
  function update(reset=false){
    clear();if(!book)return;
    try{
      const vessel=ship();if(!vessel)throw Error('Selecione um navio.');
      const rows=records(vessel);
      if(!rows.length)throw Error('Não há horários registrados para este navio.');
      if(reset){
        const origin=vessel.vos?.start;
        // Base vazia: o 1º período é o primeiro período trabalhado por algum terno.
        const fresh=!book.shift&&!norm(book.main.values.C4);
        const initial=!fresh&&Number.isFinite(origin)?window.vosAssistant.period(vessel.id,1,origin):rows[0];
        shift.disabled=!!book.shift;shift.value=book.shift||initial.shift;
        date.value=book.date||(!book.shift||book.shift===initial.shift?initial.date:'');
        enable.checked=!book.shift;options.hidden=false;
      }
      const first=rows[0],initial=+shift.value;
      if(!date.value||first.time<A.stamp({date:date.value,shift:initial,hour:0})){
        const suggested=dateOf(first.time-initial*hour);
        const info='O primeiro registro é de '+A.dateLabel(first.time)+' às '+pad(new Date(first.time).getUTCHours())+'h. ';
        const hint=date.value?'Ele vem antes do início selecionado. ':'';
        const action=btn('Usar '+suggested.split('-').reverse().join('/')+' às '+pad(initial)+'h',()=>{
          version++;date.value=suggested;update();
        },'vx-suggest');
        status.append(info+hint+'Use a sugestão apenas se corresponder ao início do 1º período no Excel.',action);
        if(!date.value)return;
      }
      const p=plan(book,vessel,rows,date.value,+shift.value,enable.checked);
      precheck(A.stamp({date:date.value,shift:+shift.value,hour:0}));
      const intro=el('strong',p.hours+(p.hours===1?' horário':' horários')+' · '+p.log.length+' campos a gravar · '+p.preserved.length+' preservados');
      preview.append(intro);
      if(book.shift||norm(book.main.values.C4))preview.append(el('p','VOS em andamento. Confira a data do primeiro período antes de baixar.'));
      if(book.ambiguous)preview.append(el('p','As datas dos ternos divergem. Confira a data inicial do arquivo.'));
      function detail(label,items,open=false){
        if(!items.length)return;
        const box=el('details');box.open=open;box.append(el('summary',label+' ('+items.length+')'));
        const body=el('div');for(const text of items)body.append(el('div',text));
        box.append(body);preview.append(box);
      }
      detail('Configurações dos períodos vazios',p.settings,true);
      detail('Conferir',p.notes,true);detail('Campos a preencher',p.log);detail('Células preservadas',p.preserved);
      prepared=p;download.disabled=!p.hours||!p.log.length;
      if(download.disabled&&!status.hasChildNodes())status.textContent=p.hours?'Nenhum campo novo para preencher.':'Nenhum horário compatível. Confira o período e a ativação.';
    }catch(e){status.textContent=e.message;}
  }
  async function save(){
    if(!prepared||download.disabled)return;
    const token=++version,vessel=ship(),data=prepared;
    download.disabled=true;status.textContent='Preparando a cópia…';
    try{
      const blob=await build(book,data);
      if(token!==version)return;
      const link=el('a');link.href=URL.createObjectURL(blob);
      link.download='VOS - '+vessel.name.replace(/[\\/:*?"<>|]/g,'-')+' - preenchido.xlsm';
      document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(link.href),60000);
      status.textContent='Download solicitado. Abra a cópia no Excel para recalcular as fórmulas.';
    }catch(e){status.textContent='Não foi possível criar a cópia. '+e.message;}
    finally{if(token===version)download.disabled=false;}
  }
  picker.onchange=async()=>{
    const token=++version,file=picker.files[0];
    clear();book=null;options.hidden=true;if(!file)return;
    status.textContent='Conferindo a planilha…';
    try{
      const next=await inspect(file);
      if(token!==version)return;
      book=next;update(true);
    }catch(e){if(token===version)status.textContent=e.message;}
  };
  shipSelect.onchange=()=>{if(book)version++;precheck();showLink();update(true);};
  for(const control of [date,shift,enable])control.onchange=()=>{version++;update();};
  document.getElementById('nav-export').onclick=()=>{
    clear();picker.value='';options.hidden=true;shipSelect.replaceChildren();
    for(const s of A.fleet())shipSelect.append(new Option(s.name,s.id));
    const id=window.getGangPhraseContext()?.id;
    if(id&&A.fleet().some(s=>s.id===id))shipSelect.value=id;
    if(!ship())status.textContent='Cadastre um navio e preencha seus horários primeiro.';
    precheck();showLink();loose.open=false;download.hidden=true;audit.open=!!audit.querySelector('.deck-issue:not(.deck-vessel)');
    dialog.showModal();dialog.scrollTop=0;
  };
  dialog.onclose=()=>{version++;book=prepared=null;picker.value='';};
  window.vosExport={inspect,plan,build,records,projection};
})();
