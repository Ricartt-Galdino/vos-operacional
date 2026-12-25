(()=>{
  'use strict';
  const A=window.vosAnalysis,X=window.vosExport,S=window.vosSync,P=window.vosAssistant;
  const {el,btn}=P,$=s=>document.querySelector(s);
  const byId=id=>A.fleet().find(s=>s.id===id);
  const current=()=>P.ship()?.id;
  const clock=t=>new Date(t).toISOString().slice(11,16);
  const localTime=t=>new Date(t).toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
  const clean=s=>s.replace(/[\\/:*?"<>|]/g,'-');
  const mime='application/vnd.ms-excel.sheet.macroEnabled.12';
  const types=[{description:'Planilha VOS',accept:{[mime]:['.xlsm']}}];
  const revision=()=>crypto.randomUUID();
  const norm=v=>String(v||'').trim().toUpperCase().replace(/\s+/g,' ');
  const links=new Map(),errors=new Map();
  let dbPromise,busy=false,pendingChoice;
  // No handles or workbook bytes are sent to a server. Keep the latest pre-save
  // image separately so replacing the working copy can't invalidate it.
  function db(){
    if(!dbPromise)dbPromise=new Promise((resolve,reject)=>{
      const req=indexedDB.open('vos-local-workbooks',1);
      req.onupgradeneeded=()=>{for(const table of ['links','backups'])req.result.createObjectStore(table);};
      req.onsuccess=()=>resolve(req.result);
      req.onerror=()=>reject(req.error);
    });
    return dbPromise;
  }
  async function store(table,action){
    const database=await db();
    return new Promise((resolve,reject)=>{
      const tx=database.transaction(table,'readwrite');
      tx.onabort=()=>reject(tx.error||Error('Falha ao atualizar a planilha vinculada.'));
      const req=action(tx.objectStore(table));
      tx.oncomplete=()=>resolve(req.result);
    });
  }
  const read=id=>store('links',s=>s.get(id));
  async function remember(link){
    const next={...link,revision:revision()};
    await store('links',s=>s.put(next,link.id));
    links.set(link.id,next);errors.delete(link.id);paint();
    channel?.postMessage(link.id);
    return next;
  }
  async function restore(id){
    if(!id||!window.indexedDB)return;
    try{
      const record=await read(id);
      if(record)links.set(id,record);else links.delete(id);
      paint();
    }catch{errors.set(id,'Não foi possível abrir os vínculos locais.');paint();}
  }
  const channel=window.BroadcastChannel?new BroadcastChannel('vos-excel-links'):null;
  if(channel)channel.onmessage=e=>restore(e.data);
  function download(blob,name){
    const a=el('a');a.href=URL.createObjectURL(blob);a.download=name;
    document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000);
  }
  function n4Info(id){
    let last=0;
    const events=JSON.parse(localStorage.getItem('vos-n4-moves-v1')||'{}');
    for(const [k,list] of Object.entries(events))if(A.decodeKey(k)?.id===id)
      for(const event of list)if(event.t>last)last=event.t;
    return last;
  }
  function status(ship,link){
    if(errors.has(ship.id))return errors.get(ship.id);
    if(!link)return 'Planilha VOS';
    if(!link.signature)return link.handle?'Arquivo vinculado · ainda não salvo':'Guardada neste navegador · ainda não gerada';
    const pending=S.snapshot(ship,link).signature!==link.signature;
    if(pending)return 'Alterações pendentes';
    const n=Object.keys(link.kept).length;
    if(n)return n+' divergência(s) preservada(s)';
    if(link.warnings)return 'Conferir horários ignorados';
    return (link.handle?'Excel salvo às ':'Cópia gerada às ')+localTime(link.saved);
  }
  // Resumo do botão em Lançamentos: planilha em uso e se falta salvar.
  function brief(ship,link){
    if(errors.has(ship.id))return ['conferir',true];
    const n=S.pending(S.snapshot(ship,link),link);
    if(n)return [n+(n===1?' alteração':' alterações')+' para salvar',true];
    if(!link.signature)return ['sem alterações',false];
    const kept=Object.keys(link.kept).length;
    if(kept)return [kept+(kept===1?' diferença mantida':' diferenças mantidas'),true];
    if(link.warnings)return ['conferir horários',true];
    return [(link.handle?'salvo ':'cópia gerada ')+localTime(link.saved),false];
  }
  const manageButton=btn('Planilha VOS',()=>manage(current()),'xl-link');
  const saveButton=btn('Salvar no Excel',()=>save(current()),'xl-write');
  const turnoverButton=btn('Passar turno',()=>turnover(current()),'xl-turnover');
  const n4=$('.deck-update');
  // Na faixa do navio, que fica presa no topo: a planilha em uso está sempre à vista.
  const slot=el('div','','xl-slot');slot.append(manageButton);$('.book-nav #terno-selector').after(slot);
  n4.after(saveButton,turnoverButton);
  manageButton.setAttribute('aria-haspopup','dialog');
  saveButton.setAttribute('aria-keyshortcuts','Control+s');
  function paint(){
    const ship=P.ship();
    if(!ship)return;
    const link=links.get(ship.id);
    let pending=false;
    try{
      const time=n4Info(ship.id);
      n4.textContent='Atualizar N4'+(time?' · '+clock(time):'');
      n4.title=time?'Último movimento importado · '+A.dateLabel(time)+' '+clock(time):'Selecione ou arraste o MoveEvent';
      if(busy)manageButton.textContent='Processando…';
      else if(!link)manageButton.textContent=errors.get(ship.id)||'Sem planilha';
      else{
        const [text,wait]=brief(ship,link);pending=wait;
        manageButton.replaceChildren(el('span',link.name,'xl-name'),el('span',' · '+text));
      }
    }catch{manageButton.textContent='Conferir dados locais';pending=!!link;}
    manageButton.classList.toggle('linked',!!link);
    manageButton.title=link?link.name+' · '+manageButton.lastChild.textContent.replace(/^ · /,'')+' · Gerenciar planilha':'Usar a base ou continuar o VOS do colega';
    manageButton.classList.toggle('pending',pending);
    saveButton.hidden=!link;saveButton.disabled=busy;
    saveButton.textContent=link?.handle?'Salvar no Excel':'Baixar cópia';
    saveButton.title='Ctrl+S';manageButton.disabled=turnoverButton.disabled=busy;
  }
  let timer;
  const schedule=()=>{clearTimeout(timer);timer=setTimeout(paint,260);};
  for(const event of ['vos-progress-updated','vos-rates-updated','vos-records-synced','vos-fleet-updated','vos-equipment-updated','storage'])window.addEventListener(event,schedule);
  window.addEventListener('vos-context',()=>{schedule();if(!links.has(current()))restore(current());});
  window.addEventListener('vos-view',e=>{if(e.detail==='phrases')restore(current());});
  window.addEventListener('vos-ship-removed',async e=>{
    const id=e.detail.id;
    if(!window.indexedDB||JSON.parse(localStorage.getItem('vos-auto-ships-v1')||'{}').archive?.some(s=>s.id===id))return;
    try{await store('links',s=>s.delete(id));await store('backups',s=>s.delete(id));links.delete(id);}catch{}
  });
  const box=el('dialog','','xl-work'),body=el('div','','xl-body'),footer=el('div','','xl-actions');
  const title=el('h2'),sub=el('small'),head=el('div','','xl-head'),caption=el('div'),msg=el('div','','xl-msg');
  const close=btn('×',()=>box.close());
  close.setAttribute('aria-label','Fechar');msg.setAttribute('role','status');
  title.id='xl-work-title';box.setAttribute('aria-labelledby',title.id);
  caption.append(title,sub);head.append(caption,close);box.append(head,body,msg,footer);document.body.append(box);
  let page=0;
  function show(ship,text){
    page++;title.textContent=text;sub.textContent=[ship.name,ship.vos?.voyage].filter(Boolean).join(' · ');
    body.replaceChildren();footer.replaceChildren();msg.textContent='';
    if(!box.open)box.showModal();body.scrollTop=0;
    return page;
  }
  box.addEventListener('close',()=>{if(box.open)return;page++;pendingChoice?.(null);pendingChoice=null;body.replaceChildren();footer.replaceChildren();});
  const primary=(text,fn)=>btn(text,fn,'xl-primary');
  function warn(message){if(box.open)msg.textContent=message;else P.notify(message);}
  function problem(e){
    if(e.name==='QuotaExceededError')return 'Sem espaço para a cópia de segurança. Libere espaço antes de salvar.';
    if(['NotAllowedError','SecurityError'].includes(e.name))return 'O navegador não liberou o acesso. Confira a permissão ou use Gerar VOS para baixar uma cópia.';
    if(e.name==='NotFoundError')return 'Arquivo não encontrado. Vincule novamente a planilha deste navio.';
    if(['NoModificationAllowedError','NotReadableError','InvalidStateError','AbortError'].includes(e.name))
      return 'Não foi possível gravar. Feche a planilha no Excel e tente novamente. Seus lançamentos continuam no site.';
    return e.message||'Não foi possível salvar neste navegador.';
  }
  function pickFile(accept){
    return new Promise(resolve=>{
      const f=el('input');f.type='file';f.accept=accept;
      f.onchange=()=>resolve(f.files[0]);f.oncancel=()=>resolve(null);f.click();
    });
  }
  async function choose(allowXlsx=false,manual=false){
    if(!manual&&window.showOpenFilePicker){
      const [handle]=await showOpenFilePicker({types:allowXlsx?[...types,{description:'Importar dados',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]:types});
      return {file:await handle.getFile(),handle};
    }
    return {file:await pickFile(allowXlsx?'.xlsx,.xlsm':'.xlsm')};
  }
  async function continueShip(){
    try{
      if(!window.showOpenFilePicker)return window.vosImport.pick();
      const {file,handle}=await choose(true);
      if(file)await window.vosImport.openFile(file,handle);
    }catch(e){
      if(e.name!=='AbortError'){
        const again=btn('Importar sem vínculo direto',()=>{box.close();window.vosImport.pick();});
        show({name:'VOS 4.0'},'Continuar pelo Excel');warn(problem(e));footer.append(again);
      }
    }
  }
  const ready=link=>link.handle?'Ctrl+S salva em '+link.name:'Ctrl+S baixa uma cópia atualizada ('+link.name+')';
  // Depois da importação a planilha fica guardada sozinha. Só pergunta quando o navio
  // já usa outra. Devolve {text, undo} para o aviso da importação.
  async function offer(ship,file,handle,starts){
    if(!window.indexedDB)return null;
    if(starts.some(s=>s.date!==starts[0].date||s.shift!==starts[0].shift))
      return {text:'Planilha não guardada: os ternos começam em escalas diferentes. Confira em Planilha VOS do navio.'};
    if(busy)return {text:'Planilha não guardada: outra gravação está em andamento.'};
    const start=starts[0];
    try{
      const previous=await read(ship.id);
      if(previous){
        const entry=await sameEntry(previous.handle,handle);
        const copy=!handle&&!previous.handle&&previous.origin===file.name;
        if(entry&&previous.date===start.date&&previous.shift===start.shift)return {text:ready(previous)};
        if(!entry&&!copy&&!await replace(ship,previous,file))return {text:'Planilha mantida. '+ready(previous)};
      }
      const link=await keep(ship,file,handle,start,previous);
      return {text:ready(link),undo:()=>undo(link,previous)};
    }catch(e){
      return {text:'Planilha não guardada: '+(['NotReadableError','NotFoundError'].includes(e.name)?'o arquivo mudou durante a leitura. Importe a versão atual.':problem(e))};
    }
  }
  // O navegador pode não responder à comparação. Sem resposta, vale perguntar ao usuário.
  function sameEntry(a,b){
    if(!a||!b)return false;
    return Promise.race([a.isSameEntry(b),new Promise(done=>setTimeout(done,2000,false))]).catch(()=>false);
  }
  async function keep(ship,file,handle,start,previous){
    busy=true;paint();
    try{
      if(file.size>40*1024*1024)throw Error('O arquivo excede o limite de 40 MB.');
      const source=new File([await file.arrayBuffer()],file.name,{type:mime});
      const book=await X.inspect(source),vessel=byId(ship.id);
      if(!vessel)throw Error('O navio não está mais na operação.');
      const link=S.begin(vessel,book,start.date,start.shift),model=S.snapshot(vessel,link);
      if(model.notes.some(n=>n.includes('fora dos 16')))throw Error('Há horários fora dos 16 períodos. Confira a data inicial.');
      link.localKeys=Object.keys(model.values);
      if(handle&&!await matchesFile(handle,source))throw Error('O arquivo mudou durante a leitura. Importe a versão atual.');
      if((await read(ship.id))?.revision!==previous?.revision)throw Error('O vínculo mudou em outra aba.');
      return await remember({...link,origin:file.name,name:handle?.name||clean('VOS - '+vessel.name+' - preenchido.xlsm'),handle:handle||null,source:handle?null:source});
    }finally{busy=false;paint();}
  }
  // Volta ao vínculo anterior, sem mexer nos horários importados.
  async function undo(link,previous){
    try{
      if(busy||(await read(link.id))?.revision!==link.revision)return 'A planilha já foi salva ou trocada. Use o botão da planilha em Lançamentos.';
      if(previous)await remember(previous);
      else{await store('links',s=>s.delete(link.id));links.delete(link.id);errors.delete(link.id);channel?.postMessage(link.id);paint();}
      return previous?'Voltou para '+previous.name+'.':'Planilha não guardada. Os horários importados continuam no site.';
    }catch(e){return problem(e);}
  }
  function replace(ship,previous,file){
    show(ship,'Trocar a planilha deste navio?');
    const day=l=>'1º período em '+l.date.split('-').reverse().join('/')+' às '+String(l.shift).padStart(2,'0')+'h';
    for(const [label,name,note] of [['Em uso agora',previous.name,status(ship,previous)+' · '+day(previous)],['Importada agora',file.name,'Passa a receber o Ctrl+S']]){
      const info=el('div','','xl-file');info.append(el('small',label),el('strong',name),el('small',note));body.append(info);
    }
    body.append(el('p','Os horários do site não mudam com a troca.'));
    return new Promise(resolve=>{
      const done=value=>{pendingChoice=null;box.close();resolve(value);};
      footer.append(btn('Manter a atual',()=>done(false)),primary('Trocar',()=>done(true)));
      pendingChoice=()=>resolve(false);
    });
  }
  // Base VOS 4.0 embutida (vos-base.js), carregada só quando uma nova operação começa.
  let baseLoading;
  function embeddedBase(){
    if(window.vosBaseXlsm)return Promise.resolve(window.vosBaseXlsm);
    return baseLoading||=new Promise((resolve,reject)=>{
      const script=document.createElement('script');script.src='vos-base.js';
      script.onload=()=>window.vosBaseXlsm?resolve(window.vosBaseXlsm):reject(Error('Base VOS indisponível.'));
      script.onerror=()=>{baseLoading=null;script.remove();reject(Error('Não foi possível carregar a base VOS embutida.'));};
      document.head.append(script);
    });
  }
  async function startNew(ship){
    const token=show(ship,'Nova operação');
    body.append(el('p','Preparando a planilha VOS 4.0 para '+ship.name+'…'));
    try{
      const base=await embeddedBase();
      if(token!==page||!box.open)return;
      const bytes=Uint8Array.from(atob(base.data),c=>c.charCodeAt(0));
      await setup(ship,new File([bytes],base.name,{type:mime}),null,true);
    }catch(e){
      if(token!==page||!box.open)return;
      warn(problem(e));footer.append(btn('Escolher a base no computador',()=>attach(ship,true)));
    }
  }
  async function attach(ship,base,manual=false){
    try{
      const {file,handle}=await choose(false,manual||base);
      if(file)await setup(ship,file,handle,base);
    }catch(e){if(e.name!=='AbortError')warn(problem(e));}
  }
  async function setup(ship,file,handle,base){
    const token=show(ship,base?'Nova operação':'Vincular planilha');
    const previous=links.get(ship.id)?.revision;
    body.append(el('p','Conferindo '+file.name+'…'));
    // Materialize a snapshot. A File from getFile() stops being readable after a save.
    if(file.size>40*1024*1024)throw Error('O arquivo excede o limite de 40 MB.');
    const source=new File([await file.arrayBuffer()],file.name,{type:mime});
    const book=await X.inspect(source);
    if(token!==page||!box.open)return;
    body.replaceChildren(el('strong',file.name));
    const used=book.gangs.some(g=>g?.busy.size);
    if(!used&&!book.main.values.C4){
      base=true;title.textContent='Nova operação';
    }
    S.validate(ship,book);
    if(base&&used){
      body.append(el('p','Esta planilha já contém lançamentos. Para continuar o trabalho do turno anterior, abra o arquivo em andamento.'));
      footer.append(btn('Escolher VOS em andamento',()=>attach(ship,false)));return;
    }
    const rows=X.records(ship);
    if(used){
      const read=btn('Importar horários do Excel',()=>{box.close();window.vosImport.openFile(source,handle,ship.id);});
      body.append(el('p','Há lançamentos neste VOS. Importe os horários que faltam no site antes de continuar.'),read);
      if(!rows.length)return;
    }
    // Nova operação: o 1º período (FIRST SHIFT) é o primeiro período em que algum
    // terno trabalhou. Ternos que começaram depois entram no período deles,
    // alinhados com os outros (ex.: 3º terno das 07x13 fica no SECOND SHIFT).
    const origin=ship.vos?.start;
    const active=rows.filter(r=>window.vosStatement.requested(r,true,ship));
    const initial=(base&&(active[0]||rows[0])?active[0]||rows[0]:Number.isFinite(origin)?P.period(ship.id,1,origin):rows[0]||window.getVosSchedule());
    const date=el('input'),shift=el('select'),pair=el('div','','xl-fields');
    date.type='date';date.value=book.date||initial.date;
    for(const n of [7,13,19,1])shift.append(new Option([n,(n+6)%24].map(v=>String(v).padStart(2,'0')+':00').join(' – '),n));
    shift.value=book.shift||initial.shift;shift.disabled=!!book.shift;
    pair.append(P.label('Data do 1º período',date),P.label('Escala inicial',shift));
    body.append(pair);
    const fit=el('div','','xl-fit');fit.setAttribute('role','status');fit.hidden=true;body.append(fit);
    const direct=base?!!window.showSaveFilePicker:!!handle;
    body.append(el('p',direct?(base?'A planilha VOS 4.0 sai preenchida com este navio. Clique em Salvar planilha e escolha onde guardar.':'Ctrl+S atualiza este arquivo. Feche a planilha no Excel antes de salvar.'):
      'Modo cópia. O VOS guarda o arquivo neste navegador e gera um novo download a cada atualização.'));
    if(book.ambiguous)body.append(el('b','As datas dos ternos divergem. Confira o primeiro período.'));
    if(links.has(ship.id))body.append(el('p','Este vínculo substituirá '+links.get(ship.id).name+'. Os lançamentos no site serão mantidos.'));
    const linkButton=primary(base&&direct?'Salvar planilha…':base?'Gerar planilha':'Vincular planilha',()=>connect(direct));
    // Confere antes de salvar se os 16 períodos (4 dias) cobrem as horas lançadas.
    function checkFit(){
      linkButton.disabled=false;fit.hidden=true;fit.replaceChildren();msg.textContent='';
      const from=A.stamp({date:date.value,shift:+shift.value,hour:0}),span=16*6*3600000;
      if(!active.length||!Number.isFinite(from))return;
      const out=active.filter(r=>r.time<from||r.time>=from+span);
      if(!out.length)return;
      linkButton.disabled=true;fit.hidden=false;
      const first=active[0],last=active.at(-1),begin=A.stamp({...first,hour:0});
      const at=r=>r.gang+'º terno · '+A.dateLabel(r.time)+' · '+A.label(r.time);
      if(last.time<begin+span){
        const label=A.dateLabel(begin)+' · '+String(first.shift).padStart(2,'0')+'–'+String((first.shift+6)%24).padStart(2,'0');
        fit.append(el('strong','Os lançamentos começam antes ou terminam depois dessa data.'),
          el('span','Primeira hora: '+at(first)+'. Última hora: '+at(last)+'.'));
        if(!shift.disabled||+shift.value===first.shift)fit.append(btn('Usar '+label,()=>{date.value=first.date;shift.value=first.shift;checkFit();}));
      }else fit.append(el('strong','Os lançamentos não cabem em uma planilha só, que tem 16 períodos (4 dias).'),
        el('span','Primeira hora: '+at(first)+'. Última hora: '+at(last)+'. Confira se alguma foi lançada na data errada e apague a que não for desta operação.'));
    }
    date.oninput=shift.onchange=checkFit;
    footer.append(btn('Voltar',()=>manage(ship.id)));
    if(direct)footer.append(btn('Só baixar cópias',()=>connect(false)));
    footer.append(linkButton);checkFit();
    async function connect(useHandle){
      if(busy)return;
      busy=true;paint();msg.textContent='';
      try{
        const vessel=byId(ship.id),link=S.begin(vessel,book,date.value,Number(shift.value));
        if(current()!==vessel.id)throw Error('O navio selecionado mudou. Abra a planilha novamente.');
        const model=S.snapshot(vessel,link);
        if(model.notes.some(n=>n.includes('fora dos 16')))throw Error('Há horários fora desses 16 períodos. Confira a data inicial.');
        let dest=useHandle?handle:null;
        link.localKeys=Object.keys(model.values);
        if(base&&useHandle){
          const diff=S.merge(vessel,book,link,model);
          if(diff.conflicts.length)throw Error('Há valores preenchidos na base. Selecione uma base vazia ou use o modo cópia para conferir.');
          dest=await showSaveFilePicker({suggestedName:clean('VOS - '+vessel.name+(vessel.vos?.voyage?' - '+vessel.vos.voyage:'')+'.xlsm'),types});
          if(!/\.xlsm$/i.test(dest.name)||(await dest.getFile()).size)throw Error('Escolha um novo arquivo .xlsm vazio. A base não deve ser substituída.');
          const input=new Uint8Array(await source.arrayBuffer());
          const {output,next}=await S.build({input,book,diff,model},link,{});
          if(token!==page||!box.open)return;
          await S.write(dest,new Uint8Array(),output,()=>{
            if(token!==page||!box.open||current()!==link.id||S.snapshot(byId(link.id),link).signature!==model.signature)
              throw Error('A operação mudou. Confira os lançamentos e tente novamente.');
          });
          Object.assign(link,next,{saved:Date.now(),warnings:diff.notes.length});
        }
        if(token!==page||!box.open)return;
        const name=dest?.name||clean('VOS - '+vessel.name+' - preenchido.xlsm');
        if(dest&&!base&&!await matchesFile(dest,source))throw Error('O arquivo mudou durante a leitura. Abra a versão atual.');
        if((await read(ship.id))?.revision!==previous)throw Error('O vínculo mudou. Abra a planilha novamente.');
        await remember({...link,origin:file.name,name,handle:dest,source:dest?null:source});
        // Mantém os 16 períodos do site iguais aos da planilha nova.
        const begin=A.stamp({date:link.date,shift:link.shift,hour:0}),fresh=byId(vessel.id);
        if(base&&fresh&&Number.isFinite(begin)&&fresh.vos?.start!==begin)window.updateVosShip(fresh.id,{vos:{...fresh.vos,start:begin}});
        if(link.saved&&!link.warnings)window.vosLaunch.written(model.rows);
        box.close();P.notify(vessel.name+' · '+(dest?'Excel vinculado. Use Ctrl+S para salvar.':'Planilha vinculada em modo cópia.'));
      }catch(e){if(e.name!=='AbortError')warn(problem(e));}
      finally{busy=false;paint();}
    }
  }
  async function matchesFile(handle,file){
    const bytes=new Uint8Array(await file.arrayBuffer()),actual=new Uint8Array(await (await handle.getFile()).arrayBuffer());
    return bytes.length===actual.length&&bytes.every((b,i)=>b===actual[i]);
  }
  function manage(id){
    const ship=byId(id);if(!ship||busy)return;
    const token=show(ship,'Planilha VOS do navio');
    const link=links.get(id);
    if(link){
      const info=el('div','','xl-file');
      info.append(el('strong',link.name),el('small',status(ship,link)),
        el('small','1º período · '+link.date.split('-').reverse().join('/')+' às '+String(link.shift).padStart(2,'0')+'h'));
      body.append(info);
      if(link.handle)body.append(el('p','Mantenha a planilha fechada ao salvar. A versão anterior fica neste navegador.'));
      footer.append(primary(link.handle?'Salvar no Excel':'Baixar cópia',()=>{box.close();save(id);}));
      const unlink=btn('Desvincular',()=>{
        unlink.textContent='Confirmar desvínculo';
        unlink.onclick=async()=>{
          try{
            await store('links',s=>s.delete(id));links.delete(id);errors.delete(id);channel?.postMessage(id);paint();manage(id);
          }catch(e){warn(problem(e));}
        };
      });
      footer.prepend(unlink);
    }
    const choices=el('div','','xl-choices');
    for(const [name,desc,base] of [['Nova operação','Gera a planilha VOS 4.0 deste navio. Você só escolhe onde salvar.',true],['VOS em andamento','Continuar uma planilha já preenchida.',false]]){
      const b=btn('',()=>base?startNew(ship):attach(ship,false));
      b.append(el('strong',name),el('small',desc));choices.append(b);
    }
    const options=el('details');
    options.append(el('summary','Trocar planilha'),choices);
    body.append(link?options:choices);
    if(window.showOpenFilePicker)choices.append(btn('Usar arquivo sem gravação direta',()=>attach(ship,false,true)));
    if(!window.indexedDB)warn('O armazenamento local está desativado. Use Gerar VOS.');
    else store('backups',s=>s.get(id)).then(b=>{
      if(b&&page===token)body.append(btn('Baixar backup de '+new Date(b.time).toLocaleString('pt-BR'),()=>download(b.file,'Backup - '+b.name)));
    }).catch(e=>warn(problem(e)));
  }


  function resolveConflicts(ship,list){
    show(ship,'Conferir alterações');
    body.append(el('p','Escolha o valor que ficará na planilha. Os registros do site não serão apagados. Para manter outro guindaste ou escala, corrija o lançamento antes de salvar.'));
    const choices={},accept=primary('Confirmar e salvar',()=>finish(choices));
    accept.disabled=true;
    for(const c of list){
      const row=el('section','','xl-difference');
      row.append(el('strong',c.field),el('small',c.reason+' · '+c.id));
      for(const [name,label] of [['excel','Manter Excel'],['site','Usar site']]){
        const radio=el('input'),option=el('label'),text=el('div');
        radio.type='radio';radio.name=c.id;radio.disabled=c.required&&name==='excel';
        radio.onchange=()=>{choices[c.id]=name;accept.disabled=list.some(x=>!choices[x.id]);};
        text.append(el('b',label),el('span',c[name]));option.append(radio,text);row.append(option);
      }
      body.append(row);
    }
    footer.append(btn('Cancelar',()=>finish(null)),accept);
    function finish(result){
      const done=pendingChoice;pendingChoice=null;box.close();done(result);
    }
    return new Promise(resolve=>{pendingChoice=resolve;});
  }
  async function persist(ship,link){
    const id=ship.id,handle=link.handle;
    if(handle&&await handle.requestPermission({mode:'readwrite'})!=='granted')
      throw Error('Autorize a gravação para atualizar o Excel ou use Gerar VOS.');
    const run=async lock=>{
      if(!lock)throw Error('Outra aba está salvando. Aguarde e tente novamente.');
      const ensureLink=async()=>{
        if((await read(id))?.revision!==link.revision){
          await restore(id);throw Error('O vínculo mudou em outra aba. Confira o arquivo antes de salvar.');
        }
      };
      await ensureLink();
      const state=await S.prepare(handle?await handle.getFile():link.source,ship,link);
      const {input,model,diff}=state;
      const guard=()=>{
        const fresh=byId(id);
        if(!fresh||current()!==id||model.signature!==S.snapshot(fresh,link).signature)
          throw Error('Os lançamentos mudaram. Salve novamente para incluir as alterações.');
      };
      guard();
      const choices=diff.conflicts.length?await resolveConflicts(ship,diff.conflicts):{};
      if(!choices)return;
      guard();
      const {output,next}=await S.build(state,link,choices);
      await ensureLink();guard();
      const changed=diff.changes.size>0;
      if(changed){
        const backup={time:Date.now(),name:link.name,file:new Blob([input],{type:mime})};
        await store('backups',s=>s.put(backup,id));
        if(handle)await S.write(handle,input,output,guard);
      }
      if(!handle){
        next.source=new File([output],link.name,{type:mime});
        download(next.source,link.name);
      }
      next.saved=Date.now();
      next.warnings=diff.notes.length;
      try{await remember(next);}
      catch{throw Error('A planilha foi gerada, mas o histórico local falhou. Confira a cópia antes de continuar.');}
      const differences=Object.keys(next.kept).length;
      if(handle&&!differences&&!next.warnings)window.vosLaunch.written(model.rows);
      const label=handle?(changed?'Excel salvo e verificado':'Excel conferido · sem alterações'):'Cópia gerada · confira o download';
      P.notify(ship.name+' · '+label+(differences?' · '+differences+' diferenças preservadas':'')+(next.warnings?' · confira horários ignorados':''));
      return true;
    };
    return navigator.locks?navigator.locks.request('vos-xlsm-'+id,{ifAvailable:true},run):run(true);
  }
  async function save(id,handoff=false){
    if(busy||!byId(id))return;
    if(!links.has(id))await restore(id);
    if(!links.has(id))return manage(id);
    if(busy)return;
    if($('.gang-hours > button:not([hidden])')||$('#hourly-save.save-failed')){
      return P.notify('Confira os horários ou dados ainda não salvos no site antes de gravar.');
    }
    const link=links.get(id),ship=byId(id);
    busy=true;paint();
    let saved;
    try{saved=await persist(ship,link);}
    catch(e){
      errors.set(id,'Excel pendente · conferir');
      show(ship,'Confira a gravação');
      body.append(el('strong',link.name),el('p',problem(e)));
      footer.append(btn('Gerenciar planilha',()=>manage(id)),btn('Exportar cópia',()=>{box.close();$('#nav-export').click();}),
        primary('Tentar novamente',()=>{box.close();save(id,handoff);}));
    }finally{busy=false;paint();}
    if(saved&&handoff)turnover(id);
    return saved;
  }
  document.addEventListener('keydown',event=>{
    if(!event.ctrlKey||event.key.toLowerCase()!=='s'||event.altKey||event.shiftKey||document.body.dataset.view!=='phrases'||!current())return;
    event.preventDefault();
    if(event.repeat||busy||$('dialog[open]'))return;
    if($('.phrase-panel.book-open'))return P.notify('Volte ao terno para salvar a planilha.');
    if(document.activeElement?.matches('input,select,textarea'))document.activeElement.blur();
    save(current());
  });
  function handoff(ship){
    const rows=X.records(ship),latest=rows.at(-1);
    const model=A.analyze(ship,latest||window.getVosSchedule(),false);
    const {places}=model.overview;
    const actual=rows.filter(r=>window.vosStatement.requested(r,true,ship));
    const hatch=window.vosRecords.hatchBalances(actual,A.initialHatches(ship.id),A.bayFor(ship.id));
    const open=hatch.bays.filter(b=>b.open).map(b=>'bay '+b.bay+' ('+b.open+')');
    const lastN4=n4Info(ship.id),lines=[];
    lines.push('Último movimento N4 · '+(lastN4?A.dateLabel(lastN4)+' '+clock(lastN4):'sem importação'));
    if(!actual.length)lines.push('Sem horários requisitados com lançamentos.');
    const total=k=>actual.reduce((n,r)=>n+(r.row.values[k]||0)+(r.mph[k==='LOAD'?'load2':'disch2']||0),0);
    lines.push('Acumulado do navio · '+total('LOAD')+' cargas · '+total('DISCH')+' descargas');
    const last=new Map();
    for(const r of actual)last.set(r.gang,r);
    for(const gang of [...last.keys()].sort()){
      const r=last.get(gang),eq=r.mph.second||r.row.equipment;
      const bay=places[eq]?.bay;
      const evt=model.records.filter(x=>x.gang===gang).flatMap(x=>x.n4).filter(e=>e.eq===eq&&e.bay).sort((a,b)=>b.t-a.t)[0];
      const place=bay?'Bay '+bay:evt?'Última bay N4 '+A.bayFor(ship.id)(evt.bay)+' às '+clock(evt.t):'Bay a conferir';
      lines.push(P.name(r)+' · '+(eq||'Sem equipamento')+' · '+(r.driver||'Sem operador')+' · '+place);
    }
    lines.push('Tampas abertas · '+(open.join(' · ')||'nenhuma registrada')+(hatch.unknown||hatch.shortages.length?' · conferir histórico':''));
    const gaps=P.movementGaps(model.records,ship.id);
    const audit=window.vosDeck.audit(ship,links.has(ship.id)?A.stamp(links.get(ship.id)):undefined);
    const issues=audit.issues.filter(([, ,item])=>item?.rule!=='open-end');
    for(const item of audit.completion)if(item[1].includes('CNTR'))issues.push(item);
    // Only flag empty hours between launches. The next planner's hours can be blank.
    for(const gang of last.keys()){
      const work=actual.filter(r=>r.gang===gang),hours=new Set(work.map(r=>r.time));
      for(const [i,r] of work.entries()){
        const before=work[i-1];
        if(!before||r.date!==before.date||r.shift!==before.shift)continue;
        for(let h=before.hour+1;h<r.hour;h++){
          const slot={id:ship.id,date:r.date,shift:r.shift,gang,hour:h};
          slot.time=A.stamp(slot);
          if(!hours.has(slot.time)&&!issues.some(([s])=>s.gang===gang&&s.time===slot.time))
            issues.push([slot,'Hora sem lançamento entre dois registros.']);
        }
      }
    }
    for(const g of gaps)issues.push([g.r,'Conferir intervalo N4 · '+clock(g.a)+' – '+clock(g.b)]);
    return {lines,issues};
  }
  function turnover(id){
    const ship=byId(id);
    if(!ship||busy)return;
    const link=links.get(id);
    show(ship,'Passagem de turno');
    const state=link?status(ship,link):'Sem planilha vinculada';
    const bar=el('div','','xl-file');
    bar.append(el('strong',state),el('small',link?.name||'Salve uma cópia para o próximo turno.'));
    const {lines,issues}=handoff(ship),summary=el('div','','xl-lines');
    for(const line of lines)summary.append(el('div',line));
    body.append(bar,summary,el('strong',issues.length?'Conferir · '+issues.length:'Sem alertas nos lançamentos'));
    const text=[ship.name+(ship.vos?.voyage?' · '+ship.vos.voyage:''),state,...lines];
    for(const [r,problem,item] of issues){
      const label=P.name(r)+' · '+problem;
      text.push(label);
      body.append(btn(label+' →',()=>{box.close();window.vosRecords.open(ship,r,item?.field,item?.code);},'xl-alert'));
    }
    const copy=btn('Copiar resumo',async()=>{
      try{await navigator.clipboard.writeText(text.join('\n'));msg.textContent='Resumo copiado.';}
      catch{const input=el('textarea');input.value=text.join('\n');body.append(input);input.focus();input.select();msg.textContent='Use Ctrl+C para copiar o resumo.';}
    });
    footer.append(copy,primary(link?(link.handle?'Salvar e conferir':'Baixar cópia'):'Escolher planilha',()=>{box.close();save(id,true);}));
  }
  async function describe(id){
    const ship=byId(id);if(!ship||!window.indexedDB)return null;
    if(!links.has(id))await restore(id);
    const link=links.get(id);
    return link?{name:link.name,status:status(ship,link),direct:!!link.handle}:null;
  }
  window.vosLink={manage,save,continueShip,offer,handoff,describe};
  restore(current());paint();
})();
