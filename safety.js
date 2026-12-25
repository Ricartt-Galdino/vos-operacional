// VOS · Segurança dos dados
// Captura erros, avisa quando o navegador não consegue salvar, guarda cópias
// automáticas no IndexedDB e oferece backup/restauração em um só lugar.
// Carregado antes dos demais scripts para registrar falhas desde o início.
(()=>{
  'use strict';
  const LOG_KEY='vos-error-log-v1',BACKUP_KEY='vos-safety-last-backup-v1';
  // Chaves fora das cópias: registro de erros, controle de backup e cache da Praticagem.
  const SKIP=new Set([LOG_KEY,BACKUP_KEY,'vos-jbs-v1']);
  const DB_NAME='vos-safety',STORE='snapshots',KEEP_RECENT=10,KEEP_DAYS=7;
  const QUOTA=5*1024*1024;
  const store=(()=>{try{return window.localStorage;}catch{return null;}})();
  const rawSet=Storage.prototype.setItem;
  const listeners=new Set();
  // Em testes automatizados (jsdom) não há IndexedDB e timers longos prenderiam o processo.
  const automated=/jsdom/i.test(navigator.userAgent||'')||!window.indexedDB;
  const emit=()=>listeners.forEach(fn=>{try{fn();}catch{}});

  // ---------- Registro de problemas ----------
  function readLog(){
    try{const log=JSON.parse(store.getItem(LOG_KEY));return Array.isArray(log)?log:[];}catch{return [];}
  }
  function writeLog(log){
    try{rawSet.call(store,LOG_KEY,JSON.stringify(log.slice(-30)));}catch{}
  }
    function record(kind,message,detail=''){
    message=String(message||'Erro desconhecido').slice(0,300);
    const log=readLog(),last=log.at(-1),now=Date.now();
    if(last&&last.message===message&&now-last.time<5000){last.count=(last.count||1)+1;last.time=now;}
    else log.push({time:now,kind,message,detail:String(detail||'').slice(0,1500),view:document?.body?.dataset.view||''});
    writeLog(log);
    emit();
    return log.at(-1);
  }
  const ignored=msg=>/ResizeObserver loop|Script error\.?$/i.test(msg||'');
  window.addEventListener('error',event=>{
    const target=event.target;
    if(target&&target!==window&&(target.src||target.href)){
      const name=(target.src||target.href).split('/').pop();
      record('arquivo','Arquivo não carregou: '+name,'Confira se o arquivo existe na pasta do VOS.');
      showToast('Um arquivo do VOS não carregou ('+name+'). Algumas telas podem não funcionar.',{level:'error'});
      return;
    }
    if(ignored(event.message))return;
    const where=event.filename?event.filename.split('/').pop()+':'+event.lineno+':'+event.colno:'';
    record('erro',event.message,[where,event.error?.stack].filter(Boolean).join('\n'));
    reportProblem();
  },true);
  window.addEventListener('unhandledrejection',event=>{
    const reason=event.reason;
    const message=reason?.message||String(reason);
    if(ignored(message)||reason?.name==='AbortError')return;
    record('erro',message,reason?.stack||'');
    reportProblem();
  });
  function reportProblem(){
    showToast('Algo não funcionou como esperado. Os dados já salvos continuam no navegador.',{
      level:'error',
      actions:[['Ver detalhes',()=>open('problems')],['Recarregar',()=>location.reload()]]
    });
  }

  // ---------- Gravação no navegador ----------
  let lastSave=0,saveFailed=false,pending=null,pendingSince=0;
  const isQuota=error=>error&&(error.name==='QuotaExceededError'||error.code===22||error.code===1014||/quota/i.test(error.message||''));
  if(store){
    Storage.prototype.setItem=function(key,value){
      try{
        rawSet.call(this,key,value);
      }catch(error){
        if(this===store){
          saveFailed=true;
          const full=isQuota(error);
          record('armazenamento',full?'Armazenamento do navegador cheio':'Falha ao salvar no navegador: '+error.message,'Chave: '+key);
          showToast(full?'O navegador ficou sem espaço e a última alteração não foi salva. Baixe um backup e remova históricos antigos em Dados e backup.':'Não foi possível salvar a última alteração neste navegador.',{
            level:'error',sticky:true,actions:[['Abrir Dados e backup',()=>open('storage')]]
          });
          updateIndicator();
        }
        throw error;
      }
      if(this===store&&String(key).startsWith('vos-')&&!SKIP.has(key)){
        lastSave=Date.now();saveFailed=false;updateIndicator();
        scheduleSnapshot();
      }
    };
  }

  // ---------- Coleta e verificação dos dados ----------
  function collect(){
    const data={};
    if(!store)return data;
    for(let i=0;i<store.length;i++){
      const key=store.key(i);
      if(key&&key.startsWith('vos-')&&!SKIP.has(key))data[key]=store.getItem(key);
    }
    return data;
  }
  function hash(text){
    let h=2166136261;
    for(let i=0;i<text.length;i++){h^=text.charCodeAt(i);h=Math.imul(h,16777619);}
    return (h>>>0).toString(36)+':'+text.length;
  }
  const signature=data=>hash(JSON.stringify(Object.keys(data).sort().map(k=>[k,data[k]])));
  const sizeOf=data=>Object.entries(data).reduce((n,[k,v])=>n+(k.length+v.length)*2,0);
  function shipNames(data){
    try{
      const fleet=JSON.parse(data['vos-auto-ships-v1']);
      return (fleet?.ships||[]).slice(0,fleet.count||3).map(s=>String(s.name||'').trim()).filter(Boolean);
    }catch{return [];}
  }
  function usage(){
    let total=0;
    if(store)for(let i=0;i<store.length;i++){const k=store.key(i);total+=(k.length+(store.getItem(k)||'').length)*2;}
    return total;
  }
  function damagedKeys(){
    const broken=[];
    for(const [key,value] of Object.entries(collect())){
      const t=value.trim();
      if(!/^[[{]/.test(t))continue;
      try{JSON.parse(t);}catch{broken.push(key);}
    }
    return broken;
  }

  // ---------- Cópias automáticas (IndexedDB) ----------
  let dbPromise=null;
  function db(){
    if(!window.indexedDB)return Promise.reject(Error('IndexedDB indisponível'));
    if(!dbPromise)dbPromise=new Promise((resolve,reject)=>{
      const request=indexedDB.open(DB_NAME,1);
      request.onupgradeneeded=()=>request.result.createObjectStore(STORE,{keyPath:'time'});
      request.onsuccess=()=>resolve(request.result);
      request.onerror=()=>reject(request.error);
      request.onblocked=()=>reject(Error('Banco de cópias bloqueado por outra aba'));
    }).catch(error=>{dbPromise=null;throw error;});
    return dbPromise;
  }
  function tx(mode,work){
    return db().then(database=>new Promise((resolve,reject)=>{
      const t=database.transaction(STORE,mode),s=t.objectStore(STORE);
      let result;
      Promise.resolve(work(s,value=>{result=value;})).catch(reject);
      t.oncomplete=()=>resolve(result);
      t.onerror=t.onabort=()=>reject(t.error||Error('Falha no banco de cópias'));
    }));
  }
  function listSnapshots(){
    return tx('readonly',(s,done)=>{
      const request=s.getAll();
      request.onsuccess=()=>done(request.result.sort((a,b)=>b.time-a.time));
    });
  }
  function getSnapshot(time){
    return tx('readonly',(s,done)=>{const r=s.get(time);r.onsuccess=()=>done(r.result);});
  }
  function prune(list){
    const keep=new Set(list.slice(0,KEEP_RECENT).map(s=>s.time));
    const days=new Set(),limit=Date.now()-KEEP_DAYS*864e5;
    for(const s of list){
      const day=new Date(s.time).toDateString();
      if(s.time>=limit&&!days.has(day)){days.add(day);keep.add(s.time);}
    }
    return list.filter(s=>!keep.has(s.time)).map(s=>s.time);
  }
  let lastSignature=null,writing=Promise.resolve();
  // Coleta de forma síncrona: o estado registrado é exatamente o do momento da chamada.
  function checkpoint(reason='Cópia automática'){
    const data=collect();
    if(!Object.keys(data).length)return Promise.resolve(null);
    const sig=signature(data);
    if(sig===lastSignature)return Promise.resolve(null);
    lastSignature=sig;
    const entry={time:Date.now(),reason,sig,size:sizeOf(data),ships:shipNames(data),data};
    writing=writing.catch(()=>{}).then(async()=>{
      const list=await listSnapshots();
      if(list[0]?.sig===sig)return null;
      if(list.some(s=>s.time===entry.time))entry.time++;
      const remove=prune([entry,...list]);
      await tx('readwrite',s=>{s.put(entry);remove.forEach(time=>s.delete(time));});
      emit();
      return entry;
    }).catch(error=>{
      lastSignature=null;
      record('cópia',"Não foi possível criar a cópia automática: "+error.message);
      return null;
    });
    return writing;
  }
  let timer=null;
  function scheduleSnapshot(){
    if(automated)return;
    const now=Date.now();
    if(!pendingSince)pendingSince=now;
    clearTimeout(timer);
    // Espera 2 min sem alterações, mas nunca mais de 10 min com edição contínua.
    const wait=Math.max(0,Math.min(120000,pendingSince+600000-now));
    timer=setTimeout(()=>{pendingSince=0;checkpoint('Cópia automática');},wait);
    pending=true;
  }
  document.addEventListener('visibilitychange',()=>{
    if(document.hidden&&pending){pending=null;pendingSince=0;clearTimeout(timer);checkpoint('Ao sair da página');}
  });

  // ---------- Restauração e backup ----------
  function replaceAll(data){
    const previous=collect();
    try{
      Object.keys(previous).forEach(key=>store.removeItem(key));
      Object.entries(data).forEach(([key,value])=>rawSet.call(store,key,value));
    }catch(error){
      Object.keys(data).forEach(key=>store.removeItem(key));
      Object.entries(previous).forEach(([key,value])=>{try{rawSet.call(store,key,value);}catch{}});
      throw error;
    }
  }
  async function restore(data,reason){
    lastSignature=null;
    await checkpoint(reason);
    // Sem cópia automática (IndexedDB indisponível), baixa o estado atual antes de substituir.
    if(lastSignature===null&&Object.keys(collect()).length)download(collect(),'VOS-antes-de-restaurar-'+stamp()+'.json');
    replaceAll(data);
    sessionStorage.setItem('vos-safety-restored',String(Date.now()));
    location.reload();
  }
  function validBackup(backup){
    return backup&&backup.format==='vos-backup-v1'&&backup.data&&typeof backup.data==='object'&&!Array.isArray(backup.data)&&
      Object.entries(backup.data).every(([key,value])=>key.startsWith('vos-')&&typeof value==='string');
  }
  function stamp(t=Date.now()){
    const d=new Date(t),p=n=>String(n).padStart(2,'0');
    return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate())+'_'+p(d.getHours())+'h'+p(d.getMinutes());
  }
  function download(data,name){
    const blob=new Blob([JSON.stringify({format:'vos-backup-v1',created:new Date().toISOString(),ships:shipNames(data),data},null,1)],{type:'application/json'});
    const url=URL.createObjectURL(blob),link=document.createElement('a');
    link.href=url;link.download=name;document.body.append(link);link.click();link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),2000);
  }
  function backupNow(){
    const data=collect();
    const ships=shipNames(data);
    download(data,'VOS-backup-'+(ships[0]?ships[0].replace(/[^\w-]+/g,'_')+'-':'')+stamp()+'.json');
    try{rawSet.call(store,BACKUP_KEY,String(Date.now()));}catch{}
    emit();
  }

  // ---------- Relatório para suporte ----------
  function report(){
    const log=readLog();
    const lines=[
      'VOS 2.0 · relatório de diagnóstico',
      'Data: '+new Date().toLocaleString('pt-BR'),
      'Endereço: '+location.protocol+'//'+location.host+location.pathname,
      'Navegador: '+navigator.userAgent,
      'Tela atual: '+(document?.body?.dataset.view||'-'),
      'Armazenamento usado: '+kb(usage())+' de ~'+kb(QUOTA),
      'Dados danificados: '+(damagedKeys().join(', ')||'nenhum'),
      '',
      'Problemas registrados ('+log.length+'):'
    ];
    for(const item of log.slice().reverse()){
      lines.push('- '+new Date(item.time).toLocaleString('pt-BR')+' ['+item.kind+(item.view?' · '+item.view:'')+']'+(item.count>1?' ×'+item.count:'')+' '+item.message);
      if(item.detail)lines.push('  '+item.detail.split('\n').slice(0,4).join('\n  '));
    }
    return lines.join('\n');
  }

  // ---------- Interface ----------
  const kb=n=>n>=1048576?(n/1048576).toFixed(1).replace('.',',')+' MB':Math.max(1,Math.round(n/1024))+' KB';
  const when=t=>{
    const d=new Date(t),today=new Date();
    const time=d.toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
    if(d.toDateString()===today.toDateString())return 'hoje às '+time;
    const y=new Date(today);y.setDate(y.getDate()-1);
    if(d.toDateString()===y.toDateString())return 'ontem às '+time;
    return d.toLocaleDateString('pt-BR',{day:'2-digit',month:'2-digit'})+' às '+time;
  };
  function el(tag,text,cls){const e=document.createElement(tag);if(text!=null)e.textContent=text;if(cls)e.className=cls;return e;}
  function button(text,onclick,cls){const b=el('button',text,cls);b.type='button';b.onclick=onclick;return b;}

  // Toast
  let toastHost=null;
  function showToast(message,{level='info',actions=[],sticky=false}={}){
    if(!document?.body)return;
    if(!toastHost){
      toastHost=el('div',null,'safety-toasts');
      toastHost.setAttribute('role','region');toastHost.setAttribute('aria-label','Avisos');
      document.body.append(toastHost);
    }
    const existing=[...toastHost.children].find(t=>t.dataset.message===message);
    if(existing){
      const n=Number(existing.dataset.count||1)+1;existing.dataset.count=n;
      existing.querySelector('.safety-toast-count').textContent='×'+n;
      return;
    }
    while(toastHost.children.length>=3)toastHost.firstElementChild.remove();
    const toast=el('div',null,'safety-toast safety-'+level);
    toast.dataset.message=message;
    toast.setAttribute('role',level==='error'?'alert':'status');
    const text=el('p',message);text.append(el('span','','safety-toast-count'));
    const row=el('div',null,'safety-toast-actions');
    for(const [label,fn] of actions)row.append(button(label,()=>{toast.remove();fn();}));
    const close=button('×',()=>toast.remove(),'safety-toast-close');close.setAttribute('aria-label','Fechar aviso');
    toast.append(text,row,close);
    toastHost.append(toast);
    if(!sticky)setTimeout(()=>toast.remove(),level==='error'?14000:5000);
  }

  // Indicador de gravação no topo
  let indicator=null;
  function updateIndicator(){
    if(!indicator)return;
    indicator.classList.toggle('failed',saveFailed);
    const label=indicator.querySelector('span');
    if(saveFailed){label.textContent='Falha ao salvar';indicator.title='A última alteração não foi salva. Clique para ver o que fazer.';}
    else if(lastSave){
      label.textContent='Salvo '+new Date(lastSave).toLocaleTimeString('pt-BR',{hour:'2-digit',minute:'2-digit'});
      indicator.title='Dados salvos neste navegador. Clique para backup e cópias automáticas.';
    }else{label.textContent='Dados e backup';indicator.title='Backup, cópias automáticas e problemas registrados.';}
    const old=backupAge();
    indicator.classList.toggle('needs-backup',!saveFailed&&old);
  }
  function backupAge(){
    if(!store||!shipNames({'vos-auto-ships-v1':store.getItem('vos-auto-ships-v1')}).length)return false;
    const last=Number(store?.getItem(BACKUP_KEY))||0;
    return Date.now()-last>12*36e5;
  }

  // Diálogo "Dados e backup"
  let dialog=null;
  function build(){
    dialog=el('dialog',null,'rates-dialog safety-dialog');
    dialog.setAttribute('aria-labelledby','safety-title');
    dialog.innerHTML='<form method="dialog"><div class="rates-header"><div><h2 id="safety-title">Dados e backup</h2><p class="safety-sub">Os registros do VOS ficam só neste navegador. Use esta tela para guardar uma cópia, voltar a uma versão anterior ou relatar um problema.</p></div><button class="rates-close" aria-label="Fechar">×</button></div><div class="rates-content safety-content"></div><footer class="rates-actions"><button>Fechar</button></footer></form>';
    document.body.append(dialog);
  }
  async function render(focus){
    const body=dialog.querySelector('.safety-content');
    body.replaceChildren();
    const data=collect(),used=usage(),pct=Math.min(100,Math.round(used/QUOTA*100));
    const broken=damagedKeys(),log=readLog();

    // 1. Situação
    const status=el('section',null,'safety-card safety-status');
    const ok=!saveFailed&&!broken.length;
    status.append(el('h3',ok?'Tudo certo com os dados':'Atenção aos dados'));
    const facts=el('ul',null,'safety-facts');
    const names=shipNames(data);
    facts.append(el('li',names.length?'Navios salvos: '+names.join(', '):'Nenhum navio salvo ainda'));
    const last=Number(store?.getItem(BACKUP_KEY))||0;
    facts.append(el('li',last?'Último backup baixado: '+when(last):'Nenhum backup baixado neste navegador'));
    if(saveFailed)facts.append(el('li','A última alteração não foi salva. Baixe um backup agora e libere espaço.','safety-bad'));
    if(broken.length)facts.append(el('li','Dados danificados: '+broken.join(', ')+'. Restaure uma cópia automática abaixo.','safety-bad'));
    status.append(facts);
    const meter=el('div',null,'safety-meter');
    const bar=el('div',null,'safety-meter-bar');bar.style.width=pct+'%';
    if(pct>=80)bar.classList.add('high');
    meter.append(bar);
    status.append(meter,el('small','Espaço usado: '+kb(used)+' de cerca de '+kb(QUOTA)+' ('+pct+'%)'));
    body.append(status);

    // 2. Backup manual
    const backup=el('section',null,'safety-card');
    backup.id='safety-storage';
    backup.append(el('h3','Backup em arquivo'));
    backup.append(el('p','Baixe um backup ao fim de cada turno ou antes de limpar o navegador. O arquivo .json leva todos os navios, horários, frases e configurações para outro PC.'));
    const row=el('div',null,'safety-row');
    const input=el('input');input.type='file';input.accept='.json,application/json';input.hidden=true;
    const message=el('p','','safety-message');message.setAttribute('role','status');
    row.append(button('Baixar backup agora',()=>{backupNow();message.textContent='Backup baixado. Guarde o arquivo em uma pasta segura.';render();},'primary'),
      button('Restaurar de arquivo…',()=>{input.value='';input.click();}),input);
    input.onchange=async()=>{
      const file=input.files[0];if(!file)return;
      try{
        if(file.size>20e6)throw Error('Arquivo grande demais para um backup do VOS.');
        let backupData;
        try{backupData=JSON.parse(await file.text());}catch{throw Error('O arquivo não é um backup válido (JSON ilegível).');}
        if(!validBackup(backupData))throw Error('Selecione um arquivo de backup exportado pelo VOS.');
        confirmRestore(message,backupData.data,'Restaurar o arquivo '+file.name+'?','Antes de restaurar arquivo');
      }catch(error){message.textContent=error.message;message.classList.add('safety-bad');}
    };
    backup.append(row,message);
    body.append(backup);

    // 3. Cópias automáticas
    const autos=el('section',null,'safety-card');
    autos.id='safety-snapshots';
    autos.append(el('h3','Cópias automáticas'));
    autos.append(el('p','O VOS guarda uma cópia alguns minutos após cada alteração e antes de importações e restaurações. Ficam as 10 mais recentes e uma por dia na última semana.'));
    const list=el('div',null,'safety-list');list.append(el('p','Carregando…','safety-muted'));
    autos.append(list);
    const autoMessage=el('p','','safety-message');autoMessage.setAttribute('role','status');
    autos.append(button('Criar cópia agora',async()=>{
      lastSignature=null;const made=await checkpoint('Cópia manual');
      autoMessage.textContent=made?'Cópia criada.':'Sem alterações desde a última cópia.';fill();
    }),autoMessage);
    body.append(autos);
    async function fill(){
      let snaps;
      try{snaps=await listSnapshots();}
      catch(error){list.replaceChildren(el('p','Cópias automáticas indisponíveis neste navegador ('+error.message+'). Use o backup em arquivo.','safety-bad'));return;}
      list.replaceChildren();
      if(!snaps.length){list.append(el('p','Nenhuma cópia ainda. A primeira será criada após a próxima alteração.','safety-muted'));return;}
      const current=signature(data);
      for(const snap of snaps){
        const item=el('div',null,'safety-item');
        const info=el('div');
        info.append(el('strong',when(snap.time)),el('span',[snap.reason,snap.ships?.join(', ')||'sem navios',kb(snap.size)].join(' · ')));
        item.append(info);
        if(snap.sig===current)item.append(el('em','Igual ao atual','safety-same'));
        else item.append(button('Restaurar',async()=>{
          const full=await getSnapshot(snap.time);
          if(!full)return;
          confirmRestore(autoMessage,full.data,'Voltar para a cópia de '+when(snap.time)+'?','Antes de restaurar cópia');
        }));
        list.append(item);
      }
    }
    fill();

    // 4. Problemas
    const problems=el('section',null,'safety-card');
    problems.id='safety-problems';
    problems.append(el('h3','Problemas registrados'+(log.length?' ('+log.length+')':'')));
    if(!log.length)problems.append(el('p','Nenhum problema registrado.','safety-muted'));
    else{
      problems.append(el('p','Se algo travar: 1) recarregue a página; 2) se o problema continuar, restaure a cópia automática anterior ao erro; 3) copie o relatório e envie para quem mantém o VOS.'));
      const ul=el('ul',null,'safety-log');
      for(const item of log.slice().reverse().slice(0,8)){
        const li=el('li');
        li.append(el('strong',when(item.time)+(item.count>1?' · ×'+item.count:'')),el('span',item.message));
        ul.append(li);
      }
      problems.append(ul);
    }
    const copyMsg=el('p','','safety-message');copyMsg.setAttribute('role','status');
    const actions=el('div',null,'safety-row');
    actions.append(button('Copiar relatório',async()=>{
      const text=report();
      try{await navigator.clipboard.writeText(text);copyMsg.textContent='Relatório copiado. Cole em uma mensagem para o suporte.';}
      catch{
        const area=el('textarea');area.value=text;area.readOnly=true;area.rows=8;area.className='safety-report';
        copyMsg.replaceChildren(el('span','Copie o texto abaixo:'),area);area.select();
      }
    }),button('Recarregar página',()=>location.reload()));
    if(log.length)actions.append(button('Limpar registro',()=>{writeLog([]);render('problems');}));
    problems.append(actions,copyMsg);
    body.append(problems);

    const target={storage:backup,snapshots:autos,problems}[focus];
    if(target)requestAnimationFrame(()=>target.scrollIntoView({block:'start'}));
  }
  function confirmRestore(where,data,question,reason){
    const names=shipNames(data);
    const box=el('div',null,'safety-confirm');
    box.append(el('strong',question),
      el('span','Contém: '+(names.length?names.join(', '):'nenhum navio')+' · '+kb(sizeOf(data))+'. Os dados atuais serão substituídos; uma cópia deles é guardada antes, então dá para desfazer.'));
    const row=el('div',null,'safety-row');
    row.append(button('Restaurar e recarregar',async()=>{
      try{await restore(data,reason);}
      catch(error){where.textContent='Não foi possível restaurar: '+error.message;where.classList.add('safety-bad');}
    },'danger'),button('Cancelar',()=>box.remove()));
    box.append(row);
    where.replaceChildren(box);where.classList.remove('safety-bad');
  }
  function open(focus){
    if(!dialog)build();
    if(!dialog.open)dialog.showModal();
    render(focus);
  }

  // Monta a interface quando o restante da página existir.
  function mount(){
    const header=document.querySelector('body>header');
    if(header&&!indicator){
      indicator=button('',()=>open(saveFailed?'storage':''),'save-indicator');
      const dot=el('i');dot.setAttribute('aria-hidden','true');indicator.append(dot,el('span'));
      const old=header.querySelector(':scope>small');
      if(old)old.replaceWith(indicator);else header.append(indicator);
      updateIndicator();
    }
    const settings=document.querySelector('.sidebar-nav-settings');
    if(settings&&!document.getElementById('nav-safety')){
      const nav=el('button',null,'nav-item');
      nav.id='nav-safety';nav.type='button';nav.setAttribute('aria-haspopup','dialog');
      nav.innerHTML='<svg class="nav-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/><path d="m9 12 2 2 4-4"/></svg><span class="nav-label">Dados e backup</span>';
      nav.onclick=()=>open();
      settings.append(nav);
    }
    listeners.add(updateIndicator);
    // Atualiza o lembrete de backup quando a pessoa volta para a aba.
    window.addEventListener('focus',updateIndicator);
    const broken=damagedKeys();
    if(broken.length){
      record('dados','Dados danificados encontrados: '+broken.join(', '));
      showToast('Alguns dados salvos estão danificados. Restaure uma cópia automática anterior.',{level:'error',sticky:true,actions:[['Abrir cópias',()=>open('snapshots')]]});
    }
    if(sessionStorage.getItem('vos-safety-restored')){
      sessionStorage.removeItem('vos-safety-restored');
      showToast('Dados restaurados. Se precisar desfazer, a versão anterior está em Dados e backup → Cópias automáticas.',{level:'ok',sticky:false,actions:[['Ver cópias',()=>open('snapshots')]]});
    }
    // Primeira cópia da sessão: registra o estado em que o VOS foi aberto.
    if(!automated)setTimeout(()=>checkpoint('Ao abrir o VOS'),1500);
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',mount);else setTimeout(mount,0);

  window.vosSafety={checkpoint,record,showToast,open,report,collect,listSnapshots,backupNow,damagedKeys};
})();
