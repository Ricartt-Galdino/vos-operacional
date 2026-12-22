(() => {
  'use strict';
  const $=id=>document.getElementById('lr-'+id);
  const el=(tag,text='',cls='')=>{
    const n=document.createElement(tag);n.textContent=text;n.className=cls;return n;
  };
  const btn=(caption,action)=>{
    const n=el('button',caption);n.type='button';n.onclick=action;return n;
  };
  const excel=window.vosExcel;
  const timeCodes=['HCT','HLT',...excel.copyFields.stops];
  const known=new Set([...timeCodes,'GBM']);
  const books=new Map(),messages=[];
  const norm=v=>v.normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().toUpperCase();
  const number=n=>n.toLocaleString('pt-BR',{maximumFractionDigits:1});
  const minutes=v=>v?Number(v.split(':')[0])*60+Number(v.split(':')[1]):0;
  const codeLabel=c=>c==='LIVRE'?'Sem sigla':c==='LINHA'?'Dados da linha':c+' · '+(Object.hasOwn(excel.descriptions,c)?excel.descriptions[c]:'Sigla desconhecida');
  let db,ready,busy=false,sessionOnly=false,tab='patterns',page=0,rows=[],filtered=[],patterns=[];
  const store='books';
  // Independent database. Never restore these hours into an active ship.
  function transaction(mode,op){
    return new Promise((resolve,reject)=>{
      const tx=db.transaction(store,mode),request=op(tx.objectStore(store));
      tx.oncomplete=()=>resolve(request.result);
      tx.onabort=()=>reject(tx.error||new Error('Não foi possível salvar.'));
    });
  }
  async function init(){
    try{
      db=await new Promise((resolve,reject)=>{
        const req=indexedDB.open('vos-aprendizado-v1',1);
        req.onupgradeneeded=()=>req.result.createObjectStore(store,{keyPath:'id'});
        req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);
      });
      for(const b of await transaction('readonly',s=>s.getAll()))books.set(b.id,b);
    }catch{sessionOnly=true;}
    rebuild();
  }
  async function prepare(file){
    const book=await window.vosWorkbook.read(file);
    const data={ship:book.ship.name,groups:book.groups};
    const content=JSON.stringify(data);
    let id;
    if(window.crypto?.subtle&&window.TextEncoder){
      const digest=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(content));
      id=Array.from(new Uint8Array(digest),n=>n.toString(16).padStart(2,'0')).join('');
    }else{
      // Browsers without Web Crypto can still compare the extracted records.
      for(const b of books.values())if(JSON.stringify({ship:b.ship,groups:b.groups})===content)return null;
      id='local-'+Date.now()+'-'+books.size;
    }
    if(books.has(id))return null;
    return {...data,id,name:file.name,warnings:book.warnings};
  }
  async function add(files){
    if(busy||!files.length)return;
    busy=true;$('add').disabled=true;
    await (ready??=init());
    messages.length=0;
    let accepted=0,duplicates=0,failed=0;
    for(const [i,file] of files.entries()){
      $('status').textContent='Lendo '+(i+1)+' de '+files.length+' · '+file.name;
      try{
        const b=await prepare(file);
        if(!b){duplicates++;messages.push(file.name+' · Já importado.');continue;}
        if(db&&!sessionOnly){
          try{await transaction('readwrite',s=>s.put(b));}
          catch{b.temporary=true;}
        }
        books.set(b.id,b);accepted++;
      }catch(e){failed++;messages.push(file.name+' · '+e.message);}
    }
    busy=false;$('add').disabled=false;
    $('status').textContent=[accepted+' '+(accepted===1?'arquivo importado':'arquivos importados'),
      duplicates?duplicates+(duplicates===1?' repetido':' repetidos'):'',failed?failed+' com erro':''].filter(Boolean).join(' · ');
    if(messages.length)$('library').open=true;
    reset();rebuild();
  }
  function library(){
    const root=$('list');root.replaceChildren();
    $('library').hidden=!books.size&&!messages.length;
    $('library').querySelector('summary').textContent='Arquivos no histórico ('+books.size+')'+(messages.length?' · Ver avisos':'');
    $('location').textContent=sessionOnly?'Armazenamento indisponível. Os dados ficam só nesta sessão.':
      [...books.values()].some(b=>b.temporary)?'Sem espaço para salvar alguns arquivos. Confira a lista.':
      'Registros salvos neste navegador · Nenhum arquivo enviado · Operação atual preservada';
    for(const text of messages)root.append(el('p',text,'lr-alert'));
    for(const b of books.values()){
      const line=el('div','','lr-file'),info=el('div');
      info.append(el('strong',b.name),el('p',[b.ship||'Sem nome',b.groups.length+' terno(s)',b.groups.reduce((n,g)=>n+g.rows.length,0)+' registros',b.temporary?'Somente nesta sessão':''].filter(Boolean).join(' · ')));
      if(b.warnings.length)info.append(el('p',b.warnings.join(' · '),'lr-alert'));
      const actions=el('div','','lr-actions');
      const remove=btn('Remover',()=>{
        actions.replaceChildren(el('span','Retirar do histórico?'),btn('Cancelar',library),btn('Sim, remover',async()=>{
          if(busy)return;
          try{if(db&&!sessionOnly&&!b.temporary)await transaction('readwrite',s=>s.delete(b.id));}
          catch{$('status').textContent='Não foi possível remover o arquivo.';return;}
          books.delete(b.id);messages.length=0;$('status').textContent='Removido do histórico.';rebuild();
        }));
      });
      actions.append(remove);line.append(info,actions);root.append(line);
    }
  }
  function makeRow(b,g,r){
    const v=r.values,t=window.vosRecords.summarizeOccurrences(r.text);
    const codes=new Set(),issues=[...r.issues],samples=[];
    const offset=g.shift+r.block*6+r.hour;
    const time=g.shift&&g.date?Date.parse(g.date+'T00:00:00Z')+offset*3600000:NaN;
    const when=Number.isFinite(time)?window.vosAnalysis.dateLabel(time)+' · '+window.vosAnalysis.label(time):'Linha '+r.n;
    const lines=r.text.split('\n').map(s=>s.trim()).filter(Boolean);
    const phrases=[];
    for(const line of lines){
      const code=/^([A-Z0-9]{1,20})\s*:\s*.+/i.exec(line)?.[1].toUpperCase()||'LIVRE';
      phrases.push({code,line});
      codes.add(code);
      if(!known.has(code))issues.push(code==='LIVRE'?'Texto sem sigla reconhecida':'Sigla não prevista · '+code);
    }
    const heavy=[...r.text.matchAll(/^\s*HLT:\s*(?:Descarga excesso de|Carregamento de)\s+(\d+)/gim)].reduce((n,m)=>n+Number(m[1]),0);
    const counts={HCT:t.opened+t.closed,HLT:heavy,WCH:t.removed,GBM:t.gbm};
    for(const [code,field] of [['HCT','HCM'],['HLT','HLL'],['GBM','GBM']]){
      if(+v[field])codes.add(code);
      if((+v[field]||0)!==counts[code])issues.push(field+' diferente da quantidade reconhecida');
    }
    const crane=r.equipment.slice(0,3);
    const changed=r.after||r.issues.some(s=>s.includes('troca dentro da hora'));
    let sum=0;
    for(const code of timeCodes){
      const min=minutes(v[code]),occ=t.codes[code]||0;
      if(!min&&!occ)continue;
      codes.add(code);sum+=min;
      if(!occ)issues.push(code+' sem frase reconhecida');
      if(!min)issues.push(code+' sem tempo');
      const qty=counts[code]??occ;
      let variant='',rate=code;
      if(code==='CMO'){
        if(t.casaria===occ&&occ){variant='Com casaria';rate='CMO_STS_CASARIA';}
        else if(t.casaria){variant='Misto';rate='';}
        else{variant='Sem casaria';rate='CMO_'+crane;}
      }
      if(code==='HCT')rate='HCT_'+crane;
      const comparable=qty>0&&min>0&&min<=60&&!changed&&!r.invalid&&
        (code!=='HCT'||(+v.HCM===qty&&!window.vosRecords.summarizeOccurrences(lines.filter(s=>/^HCT\s*:/i.test(s)).join('\n')).unknown))&&
        (code!=='HLT'||+v.HLL===qty)&&
        (code!=='WCH'||lines.filter(s=>/^WCH\s*:/i.test(s)).every(s=>window.vosRecords.summarizeOccurrences(s).removed>0))&&
        (code!=='CMO'||(variant!=='Misto'&&(!t.casaria||crane==='STS')&&lines.filter(s=>/^CMO\s*:/i.test(s)).every(s=>/\bbay\s*\d+\s+(?:para|p\/)\s+(?:a\s+)?(?:bay\s*)?\d+/i.test(s))))&&
        (!['HCT','CMO'].includes(code)||!!crane);
      if(min&&occ&&!comparable&&!changed)issues.push(code+' sem referência segura para comparar o tempo');
      samples.push({code,variant,rate,qty,min,unit:comparable?min/qty:null});
    }
    if(sum>60){issues.push('Tempos acima de 60 min');for(const sample of samples)sample.unit=null;}
    return {...r,ship:b.ship,source:b.id,file:b.name,when,time,crane,codes,phrases,issues:[...new Set(issues)],samples,
      search:norm([b.ship,b.name,r.text,r.equipment].join(' '))};
  }
  function options(id,all,pairs){
    const select=$(id),current=select.value;
    select.replaceChildren(new Option(all,''));
    for(const [v,label] of pairs)select.add(new Option(label,v));
    select.value=pairs.some(([v])=>v===current)?current:'';
  }
  function rebuild(){
    library();
    rows=[...books.values()].flatMap(b=>b.groups.flatMap(g=>g.rows.map(r=>makeRow(b,g,r))));
    rows.sort((a,b)=>(b.time||0)-(a.time||0)||a.gang-b.gang);
    $('empty').hidden=!!rows.length;$('results').hidden=!rows.length;
    options('source','Todos os arquivos',[...books.values()].map(b=>[b.id,b.name]));
    const equipment=[...new Set(rows.map(r=>r.equipment||'?'))].sort();
    options('crane','Todos',[...['STS','MHC'].filter(c=>equipment.some(eq=>eq.startsWith(c))).map(c=>[c,c+' · todos']),...equipment.map(c=>[c,c==='?'?'Sem identificação':c])]);
    options('code','Todas as siglas',[...new Set(rows.flatMap(r=>[...r.codes]))].sort().map(c=>[c,codeLabel(c)]));
    filter();
  }
  function aggregate(list,code){
    const rates=excel.configuredRates(),groups=new Map();
    for(const r of list)for(const s of r.samples){
      if(code&&s.code!==code)continue;
      const key=[s.code,r.crane,s.variant].join('/');
      if(!groups.has(key))groups.set(key,{code:s.code,crane:r.crane,variant:s.variant,rate:rates[s.rate],mins:0,records:[],samples:[]});
      const group=groups.get(key);
      group.records.push(r);group.mins+=s.min;
      if(s.unit!=null)group.samples.push(s.unit);
    }
    for(const g of groups.values()){
      const a=g.samples.sort((a,b)=>a-b),mid=Math.floor(a.length/2);
      g.median=a.length?(a[mid]+a[Math.floor((a.length-1)/2)])/2:null;
      g.label=g.code+' · '+excel.descriptions[g.code];
      g.unit=({HCT:'tampa',WCH:'remoção',HLT:'excesso',CMO:'translado'})[g.code]||'ocorrência';
    }
    return [...groups.values()].sort((a,b)=>b.records.length-a.records.length||a.code.localeCompare(b.code));
  }
  function filter(){
    const code=$('code').value,crane=$('crane').value,source=$('source').value,search=norm($('search').value);
    const unique=new Map(),conflicts=new Set();
    let repeated=0;
    for(const r of rows){
      if(source&&r.source!==source)continue;
      const key=r.ship&&Number.isFinite(r.time)?JSON.stringify([norm(r.ship),r.gang,r.time]):r.source+'/'+r.gang+'/'+r.n;
      if(unique.has(key)){
        const prev=unique.get(key);
        if(JSON.stringify([prev.values,prev.text,prev.equipment,prev.after,prev.issues])===JSON.stringify([r.values,r.text,r.equipment,r.after,r.issues]))repeated++;
        else conflicts.add(key);
      }else unique.set(key,r);
    }
    const overlap=[];
    if(repeated)overlap.push('Registros repetidos ignorados: '+repeated+'.');
    if(conflicts.size)overlap.push('Horários com versões diferentes excluídos dos totais: '+conflicts.size+'. Selecione um arquivo para consultar cada versão.');
    $('overlap').hidden=!overlap.length;$('overlap').textContent=overlap.join(' ');
    filtered=[];
    for(const [key,r] of unique){
      if(conflicts.has(key)||code&&!r.codes.has(code)||crane&&r.crane!==crane&&(r.equipment||'?')!==crane||!r.search.includes(search))continue;
      filtered.push(r);
    }
    patterns=aggregate(filtered,code);page=0;
    const sum=field=>filtered.reduce((n,r)=>n+(+r.values[field]||0),0);
    const cards=[['Horas de terno',filtered.length],['Carga + descarga',sum('LOAD')+sum('DISCH')],['Movimentos de tampas',sum('HCM')],['Horas para revisar',filtered.filter(r=>r.issues.length).length]];
    $('summary').replaceChildren(...cards.map(([label,val])=>{
      const card=el('div');card.append(el('span',label),el('strong',number(val)));return card;
    }));
    render();
  }
  function table(headers){
    const wrap=el('div','','lr-scroll'),grid=el('table'),head=grid.createTHead().insertRow(),body=grid.createTBody();
    for(const h of headers){const cell=el('th',h);cell.scope='col';head.append(cell);}
    wrap.append(grid);$('output').append(wrap);
    return (...items)=>{
      const tr=body.insertRow();
      for(const item of items)tr.insertCell().append(item);
    };
  }
  function drawPatterns(){
    if(!patterns.length){
      $('output').append(el('p','Nenhuma ocorrência com tempo ou sigla de tempo neste recorte. Consulte Registros.'));
      return;
    }
    $('output').append(el('p','Mediana dos minutos por unidade em cada hora válida. A coluna “Base” mostra quantas horas entraram no cálculo. Os tempos configurados permanecem iguais.'));
    const addRow=table(['Operação','Equipamento','Tempo total','Base','Mediana','Configurado','Exemplos']);
    for(const g of patterns){
      const name=el('strong',g.label);if(g.variant)name.append(el('small',g.variant));
      const measure=g.median===null?'—':number(g.median)+' min/'+g.unit;
      const ref=g.rate==null?'—':number(g.rate)+' min';
      const amount=el('strong',measure);
      if(g.samples.length>0&&g.samples.length<3)amount.append(el('small','Poucos exemplos'));
      const detail=btn('Ver '+g.records.length,()=>{
        tab='examples';page=0;render(g);
      });
      detail.setAttribute('aria-label','Ver registros de '+g.label+' '+g.crane+' '+g.variant);
      addRow(name,g.crane||'Não identificado',excel.format(g.mins),g.samples.length+' de '+g.records.length,amount,ref,detail);
    }
    const note=el('details','','lr-method');
    note.append(el('summary','Como ler os resultados'),el('p','Cada linha representa uma hora de um terno. Usamos a data sugerida pela planilha. Sem data ou navio, só detectamos arquivos repetidos por conteúdo. A mediana exclui trocas de equipamento dentro da hora, tempos ausentes, somas acima de 60 min, campos inválidos e quantidades sem referência. Os tempos totais incluem os minutos lidos mesmo em horas para revisar.'));
    $('output').append(note);
  }
  function frequentPhrases(list=filtered,selected=$('code').value){
    const groups=new Map();
    for(const r of list)for(const {code,line} of r.phrases){
      if(selected&&selected!==code)continue;
      // Group by wording, keeping dimensions (20/40 feet), yard IDs and crane IDs distinct.
      const pattern=norm(line).replace(/\b\d+\b(?!\s*(?:PES\b|['"′]))/g,'#')
        .replace(/\s+/g,' ').replace(/[\s.;]+$/,'');
      if(!groups.has(pattern))groups.set(pattern,{code,line,count:0,records:new Set(),files:new Set()});
      const g=groups.get(pattern);
      g.count++;g.records.add(r);g.files.add(r.source);
    }
    return [...groups.values()].sort((a,b)=>b.count-a.count||b.files.size-a.files.size);
  }
  let frequent=[];
  function drawFrequent(){
    frequent=frequentPhrases();
    $('export').textContent='Exportar frases · CSV ↓';
    $('export').hidden=!frequent.length;
    if(!frequent.length){$('output').append(el('p','Nenhuma frase neste recorte.'));return;}
    $('output').append(el('p','Agrupamos frases com a mesma redação, ignorando números isolados como quantidades e bays. Cada grupo mostra um exemplo original, também incluído no CSV. Confira os exemplos antes de adotar uma frase.'));
    const size=20;
    const addRow=table(['Exemplo original','Ocorrências','Arquivos','Origem']);
    for(const g of frequent.slice(page*size,(page+1)*size)){
      addRow(el('div',g.line,'lr-text'),el('strong',g.count),String(g.files.size),
        btn('Ver registros',()=>{
          const backPage=page;
          tab='examples';page=0;
          render({records:[...g.records],label:codeLabel(g.code),backPage});
        }));
    }
    pagination(frequent.length,size);
  }
  function drawRows(list){
    if(!list.length){$('output').append(el('p',tab==='review'?'Nenhum ponto de revisão neste recorte.':'Nenhum registro encontrado.'));return;}
    const size=20;
    const addRow=table(['Navio e origem','Terno e hora','Frases da planilha','Valores registrados']);
    for(const r of list.slice(page*size,(page+1)*size)){
      const ship=el('strong',r.ship||'Sem nome');
      ship.append(el('small',r.file+' · linha '+r.n));
      const gang=el('strong',r.gang+'° TERNO · '+(r.equipment||'—'));
      gang.append(el('small',r.when));
      const text=el('div',r.text||'Sem frase','lr-text');
      if(r.issues.length)text.append(el('small',r.issues.join(' · '),'lr-alert'));
      const vals=el('div','','lr-values');
      for(const [code,v] of Object.entries(r.values))vals.append(el('span',code+' '+v));
      addRow(ship,gang,text,vals);
    }
    pagination(list.length,size);
  }
  function pagination(length,size){
    if(length>size){
      const pages=el('div','','lr-pages'),change=n=>{page+=n;render(detailGroup);$('tabs').scrollIntoView?.({block:'nearest'});};
      const prev=btn('← Anterior',()=>change(-1)),next=btn('Próxima →',()=>change(1));
      prev.disabled=!page;next.disabled=(page+1)*size>=length;
      pages.append(prev,el('span',(page+1)+' de '+Math.ceil(length/size)),next);$('output').append(pages);
    }
  }
  let detailGroup=null,visible=[];
  function render(group=null){
    detailGroup=group;
    for(const button of $('tabs').children)button.setAttribute('aria-pressed',String(button.dataset.lr===tab));
    $('output').replaceChildren();
    visible=group?.records||(tab==='review'?filtered.filter(r=>r.issues.length):filtered);
    $('export').hidden=!(tab==='patterns'?patterns:visible).length;
    $('export').textContent=tab==='patterns'?'Exportar análise · CSV ↓':'Exportar registros · CSV ↓';
    if(tab==='patterns')return drawPatterns();
    if(tab==='frequent')return drawFrequent();
    if(group){
      const context=el('div','','lr-sub');
      const fromPhrase=group.backPage!=null;
      context.append(btn(fromPhrase?'← Voltar às frases':'← Voltar aos tempos',()=>{tab=fromPhrase?'frequent':'patterns';page=group.backPage||0;render();}),el('strong',[group.label,group.crane,group.variant].filter(Boolean).join(' · ')));
      $('output').append(context);
    }
    $('output').append(el('p',visible.length+' registro(s) · O CSV desta tela inclui navios, nomes dos arquivos e frases originais.'));
    drawRows(visible);
  }
  function exportCsv(){
    const summary=tab==='patterns';
    const values=tab==='frequent'?
      [['Sigla','Exemplo original','Ocorrências','Arquivos','Horas de terno'],...frequent.map(g=>[g.code,g.line,g.count,g.files.size,g.records.size])]:
      summary?
      [['Sigla','Descrição','Equipamento','Tipo','Horas','Horas válidas','Tempo total (min)','Unidade','Mediana (min)','Configurado (min)'],
       ...patterns.map(g=>[g.code,excel.descriptions[g.code],g.crane,g.variant,g.records.length,g.samples.length,g.mins,g.unit,g.median==null?'':number(g.median),g.rate??''])]:
      [['Arquivo','Navio','Terno','Linha','Hora sugerida','Equipamento',...excel.copyFields.moves,...excel.copyFields.stops,'Frases','Revisão'],
       ...visible.map(r=>[r.file,r.ship,r.gang,r.n,r.when,r.equipment,...[...excel.copyFields.moves,...excel.copyFields.stops].map(c=>r.values[c]??''),r.text,r.issues.join(' · ')])];
    const quote=value=>{
      const raw=String(value);
      return '"'+(/^\s*[=+@-]/.test(raw)?"'":'')+raw.replace(/"/g,'""')+'"';
    };
    const csv='\uFEFF'+values.map(row=>row.map(quote).join(';')).join('\r\n');
    const url=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));
    const link=el('a');link.href=url;link.download=summary?'VOS-tempos.csv':tab==='frequent'?'VOS-frases.csv':'VOS-registros.csv';
    document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),5000);
  }
  function reset(){
    for(const id of ['source','crane','code','search'])$(id).value='';
    tab='patterns';filter();
  }
  $('add').onclick=()=>$('files').click();
  $('files').onchange=()=>{
    const files=Array.from($('files').files);$('files').value='';return add(files);
  };
  $('drop').ondragover=e=>{e.preventDefault();$('drop').classList.add('over');};
  $('drop').ondragleave=()=>$('drop').classList.remove('over');
  $('drop').ondrop=e=>{e.preventDefault();$('drop').classList.remove('over');return add(Array.from(e.dataTransfer.files));};
  for(const id of ['source','crane','code'])$(id).onchange=filter;
  $('search').oninput=filter;$('reset').onclick=reset;$('export').onclick=exportCsv;
  for(const b of $('tabs').children)b.onclick=()=>{tab=b.dataset.lr;page=0;render();};
  window.addEventListener('vos-view',e=>{if(e.detail==='learning')ready??=init();});
  window.addEventListener('vos-rates-updated',()=>{if(ready)filter();});
  window.vosLearning=async code=>{
    await (ready??=init());
    const unique=new Map(),skip=new Set();
    for(const r of rows){
      const id=r.ship&&Number.isFinite(r.time)?JSON.stringify([norm(r.ship),r.gang,r.time]):r.source+'/'+r.gang+'/'+r.n;
      const prev=unique.get(id);
      if(prev&&(prev.text!==r.text||prev.equipment!==r.equipment||JSON.stringify(prev.values)!==JSON.stringify(r.values)))skip.add(id);
      unique.set(id,r);
    }
    const list=[...unique].filter(([id])=>!skip.has(id)).map(([,r])=>r);
    return {patterns:aggregate(list,code),phrases:frequentPhrases(list,code).slice(0,5)};
  };
  const openLearning=()=>{if(location.hash==='#aprendizado')window.showVosView('learning');};
  window.addEventListener('hashchange',openLearning);
  openLearning();
})();
