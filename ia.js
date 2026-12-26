// Conferência · Resolver com IA. A IA só propõe: cada mudança aparece com antes e
// depois, passa por validação aqui e só é gravada quando o usuário aplica.
// A chave da OpenAI e a conferência da senha ficam no Worker (cloudflare-worker/ia).
(()=>{
  'use strict';
  const A=window.vosAnalysis,R=window.vosRecords,E=window.vosExcel,P=window.vosAssistant;
  // Porta 4190: teste local com respostas simuladas (testar-ia.cjs).
  const TESTE=location.host==='127.0.0.1:4190';
  const URL_IA=TESTE?'/ia':'https://vos-ia.rgo94.workers.dev/ia';
  const MAX=40,HORAS=120,RODADAS=3;
  // Sem o prefixo "vos-": a senha não entra no backup nem no relatório de erros.
  const CHAVE='ia-senha-do-vos';
  // O que a IA recebe. Operador é perguntado aqui mesmo, sem IA. Guindaste e N4 têm correção própria.
  const regras=new Set(['missing-time','missing-phrase','invalid','duration','zero','quantity','sum','code','unfinished','duplicate',
    'hatch-info','route','same-bay','heavy','heavy-total','gear','gear-size','gear-bay','gear-missing','gear-stock','gear-end','dds','unlash','yard','yard-load','detail',
    'missing-move','continuity','shortage','open-end','interval','repeat-hsc','missing-hsc','hsc-position','hsc-no-move','drop','gap','work-empty','stopped','idle-crane',
    'casaria','weather','shared-line','bay-share','repeat','n4-hold','before-first']);
  const campos=new Set(E.sheetColumns.filter(f=>!['LOAD','DISCH','GUT','_'].includes(f)));
  const contagens=new Set(['HCM','HLL','GBM']);
  const {el,btn}=P;
  const plural=(n,um,varios)=>n+' '+(n===1?um:varios);
  const quando=r=>r.gang+'º terno · '+A.dateLabel(r.time).slice(0,5)+' · '+A.label(r.time);
  const guardada=()=>{try{return sessionStorage.getItem(CHAVE)||localStorage.getItem(CHAVE)||'';}catch{return '';}};
  function esquecer(){try{sessionStorage.removeItem(CHAVE);localStorage.removeItem(CHAVE);}catch{}}
  function guardar(senha,lembrar){esquecer();try{(lembrar?localStorage:sessionStorage).setItem(CHAVE,senha);}catch{}}

  const pode=issue=>!issue.checked&&regras.has(issue.rule);
  const linhasDe=texto=>R.separateOccurrences(texto||'').split('\n').map(l=>l.trim()).filter(Boolean);
  function valoresDe(r){
    const v={};
    for(const [k,n] of Object.entries(r.row.values))v[k]=String(n);
    for(const [k,n] of Object.entries(r.row.minutes))v[k]=E.format(n);
    return v;
  }
  // Escala do último registro: a varredura olha o navio inteiro, não só a tela.
  function ultima(ship){
    const s=window.getVosSchedule(),p=A.periods(ship,s).reduce((a,b)=>!a||b.time>a.time?b:a,null);
    return p&&p.time>A.stamp({...s,hour:0})?{date:p.date,shift:p.shift,hour:0}:s;
  }
  const analisar=ship=>A.analyze(ship,ultima(ship),true);
  // Envia as horas com registro do navio. Se passar do limite, ficam as ligadas às
  // pendências e as mais próximas delas. Nome do navio e do operador não vão.
  function montar(ship,issues,extra={}){
    const porChave=new Map(analisar(ship).records.filter(r=>r.id===ship.id).map(r=>[r.key,r]));
    const principais=new Set(issues.flatMap(i=>[i.r.key,...i.refs.filter(r=>r.id===ship.id).slice(-8).map(r=>r.key)]));
    const tempos=issues.map(i=>i.r.time),perto=r=>Math.min(...tempos.map(t=>Math.abs(t-r.time)));
    const resto=[...porChave.values()].filter(r=>r.data&&!principais.has(r.key)).sort((a,b)=>perto(a)-perto(b));
    const lista=[...[...principais].map(k=>porChave.get(k)).filter(Boolean),...resto].slice(0,HORAS).sort((a,b)=>a.time-b.time||a.gang-b.gang);
    const horas=[],registros=new Map(),ids=new Map(),bay=A.bayFor(ship.id);
    for(const r of lista){
      const hora='h'+(horas.length+1);
      ids.set(r.key,hora);registros.set(hora,r);
      horas.push({hora,terno:r.gang,data:A.dateLabel(r.time),periodo:A.label(r.time),equipamento:r.equipment||'',
        frases:linhasDe(r.text),valores:valoresDe(r),somaParadasMin:r.row.totalMinutes,baysN4:[...new Set((r.n4||[]).filter(e=>e.bay).map(e=>bay(e.bay)))]});
    }
    const pendencias=issues.map((i,n)=>({n:n+1,hora:ids.get(i.r.key),regra:i.rule,mensagem:i.message,sigla:i.code||'',campo:i.field||'',linha:i.line||'',
      horasLigadas:[...new Set(i.refs.map(r=>ids.get(r.key)).filter(Boolean))]}));
    const frasesPadrao={};
    for(const code of R.codes())frasesPadrao[code]=R.phraseFor(code);
    return {pedido:{pendencias,horas,frasesPadrao,temposPadrao:E.configuredRates(),...extra},registros,ids};
  }

  const numeros=t=>(String(t??'').match(/\d+/g)||[]).map(n=>String(Number(n)));
  // Tempo que é múltiplo do tempo configurado (2 tampas × 4 min) não é número inventado.
  const calculado=(campo,min)=>Object.entries(E.configuredRates()).some(([k,v])=>k.split('_')[0]===campo&&v>0&&min%v===0&&min/v<=12);
  // Confere cada proposta contra o que foi enviado. O que não bate não vira opção.
  function validar(propostas,{pedido,registros},issues){
    const aceitas=[],perguntas=[],usadas=new Set();let descartadas=0;
    const siglas=new Set([...R.codes(),...Object.keys(E.descriptions)]);
    const ditos=numeros((pedido.respostas||[]).map(x=>x.resposta).join(' '));
    for(const p of Array.isArray(propostas)?propostas.slice(0,120):[]){
      const issue=issues[p?.pendencia-1],motivo=String(p?.motivo||'').slice(0,400);
      if(!issue){descartadas++;continue;}
      const ligadas=[...new Set([issue,...(Array.isArray(p.tambem)?p.tambem:[]).map(n=>issues[n-1]).filter(Boolean)])];
      if(p.tipo==='pergunta'){
        if(!motivo){descartadas++;continue;}
        perguntas.push({issues:ligadas,texto:motivo,opcoes:(Array.isArray(p.opcoes)?p.opcoes:[]).slice(0,4).map(o=>String(o).slice(0,60)).filter(Boolean)});
        continue;
      }
      const r=registros.get(p.hora);
      if(!r){descartadas++;continue;}
      const item={issue,ligadas,r,motivo,confianca:p.confianca,tipo:p.tipo};
      const conhecidos=new Set([...ditos,...numeros(JSON.stringify(pedido.horas.filter(h=>h.terno===r.gang||h.periodo===A.label(r.time)).map(h=>[h.frases,h.valores,h.baysN4]))+
        issue.message+JSON.stringify([pedido.frasesPadrao,pedido.temposPadrao]))]);
      if(p.tipo==='frase'){
        const linhas=linhasDe(r.text),atual=p.linhaAtual==null?null:String(p.linhaAtual).trim(),novo=p.novo==null?null:String(p.novo).trim();
        const sigla=novo&&/^([A-Z]{2,4}):\s+\S/.exec(novo)?.[1];
        if(atual===null&&novo===null||atual===novo||atual!==null&&!linhas.includes(atual)||
          novo!==null&&(!sigla||!siglas.has(sigla)||novo.length>400||/[\r\n]/.test(novo)||linhasDe(novo).length!==1)||atual===null&&linhas.includes(novo)){descartadas++;continue;}
        const id=r.key+'|'+(atual??'+'+novo);
        if(usadas.has(id)){descartadas++;continue;}
        usadas.add(id);
        const extras=novo?[...new Set(numeros(novo))].filter(n=>!conhecidos.has(n)):[];
        const repetida=linhas.filter(l=>l===atual).length>1;
        aceitas.push({...item,id,atual,novo,extras,sugerida:p.confianca!=='baixa'&&!extras.length&&(novo!==null||repetida)});
      }else if(p.tipo==='valor'){
        const campo=String(p.campo||''),conta=contagens.has(campo);
        const novo=conta?String(p.novo??'').trim():E.normalizeTime(p.novo??''),min=conta?null:E.timeMinutes(novo);
        const atual=valoresDe(r)[campo]||'';
        const id=r.key+'|='+campo;
        if(!campos.has(campo)||(conta?!/^\d{1,3}$/.test(novo):min===null||min>60)||novo===atual||usadas.has(id)){descartadas++;continue;}
        usadas.add(id);
        const extras=conhecidos.has(String(conta?Number(novo):min))||!conta&&calculado(campo,min)?[]:[novo];
        aceitas.push({...item,id,campo,atual,novo,extras,sugerida:p.confianca!=='baixa'&&!extras.length});
      }else descartadas++;
    }
    return {aceitas,perguntas,descartadas};
  }

  // Grava tudo de uma vez pelo mesmo caminho do assistente: cria ponto de
  // restauração, recusa se os dados mudaram e entra no Ctrl+Z.
  function aplicar(ship,escolhidas){
    const plan=P.snapshot(),d=plan.data;
    const vistos=new Set();
    for(const p of escolhidas){
      const k=p.r.key,mudou=Error(quando(p.r)+' mudou desde a consulta. Consulte a IA de novo.');
      if(!vistos.has(k)){
        vistos.add(k);
        const base={id:ship.id,gang:p.r.gang,equipment:ship.equipment?.[p.r.gang-1]||''},texto=R.separateOccurrences(d.texts[k]||'');
        const agora=E.snapshot(base,k,texto,R.summarizeOccurrences(texto),true);
        if(texto!==p.r.text||JSON.stringify([agora.values,agora.minutes])!==JSON.stringify([p.r.row.values,p.r.row.minutes]))throw mudou;
        d.bases[k]??={equipment:agora.equipment,rates:E.configuredRates()};
      }
      if(p.tipo==='valor'){(d.values[k]??={})[p.campo]=p.novo;continue;}
      const linhas=linhasDe(d.texts[k]);
      if(p.atual===null)linhas.push(p.novo);
      else{
        const i=linhas.lastIndexOf(p.atual);if(i<0)throw mudou;
        p.novo===null?linhas.splice(i,1):linhas.splice(i,1,p.novo);
      }
      d.texts[k]=R.groupSameCodes(linhas.join('\n'));
    }
    P.commit(plan);
  }

  const dialog=el('dialog','','av-dialog ia-dialog');dialog.setAttribute('aria-labelledby','ia-titulo');document.body.append(dialog);
  let consulta=null,sessao=null;
  dialog.addEventListener('close',()=>{consulta?.abort();consulta=null;sessao=null;});
  function tela(titulo,nota){
    const topo=el('div','','ia-topo'),h=el('h2',titulo),corpo=el('div','','ia-corpo'),aviso=el('p','','ia-aviso'),acoes=el('div','','ia-acoes');
    h.id='ia-titulo';aviso.setAttribute('role','alert');
    const fechar=btn('×',()=>dialog.close(),'av-close');fechar.setAttribute('aria-label','Fechar');
    topo.append(h,fechar);
    dialog.replaceChildren(topo,...(TESTE?[el('p','Teste · respostas simuladas, sem uso da OpenAI','ia-teste')]:[]),...(nota?[el('p',nota,'ia-nota')]:[]),corpo,aviso,acoes);
    if(!dialog.open)dialog.showModal();
    return {corpo,aviso,acoes};
  }
  function pedirSenha(depois,erro=''){
    const {corpo,aviso,acoes}=tela('Senha da IA','A senha libera a consulta e protege seus créditos.');
    const form=el('form','','ia-form'),campo=el('input'),lembrar=el('input'),linha=el('label','','ia-lembrar'),rotulo=el('label','Senha');
    campo.type='password';campo.autocomplete='current-password';campo.required=true;campo.id='ia-senha';rotulo.append(campo);
    lembrar.type='checkbox';linha.append(lembrar,el('span','Lembrar neste computador'));
    form.id='ia-form-senha';form.append(rotulo,linha,el('small','Deixe desmarcado em computador compartilhado. A senha será esquecida ao fechar a aba.'));
    corpo.append(form);aviso.textContent=erro;
    const ok=el('button','Continuar','av-primary');ok.type='submit';ok.setAttribute('form',form.id);
    acoes.append(btn('Cancelar',()=>dialog.close()),ok);
    form.onsubmit=e=>{e.preventDefault();if(!campo.value)return;guardar(campo.value,lembrar.checked);depois();};
    campo.focus();
  }

  // Varredura: consulta → perguntas (se houver) → consulta com as respostas → revisão única.
  function iniciar(ship,issues){
    const paraIa=issues.filter(pode),operadores=new Map();
    for(const i of issues)if(i.rule==='driver'&&!i.checked){
      const k=A.shiftKey(i.r)+'/'+i.r.gang;
      if(!operadores.has(k))operadores.set(k,[]);operadores.get(k).push(i.r);
    }
    sessao={ship,todas:issues,issues:paraIa.slice(0,MAX),sobra:Math.max(0,paraIa.length-MAX),operadores:[...operadores.values()],nomes:new Map(),
      propostas:new Map(),respostas:[],manter:new Set(),abertas:[],descartadas:0,rodada:0};
    sessao.issues.length?consultar():perguntar([]);
  }
  // Pendência que a IA não corrigiu nem perguntou vira pergunta do próprio VOS.
  function semResposta(s,perguntas){
    const vistas=new Set([...s.manter,...[...s.propostas.values()].flatMap(p=>p.ligadas),...perguntas.flatMap(q=>q.issues)]);
    return s.issues.filter(i=>!vistas.has(i));
  }
  function perguntasDoVos(issues){
    const tamanho=issues.filter(i=>i.rule==='gear-size'),lista=[];
    if(tamanho.length)lista.push({issues:tamanho,texto:'As gearboxes sem tamanho são de 20 ou 40 pés?',opcoes:['20 pés','40 pés']});
    for(const i of issues)if(i.rule!=='gear-size')lista.push({issues:[i],texto:i.message+' O que devo lançar?',opcoes:[]});
    return lista;
  }
  async function consultar(){
    const s=sessao,senha=guardada();
    if(!senha)return pedirSenha(consultar);
    const {corpo,aviso,acoes}=tela(s.rodada?'Encaixando suas respostas':'Varrendo '+plural(s.issues.length,'pendência','pendências'),
      'Frases, tempos e movimentos do navio são enviados à OpenAI. O nome do navio e o campo DRIVER ficam de fora.');
    const espera=el('div','','ia-espera');espera.setAttribute('role','status');espera.append(el('i'),el('span','Comparando todas as horas e ternos. Pode levar até dois minutos.'));
    corpo.append(espera);acoes.append(btn('Cancelar',()=>dialog.close()));
    consulta?.abort();const minha=consulta=new AbortController();
    const limite=setTimeout(()=>minha.abort('tempo'),180000);
    try{
      const base=montar(s.ship,s.issues),extra=s.respostas.length?{respostas:s.respostas,
        jaPropostas:[...s.propostas.values()].map(p=>({hora:base.ids.get(p.r.key),campo:p.campo||null,linhaAtual:p.campo?null:p.atual,novo:p.novo}))}:{};
      const envio={...base,pedido:{...base.pedido,...extra}};
      const res=await fetch(URL_IA,{method:'POST',signal:minha.signal,headers:{'Content-Type':'application/json',Authorization:'Bearer '+encodeURIComponent(senha)},body:JSON.stringify(envio.pedido)});
      const data=await res.json().catch(()=>({}));
      if(consulta!==minha||sessao!==s)return;
      if(res.status===401){esquecer();return pedirSenha(consultar,'Senha incorreta.');}
      if(!res.ok)throw Error(data.error||'A IA não respondeu.');
      const v=validar(data.propostas,envio,s.issues);
      s.rodada++;s.uso=data.uso;s.descartadas+=v.descartadas;
      // A resposta mais nova para a mesma linha vale mais que a anterior.
      for(const p of v.aceitas)s.propostas.set(p.id,p);
      const novas=v.perguntas.filter(q=>q.issues.some(i=>!s.manter.has(i)));
      if(s.rodada===1)novas.push(...perguntasDoVos(semResposta(s,novas)));
      if((novas.length||s.rodada===1&&s.operadores.length)&&s.rodada<RODADAS)return perguntar(novas);
      s.abertas.push(...novas);revisar();
    }catch(e){
      if(consulta!==minha||sessao!==s)return;
      espera.remove();
      aviso.textContent=minha.signal.aborted?'A IA demorou demais. Tente de novo.':e instanceof TypeError||e.name==='TypeError'?'Sem conexão com a IA, ou ela ainda não foi ativada. O resto do VOS funciona normalmente.':e.message;
      acoes.prepend(btn('Tentar de novo',consultar));
    }finally{clearTimeout(limite);}
  }
  const CERTO='Está certo assim';
  function perguntar(perguntas){
    const s=sessao,primeira=s.rodada<=1,total=perguntas.length+(primeira?s.operadores.length:0);
    if(!total)return revisar();
    const {corpo,acoes}=tela('Preciso de '+plural(total,'resposta','respostas'),'Responda o que souber. O que ficar em branco continua pendente.');
    const campos=[];
    const bloco=(texto,onde)=>{const b=el('fieldset','','ia-pergunta');b.append(el('legend',texto),el('small',onde,'ia-local'));corpo.append(b);return b;};
    for(const q of perguntas){
      const b=bloco(q.texto,[...new Set(q.issues.map(i=>quando(i.r)))].join(' / ')),livre=el('input'),fila=el('div','','ia-opcoes');
      livre.type='text';livre.maxLength=200;livre.placeholder='Escreva a resposta';livre.setAttribute('aria-label',q.texto);
      // Só atenções podem ser mantidas: um erro precisa de correção.
      const opcoes=[...q.opcoes,...(q.issues.every(i=>i.level==='warn')?[CERTO]:[])];
      const campo={q,valor:'',manter:false},botoes=[];
      const escolher=(texto,b)=>{campo.valor=texto;campo.manter=b?.textContent===CERTO;for(const x of botoes)x.setAttribute('aria-pressed',String(x===b));};
      for(const o of opcoes){const x=btn(o,()=>{const ligado=x.getAttribute('aria-pressed')==='true';livre.value='';escolher(ligado?'':o,ligado?null:x);},'ia-opcao');x.setAttribute('aria-pressed','false');botoes.push(x);fila.append(x);}
      livre.oninput=()=>escolher(livre.value.trim(),null);
      if(botoes.length)b.append(fila);
      b.append(livre);campos.push(campo);
    }
    if(primeira)for(const rs of s.operadores){
      const b=bloco('Quem operou o guindaste?',quando(rs[0])+(rs.length>1?' e mais '+plural(rs.length-1,'hora','horas')+' da escala':'')+' · não é enviado à IA'),nome=el('input');
      nome.type='text';nome.maxLength=64;nome.placeholder='Operador (DRIVER)';nome.setAttribute('list','gang-driver-options');nome.setAttribute('aria-label','Operador · '+quando(rs[0]));
      nome.oninput=()=>s.nomes.set(rs,nome.value.trim());b.append(nome);
    }
    acoes.append(btn('Cancelar',()=>dialog.close()),btn('Continuar',()=>{
      let novas=0;
      for(const {q,valor,manter} of campos){
        if(manter)for(const i of q.issues)s.manter.add(i);
        else if(valor){novas++;s.respostas.push({pergunta:q.texto,resposta:valor,pendencias:q.issues.map(i=>s.issues.indexOf(i)+1)});}
        else s.abertas.push(q);
      }
      novas?consultar():revisar();
    },'av-primary'));
    corpo.querySelector('button,input')?.focus();
  }
  function revisar(){
    const s=sessao,ordem=[...s.propostas.values()].sort((a,b)=>a.r.time-b.r.time||a.r.gang-b.r.gang),nomes=[...s.nomes].filter(([,n])=>n);
    const total=ordem.length+s.manter.size+nomes.length;
    const {corpo,aviso,acoes}=tela(total?'Tudo pronto para aplicar':'Nada para aplicar',total?'Desmarque o que não quiser. Uma única confirmação grava tudo.':'');
    const marcas=new Map(),fazer=btn('',()=>{
      const escolhidas=ordem.filter(p=>marcas.get(p).checked);
      try{concluir(escolhidas,nomes);}catch(e){aviso.textContent=e.message;}
    },'av-primary');
    const contar=()=>{const n=ordem.filter(p=>marcas.get(p).checked).length+s.manter.size+nomes.length;fazer.textContent='Aplicar tudo ('+n+')';fazer.disabled=!n;};
    for(const p of ordem){
      const item=el('label','','ia-item'),marca=el('input'),dados=el('div');
      marca.type='checkbox';marca.checked=p.sugerida;marca.onchange=contar;marcas.set(p,marca);
      dados.append(el('small',quando(p.r)+(p.campo?' · '+p.campo:''),'ia-local'));
      const antes=el('p','','ia-antes'),novo=el('p','','ia-depois');
      antes.append(el('b','Antes'),el('span',p.atual||(p.tipo==='valor'?'Vazio':'Sem frase')));
      novo.append(el('b','Depois'),el('span',p.novo??'Retirar esta linha'));
      dados.append(antes,novo,el('p',p.motivo,'ia-motivo'));
      if(p.extras.length)dados.append(el('p','Confira: '+p.extras.join(', ')+(p.extras.length>1?' não aparecem':' não aparece')+' nos registros nem nas suas respostas.','ia-alerta'));
      else if(!p.sugerida)dados.append(el('p',p.novo===null?'Retira um lançamento. Marque se concordar.':'A IA não tem certeza. Marque se concordar.','ia-alerta'));
      item.append(marca,dados);corpo.append(item);
    }
    if(s.manter.size)corpo.append(el('p',plural(s.manter.size,'pendência será marcada','pendências serão marcadas')+' como conferida, como você respondeu.','ia-nota'));
    if(nomes.length)corpo.append(el('p',plural(nomes.length,'operador será preenchido','operadores serão preenchidos')+'.','ia-nota'));
    const faltam=semResposta(s,[]);
    if(faltam.length){
      corpo.append(el('p',plural(faltam.length,'pendência ficou','pendências ficaram')+' sem solução:','ia-nota'));
      for(const i of faltam){
        const linha=el('div','','ia-resto'),dados=el('div');
        dados.append(el('small',quando(i.r),'ia-local'),el('p',i.message));
        linha.append(dados,btn('Abrir →',()=>{dialog.close();R.open(s.ship,i.r,i.field,i.code);},'av-open'));corpo.append(linha);
      }
    }
    if(s.descartadas)corpo.append(el('p',plural(s.descartadas,'sugestão descartada','sugestões descartadas')+' pelo VOS por não bater com os registros.','ia-nota'));
    if(s.uso)corpo.append(el('p','Consulta '+s.uso.hoje+' de '+s.uso.limite+' hoje','ia-nota'));
    acoes.append(btn('Esquecer senha',()=>{esquecer();dialog.close();P.notify('Senha da IA esquecida neste navegador');},'ia-sair'),btn(total?'Ignorar':'Fechar',()=>dialog.close()));
    if(total)acoes.append(fazer);
    contar();
  }
  const marca=i=>[i.rule,i.r.key,i.code,i.field].join('|');
  // Grava, confere de novo com as regras do VOS e mostra o que sobrou.
  function concluir(escolhidas,nomes){
    const s=sessao,ship=s.ship;
    window.vosUndo?.flush();
    if(escolhidas.length)aplicar(ship,escolhidas);
    else window.vosSafety?.checkpoint('Antes de aplicar a varredura da IA');
    for(const [rs,nome] of nomes)for(const r of rs)window.gangHours.setDriver({id:r.id,gang:r.gang,date:r.date,shift:r.shift,hour:r.hour},nome);
    if(nomes.length)A.invalidate();
    // As correções mudam a identificação das pendências: marca depois de gravar.
    const manter=new Set([...s.manter].map(marca));
    if(manter.size){
      const p=A.prefs(ship.id),checked={...p.checked};
      for(const i of analisar(ship).pending)if(i.level==='warn'&&manter.has(marca(i)))checked[i.id]=true;
      A.save(ship.id,{...p,checked});
    }
    window.vosUndo?.flush();
    window.dispatchEvent(new Event('vos-records-synced'));
    const antes=new Set(s.todas.map(marca)),resto=analisar(ship).pending,novas=resto.filter(i=>!antes.has(marca(i)));
    resultado(ship,s.todas.length,resto,novas.length);
  }
  function resultado(ship,eram,resto,novas){
    const {corpo,acoes}=tela(resto.length?(resto.length===1?'Resta ':'Restam ')+plural(resto.length,'pendência','pendências'):'Tudo certo',
      'Eram '+eram+'.'+(novas?' '+plural(novas,'apareceu','apareceram')+' depois das correções.':''));
    sessao=null;
    if(!resto.length)corpo.append(el('p','O VOS conferiu o navio inteiro de novo e não encontrou pendências.'));
    for(const i of resto.slice(0,30)){
      const linha=el('div','','ia-resto'),dados=el('div');
      dados.append(el('small',quando(i.r),'ia-local'),el('p',i.message));
      linha.append(dados,btn('Abrir →',()=>{dialog.close();R.open(ship,i.r,i.field,i.code);},'av-open'));corpo.append(linha);
    }
    acoes.append(btn('Desfazer tudo',()=>{dialog.close();window.vosUndo?.undo();},'ia-sair'));
    if(resto.some(i=>pode(i)||i.rule==='driver'))acoes.append(btn('Varrer de novo',()=>iniciar(ship,analisar(ship).pending)));
    acoes.append(btn('Concluir',()=>dialog.close(),'av-primary'));
  }

  // Botões usados pela Conferência (analysis-view.js).
  function acao(ship,items){
    const lista=items.filter(pode);
    if(!lista.length)return null;
    const b=btn('Resolver com IA',()=>iniciar(ship,lista),'av-dismiss ia-botao');b.dataset.ia='item';return b;
  }
  function varredura(ship){
    const b=btn('Arrumar tudo com IA',()=>{
      const pendentes=analisar(ship).pending;
      if(pendentes.some(i=>pode(i)||i.rule==='driver'))iniciar(ship,pendentes);
      else P.notify('Nenhuma pendência que a IA possa resolver');
    },'av-primary ia-varrer');
    b.dataset.ia='tudo';return b;
  }
  window.vosIa={acao,varredura,analisar,montar,validar,aplicar};
})();
