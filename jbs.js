(()=>{
  'use strict';
  const host=document.getElementById('ships-view'),cards=document.getElementById('ship-cards');
  const list=document.getElementById('ship-suggestions');
  const known=[...list.options].map(o=>o.value);
  host.querySelector('.subtitle').textContent='Selecione um navio para continuar ou inicie uma nova operação.';
  const box=document.createElement('section');box.className='jbs-list';
  box.innerHTML='<header><strong>Praticagem · JBS</strong><small role="status"></small><button>Atualizar</button></header><div class="jbs-options"></div><details><summary>Colar tabela da Praticagem</summary><textarea aria-label="Tabela da Praticagem" placeholder="Copie as tabelas de Navios Atracados e Manobras previstas e cole aqui."></textarea><button>Usar tabela</button></details>';
  cards.after(box);
  const status=box.querySelector('small'),options=box.querySelector('.jbs-options'),refresh=box.querySelector('button');
  let items=[],target,stamp=0;
  const cacheKey='vos-jbs-v1';
  // Consulta online pelo Cloudflare Worker (pasta cloudflare-worker). Vazio = só tabela colada no site online.
  const WORKER='https://vos-praticagem.rgo94.workers.dev';
  const online=location.hostname.endsWith('.github.io');
  function parse(rows){
    const arrivals=[],lengths=new Map();
    let recognized=false,completed=false;
    for(const cells of rows){
      const c=cells.map(x=>x.trim().replace(/\s+/g,' ').toUpperCase());
      if(c.includes('BERÇO')&&c.includes('NAVIO')){
        completed=c[1]==='NAVIO';
        if(!completed)recognized=true;
        continue;
      }
      if(c.length>=10&&/^JBS\s*0?[1-4]$/.test(c[3])&&/^(ENTRADA|SAÍDA)$/.test(c[2])&&(completed||/^\d+[,.]\d+$/.test(c[4]))){
        if(!lengths.has(c[1]))lengths.set(c[1],c[4]);
        continue;
      }
      const docked=/^JBS/.test(c[0]);
      const berth=/^JBS\s*0?([1-4])$/.exec(c[docked?0:3]);
      if(!berth||!docked&&(c[2]!=='ENTRADA'||/CANCEL|SUSPENS/.test(c.join(' '))))continue;
      const name=c[docked?2:5];
      if(!name||name.length>100)continue;
      const date=(docked?c[4]:c[0])?.match(/(\d\d)\/(\d\d)\/(\d{4})/);
      const slot=(docked?c[4]:c[1])?.match(/\d\d?:\d\d/);
      const when=date?Date.UTC(+date[3],date[2]-1,+date[1],...(slot?slot[0].split(':').map(Number):[24,0])):Infinity;
      const rank=docked?0:/NO CANAL|EM MANOBRA/.test(c[10])?1:2;
      const label=rank===0?'Atracado':rank===1?'No canal':'Previsto';
      const time=date&&rank!==0?' · '+date[1]+'/'+date[2]+' '+(slot?.[0]||'a confirmar'):'';
      arrivals.push({name,rank,when,berth:'0'+berth[1],side:c[docked?1:4],loa:docked?'':c[7],berthed:docked&&date&&slot?when:null,label:label+' · JBS '+berth[1]+time});
    }
    if(!recognized&&!arrivals.length)throw Error('Tabela não reconhecida');
    const unique=new Map();
    for(const a of arrivals.sort((a,b)=>a.rank-b.rank||a.when-b.when)){
      if(!unique.has(a.name))unique.set(a.name,{...a,loa:a.loa||lengths.get(a.name)||''});
    }
    return [...unique.values()];
  }
  const current=()=>Date.now()-stamp<30*60000;
  // lookup aceita consulta de até 2 dias: berço, bordo, LOA e atracação não mudam durante a estadia.
  window.vosJbs={parse,find:name=>current()?items.find(a=>a.name===name):undefined,
    lookup:name=>{
      let saved;try{saved=JSON.parse(localStorage.getItem(cacheKey));}catch{}
      if(!Array.isArray(saved?.items)||!(Date.now()-saved.stamp<48*3600000))return undefined;
      return saved.items.find(a=>a.name===String(name||'').trim().toUpperCase());
    }};
  function draw(){
    options.replaceChildren();list.replaceChildren();
    const names=new Set();
    for(const item of current()?items:[]){
      names.add(item.name);
      const opt=new Option(item.label,item.name);list.append(opt);
      const b=document.createElement('button');b.dataset.rank=item.rank;
      const title=document.createElement('strong'),detail=document.createElement('small');
      title.textContent=item.name;detail.textContent=item.label;b.append(title,detail);
      b.onclick=()=>{
        if(!current()){load();return;}
        const fields=[...cards.querySelectorAll('.ship-name-input')];
        const existing=fields.find(f=>f.value.trim().toUpperCase()===item.name);
        if(existing){existing.closest('article').querySelector('.ship-enter').click();return;}
        let f=target?.isConnected&&!target.value.trim()?target:fields.find(f=>!f.value.trim());
        if(!f&&fields.length<3){document.getElementById('ship-add').click();f=[...cards.querySelectorAll('.ship-name-input')].at(-1);}
        if(!f||f.value.trim()){status.textContent='Os três navios estão em uso.';return;}
        f.value=item.name;
        for(const type of ['input','change'])f.dispatchEvent(new Event(type,{bubbles:true}));
        f.closest('article').querySelector('.ship-enter').click();
      };
      options.append(b);
    }
    if(!current())for(const name of known)list.append(new Option('Referência anterior',name));
  }
  cards.addEventListener('focusin',e=>{if(e.target.matches('.ship-name-input'))target=e.target;});
  const clock=()=>new Date(stamp).toLocaleTimeString('pt-BR',{timeZone:'America/Sao_Paulo',hour:'2-digit',minute:'2-digit'});
  function accept(rows,time,source){
    const parsed=parse(rows);
    items=parsed;stamp=time;
    try{localStorage.setItem(cacheKey,JSON.stringify({items,stamp}));}catch{}
    draw();status.textContent=source+' às '+clock()+' · Brasília'+(items.length?'':' · Nenhuma entrada ou atracação JBS');
  }
  async function load(){
    if(refresh.disabled)return;
    refresh.disabled=true;status.textContent='Consultando a Praticagem…';
    try{
      // Online usa o Worker. No PC, tenta o servidor local e, se estiver fechado, o Worker.
      const urls=online?[WORKER+'/jbs']:[location.protocol==='file:'?'http://127.0.0.1:4173/jbs':'./jbs',...(WORKER?[WORKER+'/jbs']:[])];
      let response;
      for(const url of urls){
        try{response=await fetch(url,{signal:AbortSignal.timeout(21000)});if(response.ok)break;}catch{response=null;}
      }
      if(!response?.ok)throw Error();
      const data=await response.json();
      const template=document.createElement('template');template.innerHTML=data.html;
      accept([...template.content.querySelectorAll('tr')].map(r=>[...r.cells].map(c=>c.textContent)),data.time,'Consulta');
    }catch{
      draw();status.textContent=current()?'Sem atualização · última consulta às '+clock():(online?'Praticagem indisponível. Tente Atualizar ou cole a tabela.':'Sem conexão. Abra o VOS com Praticagem ou cole a tabela.');
    }finally{refresh.disabled=false;}
  }
  function paste(){
    const area=box.querySelector('textarea');
    try{accept(area.value.split(/\r?\n/).map(line=>line.split('\t')),Date.now(),'Tabela colada');area.value='';box.querySelector('details').open=false;}
    catch{status.textContent='Copie a tabela com os cabeçalhos e cole novamente.';}
  }
  box.querySelector('details button').onclick=paste;
  refresh.onclick=load;
  try{const saved=JSON.parse(localStorage.getItem(cacheKey));if(Array.isArray(saved?.items)){items=saved.items;stamp=saved.stamp;}}catch{}
  draw();
  if(online&&!WORKER){
    refresh.hidden=true;
    status.textContent=current()?'Tabela colada às '+clock():'Cole a tabela da Praticagem para ver as sugestões.';
    box.querySelector('details').open=!current();
    setInterval(()=>{if(stamp&&!current()){stamp=0;draw();status.textContent='Cole uma tabela atualizada.';}},60000);
  }else if(window.fetch){
    load();
    setInterval(()=>{if(!host.hidden&&!document.hidden)load();},300000);
    window.addEventListener('vos-view',e=>{if(e.detail==='ships'&&Date.now()-stamp>300000)load();});
  }
})();
