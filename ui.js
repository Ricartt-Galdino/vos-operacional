// VOS · Preferências de interface: tema, densidade e menu recolhido.
// Carregado no <head> para aplicar o tema antes da primeira pintura.
// Fica fora do prefixo "vos-" de propósito: não entra no backup, no desfazer
// nem no aviso de "Salvo", que são só dos registros operacionais.
(()=>{
  'use strict';
  const KEY='ui.vos',root=document.documentElement;
  const defaults={theme:'dark',density:'normal',rail:false,past:false};
  const themes={dark:'Escuro',light:'Claro',auto:'Automático'};
  const system=window.matchMedia?.('(prefers-color-scheme: dark)');
  let prefs;
  function read(){
    try{return {...defaults,...JSON.parse(localStorage.getItem(KEY)||'{}')};}catch{return {...defaults};}
  }
  const resolved=()=>prefs.theme==='auto'?(system?.matches?'dark':'light'):prefs.theme==='light'?'light':'dark';
  function apply(){
    root.dataset.theme=resolved();
    root.dataset.density=prefs.density==='compact'?'compact':'normal';
  }
  prefs=read();apply();

  const icon=paths=>'<svg class="nav-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+paths+'</svg>';
  const icons={
    dark:'<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>',
    light:'<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
    auto:'<rect width="20" height="14" x="2" y="3" rx="2"/><path d="M8 21h8M12 17v4"/>',
    density:'<path d="M3 5h18M3 10h18M3 15h18M3 20h18"/>'
  };
  let themeButton,themeItem,densityItem;
  function item(id,label,onclick){
    const b=document.createElement('button');
    b.type='button';b.className='nav-item';b.id=id;b.onclick=onclick;
    b.innerHTML=icon('')+'<span class="nav-label">'+label+'</span><span class="nav-value"></span>';
    return b;
  }
  function draw(){
    if(!themeButton)return;
    const next=resolved()==='dark'?'light':'dark';
    themeButton.innerHTML=icon(icons[next]);
    themeButton.title='Usar tema '+themes[next].toLowerCase();
    themeButton.setAttribute('aria-label',themeButton.title);
    themeItem.querySelector('svg').innerHTML=icons[prefs.theme]||icons.dark;
    themeItem.querySelector('.nav-value').textContent=themes[prefs.theme]||themes.dark;
    themeItem.title='Tema: escuro, claro ou o mesmo do Windows';
    const compact=prefs.density==='compact';
    densityItem.querySelector('svg').innerHTML=icons.density;
    densityItem.querySelector('.nav-value').textContent=compact?'Sim':'Não';
    densityItem.setAttribute('aria-pressed',String(compact));
    densityItem.title='Reduz a altura das linhas e dos blocos para ver mais dados sem rolar';
  }
  function set(name,value){
    prefs={...read(),[name]:value};
    try{localStorage.setItem(KEY,JSON.stringify(prefs));}catch{}
    if(name==='theme'||name==='density'){
      // Sem transição na troca: a tela inteira muda no mesmo quadro.
      root.classList.add('ui-switching');apply();draw();
      const done=()=>root.classList.remove('ui-switching');
      if(typeof requestAnimationFrame==='function')requestAnimationFrame(()=>requestAnimationFrame(done));else done();
    }
    window.dispatchEvent(new CustomEvent('ui-preference',{detail:name}));
  }
  function mount(){
    const header=document.querySelector('body>header'),settings=document.querySelector('.sidebar-nav-settings');
    if(!header||!settings||themeButton)return;
    themeButton=document.createElement('button');
    themeButton.type='button';themeButton.id='theme-toggle';
    themeButton.onclick=()=>set('theme',resolved()==='dark'?'light':'dark');
    header.append(themeButton);
    themeItem=item('nav-theme','Tema',()=>{const order=['dark','light','auto'];set('theme',order[(order.indexOf(prefs.theme)+1)%3]);});
    densityItem=item('nav-density','Modo compacto',()=>set('density',prefs.density==='compact'?'normal':'compact'));
    settings.append(themeItem,densityItem);
    draw();tooltips();
  }
  system?.addEventListener?.('change',()=>{if(prefs.theme==='auto'){apply();draw();}});
  window.addEventListener('storage',e=>{if(e.key===KEY){prefs=read();apply();draw();}});
  // Realce curto quando um indicador muda de valor.
  const calm=window.matchMedia?.('(prefers-reduced-motion: reduce)');
  function pulse(node){if(!calm?.matches)node?.animate?.([{opacity:.5},{opacity:1}],{duration:200,easing:'cubic-bezier(.2,.7,.2,1)'});}

  // Tooltip: usa o texto de "title" que cada tela já define. O atributo sai só
  // enquanto o balão está aberto, para o navegador não mostrar o dele junto.
  function tooltips(){
    if(!window.matchMedia?.('(hover: hover) and (pointer: fine)').matches)return;
    const tip=document.createElement('div');tip.id='ui-tip';tip.setAttribute('role','tooltip');tip.hidden=true;
    let owner=null,text='',timer=0,closedAt=0;
    function hide(){
      clearTimeout(timer);
      if(owner){if(!owner.hasAttribute('title'))owner.setAttribute('title',text);owner=null;}
      if(!tip.hidden){tip.hidden=true;closedAt=performance.now();}
    }
    function show(){
      if(!owner?.isConnected)return hide();
      text=owner.getAttribute('title')||text;owner.removeAttribute('title');
      tip.textContent=text;
      // Janelas modais ficam na camada superior: o balão precisa estar dentro delas.
      (owner.closest('dialog[open]')||document.body).append(tip);
      tip.hidden=false;
      const a=owner.getBoundingClientRect(),t=tip.getBoundingClientRect(),side=owner.closest('.sidebar-rail #main-sidebar');
      let x=side?a.right+10:a.left+a.width/2-t.width/2,y=side?a.top+a.height/2-t.height/2:a.bottom+7;
      if(!side&&y+t.height>innerHeight-6)y=a.top-t.height-7;
      tip.style.left=Math.max(6,Math.min(x,innerWidth-t.width-6))+'px';tip.style.top=Math.max(6,y)+'px';
    }
    document.addEventListener('pointerover',e=>{
      const next=e.target.closest?.('[title]');
      if(owner&&owner.contains(e.target)&&(!next||next===owner))return;
      hide();
      if(!next||!next.getAttribute('title').trim())return;
      owner=next;text=next.getAttribute('title');
      timer=setTimeout(show,performance.now()-closedAt<300?80:450);
    });
    for(const name of ['pointerdown','keydown','wheel'])document.addEventListener(name,hide,{capture:true,passive:true});
    document.documentElement.addEventListener('pointerleave',hide);window.addEventListener('blur',hide);
  }
  window.vosUi={get:name=>prefs[name],set,pulse};
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',mount);else mount();
})();

// Berço: guardado como 01 a 04 e mostrado sempre como JBS 1 a JBS 4.
(()=>{
  'use strict';
  const code=value=>String(value??'').trim().replace(/^(?:JBS?)?\s*0*([1-4])$/i,'0$1');
  const label=value=>{const c=code(value);return /^0[1-4]$/.test(c)?'JBS '+c[1]:c;};
  // Campo de texto: mostra JBS 1 a JBS 4 e aceita qualquer outro berço escrito.
  function input(value){
    const node=document.createElement('input');
    node.type='text';node.maxLength=30;node.autocomplete='off';node.value=label(value);
    node.addEventListener('change',()=>{node.value=label(node.value);});
    return node;
  }
  // Berço da Praticagem que deve entrar no navio, ou vazio se nada muda. O que foi
  // digitado (marcado em vos.auto) e o que veio da planilha importada ficam.
  function fromPilots(ship){
    const next=window.vosJbs?.lookup?.(ship.name)?.berth,now=code(ship.berth),own=ship.vos?.auto?.berth;
    if(!next||now===next&&own)return '';
    if(now&&now!==next&&(own?own.value!==now:ship.imported))return '';
    return next;
  }
  const mark=(vos,value,source)=>({...vos,auto:{...vos?.auto,berth:{value,source}}});
  // Digitado: a marca vazia impede a Praticagem de trocar o valor. Campo limpo volta a seguir a Praticagem.
  const typed=(vos,value)=>value===vos?.auto?.berth?.value?vos:mark(vos,'','');
  window.vosBerth={code,label,input,fromPilots,mark,typed};
})();
