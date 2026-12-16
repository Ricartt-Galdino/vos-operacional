(() => {
  const gangLabel=gang=>window.vosGangLabel?.(gang)||`${Number(gang)||gang}° TERNO`;
  const $=id=>document.getElementById(id);
  const main=document.querySelector('main');
  const environment=document.querySelector('body>header>small');
  if(environment&&location.protocol==='https:')environment.textContent='● Online · dados neste navegador';
  const ships=document.createElement('section');ships.id='ships-view';ships.hidden=true;main.querySelector('footer').before(ships);
  const phraseElements=[$('accent-strip'),main.querySelector('.title'),main.querySelector('.phrase-panel'),$('phrase-side-tab')];
  const sideContext=document.createElement('div');sideContext.id='sidebar-context';document.querySelector('#main-sidebar nav').after(sideContext);
  const lastGangByShip=new Map();let activeContext=null;
  function renderShipShortcuts(fleet){
    if(!fleet){try{fleet=JSON.parse(localStorage.getItem('vos-auto-ships-v1'));}catch{}}
    sideContext.replaceChildren();const heading=document.createElement('small');heading.textContent='NAVIOS DA OPERAÇÃO';sideContext.append(heading);
    const activeShips=Array.isArray(fleet?.ships)?fleet.ships.slice(0,fleet.count):[];
    if(!activeShips.length){const empty=document.createElement('span');empty.textContent='Cadastre os navios para começar';sideContext.append(empty);return;}
    activeShips.map((ship,index)=>({ship,index}))
      .sort((a,b)=>Number(b.ship.berth||-1)-Number(a.ship.berth||-1))
      .forEach(({ship,index})=>{
      const card=document.createElement('div');card.className='sidebar-ship';card.dataset.shipId=ship.id;const active=activeContext?.id===ship.id;card.classList.toggle('selected',active);
      const remembered=lastGangByShip.get(ship.id)||1;const gang=Math.min(remembered,ship.gangs);
      const open=(n)=>{if(!ship.name.trim()){show('ships');document.getElementById('ship-name-'+index)?.focus();return;}window.openGangPhrases({id:ship.id,name:ship.name.trim(),gang:n,equipment:ship.equipment?.[n-1]||''});};
      const button=document.createElement('button');button.className='sidebar-ship-open';const name=document.createElement('strong');name.textContent=ship.name.trim()||'Nome do navio '+(index+1);const hint=document.createElement('span');hint.className='sidebar-ship-status';hint.textContent=active?'Atual':'Abrir →';button.setAttribute('aria-label','Abrir '+(ship.name.trim()||'Navio '+(index+1))+' · '+gangLabel(gang));
      const berth=document.createElement('span');
      berth.className='sidebar-berth';
      berth.textContent=ship.berth?'BERÇO '+ship.berth:'Sem berço definido';
      button.setAttribute('aria-label',berth.textContent+' · '+button.getAttribute('aria-label'));
      button.append(berth,name,hint);button.addEventListener('click',()=>open(gang));card.append(button);
      const gangs=document.createElement('div');gangs.className='sidebar-gangs';
      for(let n=1;n<=ship.gangs;n++){
        const item=document.createElement('button');
        item.dataset.number=n;
        const title=document.createElement('span');title.textContent=gangLabel(n);
        const equipment=document.createElement('small');
        equipment.className='sidebar-equipment';
        equipment.textContent=ship.equipment?.[n-1]||'Sem equipamento';
        item.append(title,equipment);
        item.setAttribute('aria-label',(ship.name||'Navio '+(index+1))+' · '+gangLabel(n)+' · '+equipment.textContent);
        if(active&&activeContext.gang===n)item.setAttribute('aria-current','true');
        item.addEventListener('click',()=>open(n));gangs.append(item);
      }
      card.append(gangs);sideContext.append(card);
    });
  }
  window.addEventListener('vos-context',event=>{activeContext=event.detail;lastGangByShip.set(activeContext.id,activeContext.gang);renderShipShortcuts();});
  window.addEventListener('vos-fleet-updated',event=>renderShipShortcuts(event.detail));
  renderShipShortcuts();
  const mobile=()=>matchMedia('(max-width: 800px)').matches;
  function setMenu(open){document.body.classList.toggle('sidebar-open',open);$('nav-toggle').setAttribute('aria-expanded',String(open));$('main-sidebar').inert=!open;$('nav-backdrop').hidden=!(open&&mobile());}
  function show(view){if(view==='phrases'&&!window.getGangPhraseContext?.())view='ships';const phrases=view==='phrases';for(const element of phraseElements)element.hidden=!phrases;ships.hidden=view!=='ships';for(const [id,active] of [['nav-phrases',phrases],['nav-ships',view==='ships']]){$(id).classList.toggle('active',active);if(active)$(id).setAttribute('aria-current','page');else $(id).removeAttribute('aria-current');}if(mobile())setMenu(false);}
  $('nav-toggle').addEventListener('click',()=>setMenu(!document.body.classList.contains('sidebar-open')));
  $('nav-backdrop').addEventListener('click',()=>setMenu(false));
  $('nav-phrases').addEventListener('click',()=>{const context=window.getGangPhraseContext?.();if(!context){
    show('ships');
    const targets=[...document.querySelectorAll('.gang-row button')].filter(b=>b.closest('.ship-card').querySelector('input').value.trim());
    if(targets.length===1)targets[0].click();
    else if(targets.length){
      $('ships-view').querySelector('.subtitle').textContent='Escolha abaixo o navio e o terno para abrir o preenchimento.';
      targets[0].focus();
    }else {$('ship-name-0')?.focus();$('ship-name-0')?.reportValidity();}
    return;
  }if(context){let fleet;try{fleet=JSON.parse(localStorage.getItem('vos-auto-ships-v1'));}catch{}const ship=fleet?.ships?.slice(0,fleet.count).find(s=>s.id===context.id);if(!ship||!ship.name.trim()||context.gang>ship.gangs){show('ships');return;}window.setGangPhraseContext({...context,name:ship.name.trim(),equipment:ship.equipment?.[context.gang-1]||''});}show('phrases');});$('nav-ships').addEventListener('click',()=>show('ships'));
  document.addEventListener('keydown',event=>{if(event.key==='Escape'&&!document.querySelector('dialog[open]')&&document.body.classList.contains('sidebar-open')){setMenu(false);$('nav-toggle').focus();}});
  matchMedia('(max-width: 800px)').addEventListener('change',()=>setMenu(!mobile()));
  window.showVosView=show;
  window.openGangPhrases=info=>{if(typeof window.setGangPhraseContext!=='function')return;window.setGangPhraseContext(info);show('phrases');window.scrollTo({top:0});};
  setMenu(!mobile());
  show('ships');
})();

