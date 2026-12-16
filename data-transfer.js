(() => {
  const nav=document.querySelector('.sidebar-nav-settings');
  if(!nav)return;
  const button=document.createElement('button');
  button.type='button';button.className='nav-item';button.textContent='Meus dados';
  button.setAttribute('aria-haspopup','dialog');nav.append(button);
  const dialog=document.createElement('dialog');dialog.className='rates-dialog';
  dialog.setAttribute('aria-labelledby','transfer-title');
  dialog.innerHTML=`<form method="dialog"><div class="rates-header"><div><h2 id="transfer-title">Meus dados</h2><p>Leve seus registros para outro navegador ou para a versão online.</p></div><button class="rates-close" aria-label="Fechar">×</button></div><div class="rates-content"><p>Os dados ficam salvos neste navegador. Exporte uma cópia e importe no novo endereço para continuar.</p><button type="button" data-export>Exportar dados</button> <button type="button" data-import>Escolher arquivo de dados</button><input type="file" accept=".json,application/json" hidden><p role="status" aria-live="polite"></p><button type="button" data-confirm hidden>Substituir dados deste navegador</button></div><footer class="rates-actions"><button>Fechar</button></footer></form>`;
  document.body.append(dialog);
  const status=dialog.querySelector('[role=status]'),confirm=dialog.querySelector('[data-confirm]');let pending=null;
  button.onclick=()=>{pending=null;confirm.hidden=true;status.textContent='';dialog.showModal();};
  dialog.querySelector('[data-export]').onclick=()=>{
    const data={};for(let i=0;i<localStorage.length;i++){const key=localStorage.key(i);if(key.startsWith('vos-'))data[key]=localStorage.getItem(key);}
    const blob=new Blob([JSON.stringify({format:'vos-backup-v1',data},null,2)],{type:'application/json'});
    const url=URL.createObjectURL(blob),link=document.createElement('a');link.href=url;link.download='VOS-dados-'+new Date().toISOString().slice(0,10)+'.json';link.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
    status.textContent='Cópia exportada. Importe esse arquivo no outro endereço.';
  };
  const fileInput=dialog.querySelector('input');
  dialog.querySelector('[data-import]').onclick=()=>{fileInput.value='';fileInput.click();};
  fileInput.onchange=async()=>{
    pending=null;confirm.hidden=true;
    try{
      const file=fileInput.files[0];if(!file)return;
      if(file.size>10000000)throw new Error('Arquivo muito grande.');
      const backup=JSON.parse(await file.text());
      if(backup.format!=='vos-backup-v1'||!backup.data||Array.isArray(backup.data)||typeof backup.data!=='object'||Object.entries(backup.data).some(([key,value])=>!key.startsWith('vos-')||typeof value!=='string'))throw new Error('Selecione uma cópia exportada pelo VOS.');
      pending=backup.data;status.textContent='Arquivo pronto. A importação substituirá os registros do VOS salvos neste navegador.';confirm.hidden=false;
    }catch(error){status.textContent=error.message;}
  };
  confirm.onclick=()=>{
    if(!pending)return;
    const previous={};for(let i=0;i<localStorage.length;i++){const key=localStorage.key(i);if(key.startsWith('vos-'))previous[key]=localStorage.getItem(key);}
    try{Object.keys(previous).forEach(key=>localStorage.removeItem(key));Object.entries(pending).forEach(([key,value])=>localStorage.setItem(key,value));location.reload();}
    catch(error){Object.keys(pending).forEach(key=>localStorage.removeItem(key));Object.entries(previous).forEach(([key,value])=>localStorage.setItem(key,value));status.textContent='Não foi possível importar: '+error.message;}
  };
  if(location.protocol==='https:')document.querySelector('body>header>small').textContent='● Online · dados neste navegador';
})();
