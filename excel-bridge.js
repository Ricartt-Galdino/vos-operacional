(() => {
  const button = document.getElementById('nav-excel');
  if (!button) return;
  const dialog = document.createElement('dialog');
  dialog.id = 'excel-bridge-dialog';
  dialog.className = 'rates-dialog excel-bridge-dialog';
  dialog.innerHTML = `<form method="dialog">
    <div class="rates-header"><div><h2>Enviar para o Excel</h2><p>Será criada uma cópia do arquivo. O original não será alterado.</p></div><button class="rates-close" value="cancel" aria-label="Fechar">×</button></div>
    <div class="rates-content excel-bridge-content">
      <p class="bridge-help">Modelo padrão: <strong>VOS - BASE 4.0.xlsm</strong></p>
      <label class="bridge-label" for="excel-ship">Navio para preencher</label>
      <select id="excel-ship" class="bridge-path"></select>
      <p class="bridge-help">Envia os seis horários da escala para K19:AE24 e as frases para AO19:AO24, em cada aba de terno.</p>
      <p class="bridge-help">A ponte local precisa estar ativa em <code>http://127.0.0.1:4174</code>.</p>
      <div class="bridge-status" role="status" aria-live="polite"></div>
    </div>
    <footer class="rates-actions"><button value="cancel">Cancelar</button><button class="primary" id="excel-bridge-send" value="default">Escolher pasta e salvar</button></footer>
  </form>`;
  document.body.append(dialog);
  const status = dialog.querySelector('.bridge-status');
  const send = dialog.querySelector('#excel-bridge-send');
  const shipSelect = dialog.querySelector('#excel-ship');
  let availableShips = [];
  button.addEventListener('click', () => {
    status.textContent = '';
    try { const fleet=JSON.parse(localStorage.getItem('vos-auto-ships-v1') || '{}'); availableShips=(fleet.ships || []).slice(0,fleet.count || 0).filter(s=>String(s.name||'').trim()); } catch { availableShips=[]; }
    shipSelect.replaceChildren();
    for (const ship of availableShips) { const option=document.createElement('option'); option.value=ship.id; option.textContent=ship.name; shipSelect.append(option); }
    const current=window.getGangPhraseContext?.(); if(current && availableShips.some(s=>s.id===current.id)) shipSelect.value=current.id;
    dialog.showModal(); shipSelect.focus();
  });
  send.addEventListener('click', async event => {
    event.preventDefault();
    const ship = availableShips.find(item=>item.id===shipSelect.value) || {};
    const berth = String(ship.berth || '').trim();
    const pier = /^(?:JBS\s*)?0*([1-4])$/i.exec(berth);
    const vessel = { vesselName: ship.name || '', pier: pier ? `JBS ${pier[1]}` : berth, berthingSide: ship.side || '', loa: ship.loa || '' };
    if (!vessel.vesselName) { status.textContent = 'Cadastre ou selecione um navio antes de enviar.'; return; }
    const context=window.getGangPhraseContext?.();
    if (!context || context.id!==ship.id) { status.textContent='Abra um terno deste navio e selecione a escala e a hora antes de enviar.'; return; }
    const gangs=window.getShipShiftExport?.(ship);
    if (!gangs || gangs.some(g=>g.invalid.length)) { status.textContent='Confira os valores inválidos na linha para Excel antes de enviar.'; return; }
    if (!gangs.some(g=>g.rows.some(row=>Object.keys(row).length) || g.phrases.some(p=>p.trim()))) { status.textContent='Não há dados preenchidos nesta escala.'; return; }
    const payload = { vessel, gangs };
    status.textContent = 'Escolha a pasta na janela que abriu…'; send.disabled = true;
    try {
      const response = await fetch('http://127.0.0.1:4174/api/write', { method: 'POST', headers: {'Content-Type':'application/json'}, body: JSON.stringify(payload) });
      const result = await response.json();
      if (result.cancelled) { status.textContent = 'Escolha de pasta cancelada.'; return; }
      if (!response.ok || !result.ok) throw new Error(result.error || 'Não foi possível gravar o arquivo.');
      status.textContent = `Cópia criada: ${result.output}`;
    } catch (error) {
      status.textContent = error instanceof TypeError ? 'Ponte local indisponível. Abra o arquivo “iniciar-ponte-excel.bat” e tente novamente.' : error.message;
    }
    finally { send.disabled = false; }
  });
})();
