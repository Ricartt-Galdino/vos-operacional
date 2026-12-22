(()=>{
  'use strict';
  const A=window.vosAnalysis,{el,btn,notify}=window.vosAssistant;
  const key=id=>'vos-crane-work-v1:'+id;
  function read(id){try{return JSON.parse(localStorage.getItem(key(id))||'[]');}catch{return [];}}
  const sum=(g,kind)=>g.rows.reduce((n,r)=>n+(!kind||r.op===kind?Number(r.twenty)+Number(r.forty):0),0);
  const blank=()=>({label:'',equipment:'',expected:'',rows:[]});
  const digits=t=>String(t||'').toUpperCase().replace(/[OQ]/g,'0').replace(/[IL|]/g,'1').replace(/Z/g,'2').replace(/S/g,'5').replace(/G/g,'6').replace(/[B&]/g,'8');
  function parse(text,ids=[]){
    const groups=[],skipped=[];
    let group;
    for(const raw of text.split(/\r?\n/)){
      const line=raw.trim().toUpperCase().replace(/[×✕]/g,'X');
      if(!line)continue;
      const header=/(\d{1,5})\s*M[O0]VE[S5]?/.exec(line);
      if(header){
        const prefix=line.slice(0,header.index);
        const label=prefix.match(/\b((?:STS|MHC|QC)\s*\d+|\d{3,6})\b/)?.[1]||'';
        group={...blank(),label,expected:header[1]};
        groups.push(group);continue;
      }
      const parts=/([0-9OGILZSB]{1,3}\s*[AB48]?)\s*(D[I1L]S[C(]H?|DSCH|L[O0]AD)\b/.exec(line);
      if(!parts){
        if(/(?:DISCH|LOAD|\d\s*X\s*[24]0)/.test(line))skipped.push(raw);
        continue;
      }
      if(!group){group=blank();groups.push(group);}
      const slot=parts[1].replace(/\s/g,'');
      const suffix=/[AB]$/.test(slot)?slot.at(-1):slot.length===3?({'8':'B','4':'A'}[slot.at(-1)]||''):'';
      const bay=digits(suffix?slot.slice(0,-1):slot);
      const tail=line.slice(parts.index+parts[0].length);
      const counts={20:0,40:0};
      const plain=tail.replace(/\([^)]*\)/g,' ');
      for(const m of plain.matchAll(/([0-9OQIL|ZSG&B]+)\s*X\s*([24])[O0]/g))counts[m[2]+'0']+=Number(digits(m[1]));
      const detail=(pattern)=>digits(tail.match(pattern)?.[1]);
      group.rows.push({slot:bay+suffix,op:parts[2][0]==='D'?'DISCH':'LOAD',
        twenty:counts[20]||'',forty:counts[40]||'',
        twin:detail(/2\s*X\s*([0-9OILSG&B]+)\s*TW[I1L]N/),
        empty:detail(/([0-9OILSG&B]+)\s*X\s*MTY/),reefer:detail(/([0-9OILSG&B]+)\s*X\s*RFR/),raw});
    }
    if(ids.length===groups.length)groups.forEach((g,i)=>{if(!g.label)g.label=ids[i];});
    return {groups,skipped};
  }
  function byCrane(id,eq){
    if(!eq)return;
    const group=read(id).find(g=>g.equipment===eq);
    if(!group)return;
    const resolve=A.bayFor(id),route=[],bays={};
    for(const r of group.rows){
      const source=r.slot.replace(/[AB]$/,''),bay=resolve(source).padStart(2,'0');
      const b=bays[bay]??={sources:[],LOAD:0,DISCH:0};
      if(!b.sources.includes(source))b.sources.push(source);
      b[r.op]+=Number(r.twenty)+Number(r.forty);
      if(route.at(-1)!==bay)route.push(bay);
    }
    return {label:group.label,route,bays};
  }
  function prepareImage(img){
    const source=document.createElement('canvas'),w=source.width=img.width,h=source.height=img.height;
    const g=source.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,w,h);g.drawImage(img,0,0);
    const raw=g.getImageData(0,0,w,h),px=raw.data,bands=[];
    // Locate colored equipment labels on the left. Some N4 palettes use white type.
    for(let y=0;y<h;y++){
      let count=0,x0=w,x1=0,total=0;
      for(let x=0;x<w*.32;x++){
        const i=4*(y*w+x),a=px[i],b=px[i+1],c=px[i+2];
        if(Math.max(a,b,c)-Math.min(a,b,c)>80){x0=Math.min(x0,x);x1=x;count++;total+=a*.3+b*.59+c*.11;}
      }
      if(count<18)continue;
      let band=bands.at(-1);
      if(!band||band.end<y-2){band={first:y,x0,x1,brightness:[]};bands.push(band);}
      if(x1-x0>=band.x1-band.x0){band.x0=x0;band.x1=x1;}
      band.brightness.push(total/count);
      band.end=y;
    }
    for(const b of bands.filter(b=>b.end-b.first>9)){
      b.light=b.brightness.sort((a,b)=>a-b)[Math.floor(b.brightness.length/2)]>131;
      for(let y=b.first;y<=b.end;y++)for(let x=b.x0;x<=b.x1;x++){
        const i=4*(y*w+x),v=px[i]*.3+px[i+1]*.59+px[i+2]*.11;
        const ink=b.light?v<102:v>165;
        px[i]=px[i+1]=px[i+2]=ink?0:255;
      }
    }
    for(let y=0;y<h;y++){
      let dark=0;
      for(let x=0;x<w;x++)if(px[4*(y*w+x)+1]<150)dark++;
      if(dark>w*.6)px.fill(255,y*w*4,(y+1)*w*4);
    }
    g.putImageData(raw,0,0);
    const scale=Math.min(3,3100/w,3800/h);
    const c=document.createElement('canvas');c.width=Math.round(w*scale);c.height=Math.round(h*scale);
    const ctx=c.getContext('2d');ctx.imageSmoothingQuality='medium';ctx.drawImage(source,0,0,c.width,c.height);
    return c;
  }
  let loading;
  function loadOCR(){
    if(!loading)loading=new Promise((ok,fail)=>{
      const script=el('script');script.src='cwl-ocr.js';
      script.onload=ok;script.onerror=()=>{loading=null;fail(Error('Leitor local indisponível. Cole o texto ou preencha a lista manualmente.'));};
      document.head.append(script);
    });
    return loading;
  }
  async function recognize(img,report,signal){
    await loadOCR();
    if(signal.aborted)return;
    const source=prepareImage(img);
    const {worker,eng}=window.vosOCRAssets;
    // Only the embedded model is available in this worker. No remote OCR or downloads.
    const model='self.fetch=async url=>{if(!url.endsWith("/eng.traineddata.gz"))throw Error("offline");return new Response(Uint8Array.from(atob("'+eng+'"),s=>s.charCodeAt(0)))};\n';
    const path=URL.createObjectURL(new Blob([model,worker],{type:'text/javascript'}));
    let task,timer;
    const stop=new Promise((_,reject)=>{
      const abort=()=>reject(Error('Leitura interrompida. Tente recortar a lista ou cole o texto.'));
      timer=setTimeout(abort,65000);signal.addEventListener('abort',abort,{once:true});
    });
    try{
      const run=async()=>{
        task=await window.Tesseract.createWorker('eng',1,{workerPath:path,workerBlobURL:false,cacheMethod:'none',
          langPath:'./ocr',logger:m=>{if(m.status==='recognizing text')report('Lendo o print · '+Math.round(m.progress*100)+'%');},
          errorHandler:()=>report('Falha na leitura do print.')});
        if(signal.aborted){task.terminate();return;}
        await task.setParameters({tessedit_pageseg_mode:'6',preserve_interword_spaces:'1',user_defined_dpi:'300'});
        return (await task.recognize(source)).data.text;
      };
      return await Promise.race([run(),stop]);
    }finally{clearTimeout(timer);task?.terminate();URL.revokeObjectURL(path);}
  }
  const dialog=el('dialog','','cwl-dialog');dialog.setAttribute('aria-label','Crane Work List');document.body.append(dialog);
  function mount(root){
    const id=root.dataset.cpd,groups=read(id);
    const toggle=btn(groups.length?'Crane Work List · '+groups.length:'Colar Crane Work List',()=>open(id),'cwl-open');
    root.querySelector('.cpd-actions').insertBefore(toggle,root.querySelector('.cpd-actions details, .cpd-edit-groups'));
    if(groups.length){
      const line=el('div','','cwl-plan');
      for(const g of groups){
        const n=el('span');n.append(el('strong',g.label+' · '+(g.equipment||'Sem vínculo')),document.createTextNode('   '+sum(g,'LOAD')+' cargas · '+sum(g,'DISCH')+' descargas'));
        line.append(n);
      }
      root.append(line);
    }
  }
  function open(id){
    const ship=A.fleet().find(s=>s.id===id);
    if(!ship)return;
    const original=localStorage.getItem(key(id)),groups=read(id);
    const head=el('div','','cw-head'),name=el('div');
    name.append(el('small',ship.name+' · PLANEJAMENTO'),el('h2','Crane Work List'));
    head.append(name,btn('×',()=>dialog.close(),'cw-close'));head.lastChild.setAttribute('aria-label','Fechar');
    const body=el('div','','cw-body'),drop=el('div','','cw-drop'),file=el('input'),message=el('div','','cw-message');
    message.setAttribute('role','status');drop.tabIndex=0;
    file.type='file';file.accept='image/png,image/jpeg,image/webp';file.hidden=true;
    const lead=el('div');lead.append(el('strong','Cole o print com Ctrl + V'),el('small','Ou arraste uma imagem da lista aberta. Leitura local, sem envio do print.'));
    const openFile=btn('Escolher imagem',()=>file.click());
    drop.append(lead,file,openFile);
    const textOption=el('details','','cw-text'),paste=el('textarea');
    paste.placeholder='Cole aqui as linhas copiadas do N4';paste.setAttribute('aria-label','Texto da lista');
    textOption.append(el('summary','Usar texto da lista'),paste,btn('Ler texto',()=>ingest(paste.value)));
    const layout=el('div','','cw-layout'),source=el('div','','cw-source'),images=el('div','','cw-images'),editor=el('div','','cw-editor');
    source.hidden=true;source.append(el('strong','Print original'),images);layout.append(source,editor);
    const manual=btn('+ Lista manual',()=>{groups.push({...blank(),rows:[newRow()]});render();editor.lastChild.scrollIntoView?.({block:'nearest'});});
    body.append(drop,textOption,message,layout,manual);
    const foot=el('div','','cw-foot'),status=el('span'),save=btn('Salvar planejamento',commit,'cw-save'),review=el('input');
    review.type='checkbox';status.setAttribute('role','status');
    const label=el('label');label.append(review,document.createTextNode(' Conferi as listas deste navio'));
    foot.append(status,label,btn('Cancelar',()=>dialog.close()),save);
    dialog.replaceChildren(head,body,foot);
    const urls=[],controller=new AbortController();
    let busy=false;
    dialog.addEventListener('close',()=>{
      controller.abort();urls.forEach(u=>URL.revokeObjectURL(u));
      dialog.onpaste=null;dialog.replaceChildren();
    },{once:true});
    const newRow=()=>({slot:'',op:'LOAD',twenty:'',forty:'',twin:'',empty:'',reefer:''});
    function update(){
      const codes=new Set(),equipment=new Set();
      let issue='';
      for(const g of groups){
        const code=g.label.trim().toUpperCase(),total=sum(g);
        const invalid=g.rows.some(r=>!/^\d{1,3}[AB]?$/i.test(r.slot)||!['LOAD','DISCH'].includes(r.op)||
          ['twenty','forty','twin','empty','reefer'].some(k=>!/^\d{0,4}$/.test(r[k]))||
          !(+r.twenty + +r.forty)||2*r.twin>+r.twenty||+r.empty>+r.twenty + +r.forty||+r.reefer>+r.twenty + +r.forty);
        const warning=!code?'Informe o código da lista.':codes.has(code)?'Código repetido. Confira os prints.':
          g.equipment&&equipment.has(g.equipment)?'Equipamento já vinculado a outra lista.':
          !g.rows.length||invalid?'Confira a bay e as quantidades.':!Number(g.expected)?'Informe o total do cabeçalho.':
          total!==+g.expected?'Soma diferente do cabeçalho.':'';
        codes.add(code);if(g.equipment)equipment.add(g.equipment);
        const check=g.section.querySelector('.cw-check');
        check.classList.toggle('is-error',!!warning);
        check.textContent=total+' / '+(g.expected||'—')+' mov. · Carga '+sum(g,'LOAD')+' · Descarga '+sum(g,'DISCH')+(warning?' · '+warning:' · ✓ Total confere');
        if(warning)issue||='Confira a lista '+(code||'sem código')+'.';
      }
      status.textContent=issue||(!groups.length?(original?'O planejamento será removido.':'Aguardando lista'):'Somente planejamento');
      save.textContent=groups.length?'Salvar planejamento':'Salvar alterações';
      save.disabled=busy||!!issue||(!groups.length&&!original)||!review.checked;
      return !save.disabled;
    }
    function edit(obj,k,title,type,opts){
      const n=el(opts?'select':'input');
      n.setAttribute('aria-label',title);n.dataset.cw=k;
      if(opts)for(const [v,l] of opts)n.add(new Option(l,v));
      else{n.type='text';n.maxLength=type==='number'?5:16;if(type==='number')n.inputMode='numeric';}
      n.value=obj[k];
      n[opts?'onchange':'oninput']=()=>{obj[k]=n.value.trim().toUpperCase();review.checked=false;update();};
      return n;
    }
    function render(){
      editor.replaceChildren();review.checked=false;
      for(const g of groups){
        const section=el('section','','cw-card'),bar=el('div','','cw-bar');
        g.section=section;
        const equipment=[['','Vincular depois'],...window.vosExcel.equipmentOptions.filter(Boolean).map(n=>[n,n])];
        for(const [name,k,opts] of [['Lista N4','label'],['Equipamento','equipment',equipment],['Mov. previstos','expected']]){
          const l=el('label',name);l.append(edit(g,k,name,k==='expected'?'number':'text',opts));bar.append(l);
        }
        bar.append(btn('Excluir lista',()=>{groups.splice(groups.indexOf(g),1);render();},'cw-delete'));
        const wrap=el('div','','cw-table'),table=el('table'),header=table.createTHead().insertRow();
        const cols=[['Bay','slot'],['Operação','op'],['20 pés','twenty'],['40 pés','forty'],['Twins','twin'],['Vazios','empty'],['Reefer','reefer']];
        for(const [title] of cols)header.append(el('th',title));header.append(el('th'));
        const tbody=table.createTBody();
        g.rows.forEach((r,i)=>{
          const line=tbody.insertRow();line.title=r.raw||'';
          for(const [title,k] of cols){
            const opts=k==='op'?[['LOAD','Carga'],['DISCH','Descarga']]:null;
            line.insertCell().append(edit(r,k,title+' · linha '+(i+1),k==='slot'?'text':'number',opts));
          }
          const del=btn('×',()=>{g.rows.splice(i,1);render();},'cw-delete');del.setAttribute('aria-label','Excluir linha '+(i+1));
          line.insertCell().append(del);
        });
        wrap.append(table);
        section.append(bar,el('div','','cw-check'),wrap,btn('+ Linha',()=>{g.rows.push(newRow());render();g.section.querySelector('tbody tr:last-child input').focus();},'cw-add'));
        editor.append(section);
      }
      if(groups.length)editor.append(el('small','Twins são pares de 20 pés já incluídos no total. As letras A e B são mantidas como aparecem no N4.'));
      update();
    }
    review.onchange=update;
    function ingest(text){
      if(!text?.trim()){message.textContent='Cole o texto do N4 ou selecione um print.';return;}
      paste.value=text;
      const result=parse(text);
      if(!result.groups.length){
        textOption.open=true;
        message.textContent='Não identifiquei a lista. Recorte o print com o cabeçalho e as linhas ou corrija o texto.';
        return;
      }
      textOption.open=false;
      const repeat=result.groups.some(g=>g.label&&groups.some(x=>x.label===g.label));
      function append(replace){
        for(const g of result.groups){
          const existing=replace&&g.label?groups.find(x=>x.label===g.label):null;
          if(existing)Object.assign(existing,{...g,equipment:existing.equipment});
          else groups.push(g);
        }
        message.textContent='Confira o código, as bays e os totais antes de salvar.'+(result.skipped.length?' Linhas não reconhecidas: '+result.skipped.join(' / '):'');
        render();
      }
      if(repeat){
        review.checked=false;update();
        message.replaceChildren(el('span','Já existe uma lista com esse código. '),
          btn('Substituir listas repetidas',()=>append(true)),btn('Cancelar leitura',()=>{message.textContent='Listas anteriores mantidas.';}));
      }else append(false);
    }
    async function receive(blob){
      if(!blob||busy)return;
      if(!['image/png','image/jpeg','image/webp'].includes(blob.type)){message.textContent='Escolha uma imagem PNG, JPG ou WebP.';return;}
      busy=true;review.checked=false;openFile.disabled=true;update();
      const report=t=>{message.textContent=t;};
      report('Preparando leitura local…');
      try{
        const img=el('img'),url=URL.createObjectURL(blob);urls.push(url);
        img.alt='Print da Crane Work List';img.src=url;await img.decode();
        if(controller.signal.aborted)return;
        if(img.naturalWidth*img.naturalHeight>24000000)throw Error('Recorte a área da lista para reduzir a imagem.');
        const copy=img.cloneNode();copy.title='Clique para ampliar';copy.onclick=()=>copy.classList.toggle('cw-zoom');
        images.prepend(copy);source.hidden=false;
        const text=await recognize(img,report,controller.signal);
        if(!controller.signal.aborted)ingest(text);
      }catch(e){report(e.message||'Não consegui ler a imagem. Tente outro print ou cole o texto.');}
      finally{busy=false;openFile.disabled=false;update();}
    }
    file.onchange=()=>{receive(file.files[0]);file.value='';};
    drop.ondragover=e=>{e.preventDefault();drop.classList.add('cw-over');};
    drop.ondragleave=()=>drop.classList.remove('cw-over');
    drop.ondrop=e=>{e.preventDefault();drop.classList.remove('cw-over');receive(e.dataTransfer.files[0]);};
    dialog.onpaste=e=>{
      const blob=[...e.clipboardData.items].find(item=>item.type.startsWith('image/'))?.getAsFile();
      if(blob){e.preventDefault();receive(blob);return;}
      if(e.target.matches('input,textarea,select'))return;
      const text=e.clipboardData.getData('text/plain');
      if(text&&!busy){e.preventDefault();ingest(text);}
    };
    function commit(){
      if(!update())return;
      const current=A.fleet().find(s=>s.id===id);
      if(current?.name!==ship.name||localStorage.getItem(key(id))!==original){
        status.textContent='O navio ou a lista mudou. Abra novamente.';return;
      }
      const clean=groups.map(({label,equipment,expected,rows})=>({label,equipment,expected,rows:rows.map(({raw,...row})=>row)}));
      try{
        if(clean.length)localStorage.setItem(key(id),JSON.stringify(clean));else localStorage.removeItem(key(id));
      }catch{status.textContent='Sem espaço para salvar.';return;}
      dialog.close();
      for(const root of document.querySelectorAll('[data-cpd]'))if(root.dataset.cpd===id)window.vosPlan.mount(root);
      window.vosAssistant.refresh();
      notify(ship.name+(clean.length?' · Planejamento salvo':' · Listas removidas'));
    }
    render();dialog.showModal();drop.focus();
  }
  window.vosWorkList={mount,parse,byCrane,open};
  document.querySelectorAll('[data-cpd]').forEach(mount);
})();

