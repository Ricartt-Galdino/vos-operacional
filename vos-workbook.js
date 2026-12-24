// Read only the VOS workbook parts needed for a shift handoff. No macros or links.
(() => {
  'use strict';
  const fail=message=>{throw new Error(message);};
  const bad=()=>fail('Arquivo incompleto ou incompatível. Salve uma cópia no Excel em .xlsm ou .xlsx e tente novamente.');
  const table=Uint32Array.from({length:256},(_,i)=>{
    for(let j=0;j<8;j++)i=(i>>>1)^((i&1)?0xedb88320:0);
    return i;
  });
  async function archive(file){
    if(!/\.(xlsx|xlsm)$/i.test(file.name))fail('Selecione um arquivo VOS em .xlsm ou .xlsx.');
    if(file.size>40*1024*1024)fail('O arquivo excede o limite de 40 MB.');
    const bytes=new Uint8Array(await file.arrayBuffer()),view=new DataView(bytes.buffer);
    const u16=i=>view.getUint16(i,true),u32=i=>view.getUint32(i,true);
    const decode=b=>new TextDecoder('utf-8',{fatal:true}).decode(b);
    let end=bytes.length-22;
    while(end>=Math.max(0,bytes.length-65557)&&u32(end)!==0x06054b50)end--;
    if(end<Math.max(0,bytes.length-65557)||u16(end+10)>5000)bad();
    const files=new Map();
    let p=u32(end+16),remaining=50*1024*1024;
    for(let i=0;i<u16(end+10);i++){
      if(u32(p)!==0x02014b50)bad();
      const length=u16(p+28),path=decode(bytes.subarray(p+46,p+46+length));
      if(files.has(path))bad();
      files.set(path,p);
      p+=46+length+u16(p+30)+u16(p+32);
    }
    async function xml(path,withSource=false){
      const pos=files.get(path);
      if(pos===undefined)bad();
      const offset=u32(pos+42),size=u32(pos+24),method=u16(pos+10);
      remaining-=size;
      if(remaining<0||size>12*1024*1024||u32(offset)!==0x04034b50||(u16(pos+8)&1))bad();
      const start=offset+30+u16(offset+26)+u16(offset+28);
      const compressed=bytes.subarray(start,start+u32(pos+20));
      let data=compressed;
      if(method===8){
        let stream;
        try{stream=new DecompressionStream('deflate-raw');}
        catch{fail('Abra o site em uma versão recente do Edge ou Chrome para importar o Excel.');}
        const reader=new Blob([compressed]).stream().pipeThrough(stream).getReader();
        data=new Uint8Array(size);
        let n=0;
        while(true){
          const {value,done}=await reader.read();if(done)break;
          if(n+value.length>size){await reader.cancel();bad();}
          data.set(value,n);n+=value.length;
        }
        if(n!==size)bad();
      }else if(method!==0||data.length!==size)bad();
      let crc=-1;
      for(const byte of data)crc=table[(crc^byte)&255]^(crc>>>8);
      if((~crc>>>0)!==u32(pos+16))bad();
      const raw=decode(data);
      if(/<!DOCTYPE|<!ENTITY/i.test(raw))bad();
      const doc=new DOMParser().parseFromString(raw,'application/xml');
      if(doc.getElementsByTagName('parsererror').length)bad();
      return withSource?{doc,raw}:doc;
    }
    // Copy local ZIP records verbatim except the XML parts explicitly edited.
    // Rebuild their directory offsets without converting or running any VBA.
    async function rewrite(changes){
      if(u16(end+4)||u16(end+6)||p!==end||u32(end+12)+u32(end+16)!==end)bad();
      const entries=[...files].map(([path,pos])=>({path,pos,start:u32(pos+42)})).sort((a,b)=>a.start-b.start);
      const chunks=[],directory=[];
      let offset=0;
      for(const [i,{path,pos,start}] of entries.entries()){
        const next=entries[i+1]?.start??u32(end+16);
        if(next<=start||u32(start)!==0x04034b50||u16(pos+8)&1||u32(pos+24)===0xffffffff)bad();
        const headEnd=start+30+u16(start+26)+u16(start+28);
        if(headEnd+u32(pos+20)>next||decode(bytes.subarray(start+30,start+30+u16(start+26)))!==path)bad();
        const central=bytes.slice(pos,pos+46+u16(pos+28)+u16(pos+30)+u16(pos+32));
        const dir=new DataView(central.buffer);
        dir.setUint32(42,offset,true);
        directory.push(central);
        if(!changes.has(path)){
          chunks.push(bytes.subarray(start,next));offset+=next-start;continue;
        }
        const data=new TextEncoder().encode(changes.get(path));
        const packed=new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer());
        let crc=-1;
        for(const byte of data)crc=table[(crc^byte)&255]^(crc>>>8);
        const header=bytes.slice(start,headEnd),local=new DataView(header.buffer);
        for(const [v,b] of [[local,6],[dir,8]]){
          v.setUint16(b,v.getUint16(b,true)&~8,true);
          v.setUint16(b+2,8,true);v.setUint32(b+8,~crc,true);
          v.setUint32(b+12,packed.length,true);v.setUint32(b+16,data.length,true);
        }
        chunks.push(header,packed);offset+=header.length+packed.length;
      }
      const tail=bytes.slice(end);
      new DataView(tail.buffer).setUint32(16,offset,true);
      return new Blob([...chunks,...directory,tail],{type:'application/vnd.ms-excel.sheet.macroEnabled.12'});
    }
    return {xml,files,rewrite};
  }
  const nodes=(doc,tag)=>Array.from(doc.getElementsByTagNameNS('*',tag));
  const rich=node=>nodes(node,'t').filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join('').replace(/_x000[Dd]_/g,'\r');
  const str=v=>String(v??'').trim();
  function cells(doc,strings){
    const result=Object.create(null),errors=new Set();
    for(const row of nodes(doc,'row')){
      const number=+row.getAttribute('r');
      if(number>318)continue;
      for(const c of row.children){
        if(c.localName!=='c')continue;
        const addr=c.getAttribute('r'),type=c.getAttribute('t')||'n';
        if(number>159&&addr!=='I'+number&&addr!=='AH'+number)continue;
        if(!/^[A-Z]{1,2}\d{1,3}$/.test(addr))continue;
        const raw=nodes(c,'v')[0]?.textContent;
        if(type==='inlineStr')result[addr]=rich(c);
        else if(type==='e'||(raw==null&&nodes(c,'f').length))errors.add(addr);
        else if(raw!=null&&raw!==''){
          if(type==='s'&&!(Number.isInteger(+raw)&&strings[+raw]!==undefined))bad();
          result[addr]=type==='s'?strings[+raw]:type==='n'?Number(raw):raw;
        }
      }
    }
    return {result,errors};
  }
  const day=86400000,hour=3600000;
  function timestamp(value,epoch){
    if(typeof value==='number'&&value>=25000&&value<110000)return epoch+Math.round(value*day);
    const v=str(value).replace(/^(\d\d)\/(\d\d)\/(\d{4})/,'$3-$2-$1');
    if(!/^\d{4}-\d\d-\d\d(?:[T ]\d\d:\d\d(?::\d\d(?:\.\d+)?)?)?$/.test(v))return;
    const t=Date.parse(v.replace(' ','T')+(v.length===10?'T00:00':'')+'Z');
    if(Number.isFinite(t))return t;
  }
  function firstDate(time,shift,block=0){
    if(time==null||!shift)return '';
    const reference=time-block*6*hour;
    return new Date(reference-(new Date(reference).getUTCHours()<shift?day:0)).toISOString().slice(0,10);
  }
  const cols='K L M N O P Q T U V W X Y Z AA AB AC AD AE'.split(' ');
  const codes='LOAD DISCH GBM HCM HCT HLL HLT CMO HSC CBR WCH WCY WCB SFT WTH JDL UNS WR OTH'.split(' ');
  function convert(code,value){
    const text=str(value);
    if(['LOAD','DISCH','GBM','HCM','HLL'].includes(code))return /^\d+$/.test(text)&&Number.isSafeInteger(+text)?String(+text):null;
    let minutes;
    if(typeof value==='number')minutes=Math.round(value*1440);
    else{
      const match=/^(\d+):([0-5]\d)(?::([0-5]\d))?$/.exec(text);
      minutes=match?60*Number(match[1])+Number(match[2])+Math.round(Number(match[3]||0)/60):/^\d+$/.test(text)?Number(text):NaN;
    }
    return Number.isSafeInteger(minutes)&&minutes>=0&&minutes<=1440?window.vosExcel.format(minutes):null;
  }
  const crane=v=>str(v).toUpperCase().replace(/[\s-]/g,'').replace(/^(STS|MHC)(\d)$/,'$10$2');
  function parseGang({result:c,errors},gang,epoch,reference){
    for(const [index,col] of cols.entries())if(str(c[col+'14']).toUpperCase()!==codes[index])
      fail('Layout diferente da base VOS 4.0 no '+gang+'° terno. Confira a coluna '+col+' ('+codes[index]+').');
    const shift=Number(/^(\d{1,2})(?:\s*:?\s*00)?\s*[x×–-]/i.exec(str(c.D19))?.[1]||/^(\d{1,2})[x×]/i.exec(str(c.E19))?.[1]);
    const rows=[],notes=[];
    let lastEquipment='';
    for(let block=0;block<16;block++){
      for(let i=0;i<6;i++){
        const n=19+9*block+i,values={},issues=[];
        const primary=crane(c['H'+n]),second=crane(c['AJ'+n]);
        const valid=v=>v&&window.vosExcel.equipmentOptions.includes(v);
        if(primary)lastEquipment=valid(primary)?primary:'';
        const equipment=lastEquipment;
        const text=str(c['AO'+n]).replace(/\r\n?/g,'\n');
        for(const [index,col] of cols.entries()){
          const address=col+n,v=c[address];
          if(errors.has(address))issues.push(address+' sem resultado válido');
          if(!str(v))continue;
          const converted=convert(codes[index],v);
          if(converted===null)issues.push(address+' inválido ('+str(v).slice(0,30)+')');
          else values[codes[index]]=converted;
        }
        if(errors.has('AO'+n))issues.push('observação sem resultado válido');
        const invalid=issues.length>0;
        if(second){
          issues.push('troca dentro da hora para '+second+' — confira os totais e o equipamento seguinte');
          lastEquipment=valid(second)?second:'';
        }
        if(!text&&!Object.keys(values).length&&!second){
          if(issues.length)notes.push('Linha '+n+' · '+issues.join(', '));
          continue;
        }
        if(!equipment)issues.push(primary?'equipamento desconhecido '+primary:'sem equipamento identificado');
        const counts=window.vosRecords.summarizeOccurrences(text);
        if(counts.unknown||(+values.HCM||0)!==counts.opened+counts.closed)issues.push('confira as tampas e bays');
        if((+values.GBM||0)!==counts.gbm)issues.push('confira as gearboxes');
        if(text&&!Object.keys(counts.codes).length)issues.push('observação livre, confira o histórico');
        // AM already applies FIRST/LAST CNTR, crane continuity across gangs
        // and ENTROU/SAIU/TROCA. R (GUT) is a different deduction.
        const mph={outside:Math.round((Number(c['AM'+n])||0)*1440),
          load2:Number(c['AK'+n])||0,disch2:Number(c['AL'+n])||0};
        mph.driver=str(c['I'+n]);
        mph.first=timestamp(c.G7,epoch);
        mph.last=timestamp(c.G8,epoch);
        mph.change=str(c['AH'+n]);
        if(mph.change&&typeof c['AI'+n]==='number'){
          const offset=(Math.round(c['AI'+n]*1440)-(shift+block*6+i)*60+1440*5)%1440;
          if(offset<=60)mph.changeMinute=offset|| (mph.change==='ENTROU'?0:60);
        }
        if(c['G'+(19+block*9)]!=null)mph.requested=str(c['G'+(19+block*9)])==='REQUESTED';
        mph.gut=Math.round((Number(c['R'+n])||0)*1440);
        if(second&&str(c['AH'+n]).toUpperCase()==='TROCA'){
          mph.second=second;
          mph.share=c['AH'+(159+n)];
        }
        if(errors.has('I'+(159+n))||['AM','AK','AL'].some(col=>errors.has(col+n))){
          mph.error=true;
          issues.push('MPH indisponível · erro de fórmula no Excel');
        }
        rows.push({gang,block,hour:i,n,values,text,equipment,mph,after:valid(second)?second:'',issues,invalid});
      }
    }
    const start=[1,7,13,19].includes(shift)?shift:0;
    const first=timestamp(c.G7,epoch);
    return {gang,rows,notes,shift:start,date:firstDate(first??reference,start,first!=null?rows[0]?.block:0),fromGang:first!=null};
  }
  async function read(file,cpd=false){
    const {xml,files}=await archive(file);
    const wb=await xml('xl/workbook.xml'),rels=await xml('xl/_rels/workbook.xml.rels');
    const epoch=Date.parse(/^(1|true)$/i.test(nodes(wb,'workbookPr')[0]?.getAttribute('date1904'))?'1904-01-01T00:00Z':'1899-12-30T00:00Z');
    const links=new Map(nodes(rels,'Relationship').filter(n=>n.getAttribute('TargetMode')!=='External').map(n=>[n.getAttribute('Id'),n.getAttribute('Target')]));
    const sheets=new Map();
    for(const sheet of nodes(wb,'sheet')){
      const id=Array.from(sheet.attributes).find(a=>a.localName==='id')?.value;
      const target=links.get(id)||'';
      const path=target.startsWith('/')?target.slice(1):'xl/'+target;
      if(/^xl\/worksheets\/[\w.-]+\.xml$/.test(path))sheets.set(str(sheet.getAttribute('name')).replace(/\s/g,'').toUpperCase(),path);
    }
    if(!cpd&&(!sheets.has('1STGANG')||!sheets.has('OPERATIONALBREAKDOWN')))fail('Selecione o VOS com as abas OPERATIONAL BREAKDOWN e 1ST GANG.');
    const strings=files.has('xl/sharedStrings.xml')?nodes(await xml('xl/sharedStrings.xml'),'si').map(rich):[];
    if(cpd==='moves'){
      const tables=[];
      for(const [name,path] of sheets){
        const rows=[];
        for(const row of nodes(await xml(path),'row')){
          const data={};
          for(const cell of row.children){
            const col=/^[A-Z]+/.exec(cell.getAttribute('r')||'')?.[0];
            if(!col)continue;
            const type=cell.getAttribute('t'),value=nodes(cell,'v')[0]?.textContent;
            const text=str(type==='s'?strings[value]:type==='inlineStr'?rich(cell):value);
            if(text)data[col]=text;
          }
          if(Object.keys(data).length)rows.push(data);
        }
        if(rows.length>1)tables.push({name,rows,epoch});
      }
      return tables;
    }
    if(cpd){
      const records=[];
      for(const path of sheets.values()){
        let headers;
        for(const row of nodes(await xml(path),'row')){
          const cols={};
          for(const cell of row.children){
            const col=/^[A-Z]+/.exec(cell.getAttribute('r')||'')?.[0];
            if(!col)continue;
            const type=cell.getAttribute('t'),value=nodes(cell,'v')[0]?.textContent;
            cols[col]=str(type==='s'?strings[value]:type==='inlineStr'?rich(cell):value).toUpperCase();
          }
          if(Object.values(cols).includes('CATEGORY')&&Object.values(cols).includes('UNIT NBR')){
            headers=Object.fromEntries(Object.entries(cols).map(([c,v])=>[v,c]));continue;
          }
          if(!headers)continue;
          const get=k=>cols[headers[k]]||'';
          const category=get('CATEGORY'),id=get('UNIT NBR').replace(/\s/g,'');
          if(!id||!['EXPORT','IMPORT'].includes(category))continue;
          const load=category==='EXPORT',position=get('POSITION');
          const match=/^V-(.+)-(\d{6,7})$/.exec(position);
          const visit=get(load?'O/B ACTUAL VISIT':'I/B ACTUAL VISIT')||match?.[1]||'';
          records.push({id,visit,code:load?'LOAD':'DISCH',slot:match&&match[1]===visit?match[2]:''});
        }
      }
      if(!records.length)fail('Nenhum Export ou Import encontrado. Confira Category e Unit Nbr.');
      return records;
    }
    const load=async name=>cells(await xml(sheets.get(name)),strings);
    const {result:c}=await load('OPERATIONALBREAKDOWN');
    const reference=timestamp(c.C14,epoch)??timestamp(c.C13,epoch);
    const berth=str(c.C8).replace(/^(?:JBS\s*)?0*([1-4])$/i,'0$1');
    const ship={name:str(c.C4),berth,side:str(c.C9),loa:str(c.C10).replace('.',',')};
    ship.vos={line:str(c.C5),voyage:str(c.C6),service:str(c.C7)};
    for(let i=12;i<=17;i++){
      const t=timestamp(c['C'+i],epoch);
      if(Number.isFinite(t))ship.vos['C'+i]=new Date(t).toISOString().slice(0,16);
    }
    const predicted={};
    for(const [code,address] of Object.entries({LOAD:'F5',DISCH:'F4',HCM:'F6'})){
      const value=c[address];
      if(Number.isSafeInteger(value)&&value>=0)predicted[code]=value;
    }
    if(Object.keys(predicted).length)ship.predicted=predicted;
    // Report cached results separately from the live checks on selected rows.
    const verification=[];
    if(sheets.has('VERIFICAÇÃO')){
      const {result:v,errors}=await load('VERIFICAÇÃO');
      for(const n of [8,9,10,11,12,13,14,17,18,19,23,25,27,29,31,33,35,37,39,41]){
        const hourly=n>=23,key=(hourly?'J':'C')+n;
        const title=str(v['B'+n]),state=str(v['C'+n]);
        if(!title)continue;
        if(errors.has(key)||v[key]==null){
          verification.push({title,detail:'Resultado indisponível. Recalcule e salve no Excel.',count:0});
          continue;
        }
        const count=hourly?Number(v[key]):1;
        if(hourly?!(count>0):!/[✖⚠]/u.test(state))continue;
        verification.push({title,detail:str(v[hourly?'C'+(n+1):'D'+n]),count,error:state.includes('✖')});
      }
    }
    const groups=[],warnings=[];
    for(const [idx,name] of ['1ST','2ND','3RD','4TH','5TH','6TH'].entries()){
      if(!sheets.has(name+'GANG'))continue;
      const group=parseGang(await load(name+'GANG'),idx+1,epoch,reference);
      if(idx===5&&group.rows.length)fail('Há registros no 6° terno. O VOS local suporta até cinco ternos por navio.');
      warnings.push(...group.notes.map(s=>group.gang+'° terno · '+s));
      if(group.rows.length)groups.push(group);
    }
    if(!groups.length)fail('Nenhum lançamento encontrado. Escolha a planilha preenchida e salva pela equipe.'+(warnings.length?' Confira as fórmulas no Excel.':''));
    return {ship,groups,warnings,verification};
  }
  async function planning(files){
    const units=new Map(),visits=new Set();
    for(const f of files)for(const r of await read(f,true)){
      if(!r.visit&&files.length>1)fail('Unidade sem viagem identificada. Importe um arquivo por vez.');
      if(r.visit)visits.add(r.visit);
      const key=r.code+'/'+r.id;
      if(!units.has(key))units.set(key,{code:r.code,slots:new Set()});
      if(r.slot)units.get(key).slots.add(r.slot);
    }
    if(visits.size>1)fail('Há viagens diferentes. Selecione arquivos de uma única viagem.');
    if(files.length>1&&(!visits.size||!units.size))fail('Não foi possível conferir a viagem.');
    const result={visit:[...visits][0]||'Viagem não informada',LOAD:0,DISCH:0,bays:{},missing:0,conflicts:0};
    for(const {code,slots} of units.values()){
      result[code]++;
      if(slots.size!==1){result.missing++;if(slots.size>1)result.conflicts++;continue;}
      const slot=[...slots][0],bay=String(Number(slot.slice(0,-4))).padStart(2,'0'),tier=Number(slot.slice(-2));
      const b=result.bays[bay]??={LOAD:0,DISCH:0,hold:0,deck:0,unknown:0};
      b[code]++;b[tier>=82?'deck':tier>=2&&tier<80?'hold':'unknown']++;
    }
    return result;
  }
  // Tipo do arquivo, para levar cada um à tela certa: 'backup' (.json), 'vos'
  // (planilha VOS 4.0), 'sheet' (outro Excel: MoveEvent, CPD...) ou 'unknown'.
  async function kind(file){
    if(/\.json$/i.test(file?.name||''))return 'backup';
    if(!/\.(xlsx|xlsm)$/i.test(file?.name||''))return 'unknown';
    try{
      const {xml}=await archive(file),wb=await xml('xl/workbook.xml');
      const names=new Set(nodes(wb,'sheet').map(s=>str(s.getAttribute('name')).replace(/\s/g,'').toUpperCase()));
      return names.has('1STGANG')&&names.has('OPERATIONALBREAKDOWN')?'vos':'sheet';
    }catch{return 'unknown';}
  }
  window.vosWorkbook={read:f=>read(f),kind,planning,moves:f=>read(f,'moves'),archive,nodes,rich,cells,cols,codes,firstDate,timestamp};
  const key=id=>'vos-cpd-v1:'+id;
  function saved(id){try{return JSON.parse(localStorage.getItem(key(id)));}catch{return null;}}
  function node(tag,text){const n=document.createElement(tag);n.textContent=text;return n;}
  function button(text,fn){const b=node('button',text);b.type='button';b.onclick=fn;return b;}
  function groupBays(raw,operational){
    const grouped={};
    for(const [source,counts] of Object.entries(raw)){
      const name=operational(source).padStart(2,'0');
      const b=grouped[name]??={LOAD:0,DISCH:0,hold:0,deck:0,unknown:0,sources:[]};
      b.sources.push(source);
      for(const k of ['LOAD','DISCH','hold','deck','unknown'])b[k]+=counts[k]||0;
    }
    for(const b of Object.values(grouped))b.sources.sort((a,b)=>a-b);
    return grouped;
  }
  function gridFor(bays,raw=false){
    const grid=document.createElement('table'),head=grid.createTHead().insertRow();
    for(const label of [...(raw?['Posição N4']:['Bay','Posições N4']),'Carga','Descarga','Porão','Deck'])head.append(node('th',label));
    const body=grid.createTBody();
    for(const bay of Object.keys(bays).sort((a,b)=>a-b)){
      const b=bays[bay],row=body.insertRow();
      for(const v of [bay,...(raw?[]:[b.sources.join(' · ')]),b.LOAD,b.DISCH,b.hold,b.deck])row.insertCell().textContent=v||'—';
    }
    return grid;
  }
  function planTable(p,id){
    const wrap=node('div','');wrap.className='cpd-table';
    if(Object.keys(p.bays).length){
      const original=node('details','');
      original.append(node('summary','Ver posições originais do N4'),gridFor(p.bays,true));
      wrap.append(gridFor(groupBays(p.bays,window.vosAnalysis.bayFor(id))),original);
    }
    wrap.append(node('p','Porão e deck somam carga e descarga previstas. Sem bay definida: '+p.missing+' · Posições conflitantes: '+p.conflicts+' · Tier indefinido: '+Object.values(p.bays).reduce((s,b)=>s+b.unknown,0)));
    return wrap;
  }
  const title=p=>'N4 · '+p.visit+' · '+p.LOAD+' cargas · '+p.DISCH+' descargas previstas';
  const current=node('details','');current.className='cpd-box';
  document.querySelector('.vos-breadcrumb').after(current);
  function refresh(){
    const ctx=window.getGangPhraseContext(),p=ctx&&saved(ctx.id);
    current.hidden=!p;current.replaceChildren();
    if(p)current.append(node('summary',title(p)+' · Todos os ternos'),planTable(p,ctx.id));
  }
  function mount(root){
    const id=root.dataset.cpd,p=saved(id);
    root.className='cpd-box';root.replaceChildren();
    const picker=document.createElement('input');picker.type='file';picker.multiple=true;picker.accept='.xlsx,.xlsm';picker.hidden=true;
    const line=node('div','');line.className='cpd-actions';
    line.append(button(p?'Substituir CPD':'Importar CPD / N4',()=>picker.click()),picker);
    const preview=node('div','');preview.setAttribute('role','status');
    function save(next){
      try{if(next)localStorage.setItem(key(id),JSON.stringify(next));else localStorage.removeItem(key(id));}
      catch{preview.textContent='Não foi possível salvar neste navegador.';return;}
      mount(root);refresh();
    }
    if(p){
      const detail=node('details','');detail.append(node('summary',title(p)),planTable(p,id));line.append(detail);
      line.append(button('Remover',()=>preview.replaceChildren(node('span','Remover apenas o planejamento N4? '),button('Cancelar',()=>mount(root)),button('Sim, remover',()=>save(null)))));
    }else line.append(node('span','Selecione o CPD e, se disponível, o plano de posições da mesma viagem.'));
    const edit=button('Agrupar bays',()=>window.vosAnalysis.openBayGroups(id,p?.bays||{}));
    edit.className='cpd-edit-groups';line.append(edit);
    root.append(line,preview);
    window.vosWorkList?.mount(root);
    picker.onchange=async()=>{
      const files=Array.from(picker.files);if(!files.length)return;
      picker.value='';preview.textContent='Lendo posições…';line.hidden=true;
      try{
        const next=await planning(files);
        preview.replaceChildren(node('strong',title(next)),planTable(next,id),node('p','Confira a viagem de '+root.closest('.ship-card').querySelector('.ship-name-input').value+'. Os lançamentos por hora serão preservados.'),
          button('Cancelar',()=>mount(root)),button(p?'Confirmar substituição':'Usar planejamento',()=>save(next)));
      }catch(e){line.hidden=false;preview.textContent=e.message;}
    };
  }
  window.vosPlan={mount,groupBays,bays:id=>{
    const raw=saved(id)?.bays;
    return raw&&groupBays(raw,window.vosAnalysis.bayFor(id));
  }};
  document.querySelectorAll('[data-cpd]').forEach(mount);
  window.addEventListener('vos-context',refresh);
  window.addEventListener('vos-analysis-settings',()=>{
    refresh();
    for(const root of document.querySelectorAll('[data-cpd]')){
      const table=root.querySelector('.cpd-actions .cpd-table'),p=saved(root.dataset.cpd);
      if(table&&p)table.replaceWith(planTable(p,root.dataset.cpd));
    }
  });
  refresh();
})();
