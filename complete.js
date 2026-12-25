// Autocompletar na caixa de frases: digite o código no começo da linha (ex.: "cmo"
// ou "CMO:") e aperte Tab para trazer a frase padrão. Esc esconde a sugestão.
(()=>{
  'use strict';
  const R=window.vosRecords,ta=document.getElementById('phrase-result');
  if(!R||!ta)return;
  const hint=document.createElement('div');
  hint.className='phrase-complete';hint.hidden=true;hint.setAttribute('role','status');
  (ta.closest('.phrase-editor')||ta).after(hint);
  let match=null,dismissed='';
  function find(){
    const pos=ta.selectionStart;
    if(pos!==ta.selectionEnd||document.activeElement!==ta)return null;
    const v=ta.value,start=v.lastIndexOf('\n',pos-1)+1,nl=v.indexOf('\n',pos),end=nl<0?v.length:nl;
    if(v.slice(pos,end).trim())return null;
    const typed=v.slice(start,pos),m=/^\s*([A-Za-z]{2,3})\s*:?\s*$/.exec(typed);
    if(!m)return null;
    const up=m[1].toUpperCase(),codes=R.codes();
    const list=codes.filter(c=>c.startsWith(up)&&R.phraseFor(c));
    if(!list.length)return null;
    const code=list.includes(up)?up:list[0];
    return {start,end,code,phrase:R.phraseFor(code),others:list.filter(c=>c!==code),typed};
  }
  function update(){
    match=find();
    if(!match||match.start+':'+match.typed===dismissed){hint.hidden=true;match=null;return;}
    const key=document.createElement('kbd');key.textContent='Tab';
    const text=document.createElement('span');text.textContent=match.phrase;
    hint.replaceChildren(key,text);
    if(match.others.length){
      const more=document.createElement('small');more.textContent='  ·  continue digitando para '+match.others.slice(0,4).join(', ');
      hint.append(more);
    }
    hint.hidden=false;
  }
  ta.addEventListener('keydown',e=>{
    if(hint.hidden||!match||e.ctrlKey||e.altKey||e.metaKey)return;
    if(e.key==='Tab'&&!e.shiftKey){
      e.preventDefault();
      const {start,end,phrase}=match;
      ta.setSelectionRange(start,end);
      // insertText mantém o Ctrl+Z do navegador e dispara o salvamento normal.
      if(!document.execCommand('insertText',false,phrase)){
        ta.setRangeText(phrase,start,end,'end');ta.dispatchEvent(new Event('input',{bubbles:true}));
      }
      hint.hidden=true;match=null;
    }else if(e.key==='Escape'){
      dismissed=match.start+':'+match.typed;hint.hidden=true;
    }
  });
  for(const ev of ['input','click','keyup','focus'])ta.addEventListener(ev,e=>{
    if(e.type==='keyup'&&!/^Arrow|Home|End/.test(e.key))return;
    update();
  });
  ta.addEventListener('blur',()=>{hint.hidden=true;});
})();
