export default function(component) {
  const {parentElement, data, setStateValue} = component;
  const root = parentElement.querySelector('#trial');
  const old = root.dataset.identity;
  if (old === data.identity) return;
  root.dataset.identity = data.identity;
  root.replaceChildren();
  root.style.cssText='display:grid;grid-template-columns:minmax(0,1.7fr) minmax(280px,1fr);gap:20px;align-items:start';
  let start = 0, hiddenAt = null, hiddenMs = 0, leaves = 0, first = null, last = null, answer = null, frozen = false;
  const n = (tag,text) => { const e=document.createElement(tag); if(text!==undefined)e.textContent=text; return e; };
  const warning=n('p','이미지를 불러오고 있습니다…');warning.style.gridColumn='1 / -1'; root.append(warning);
  const img=n('img'); img.alt='평가할 슬라이드'; img.src=data.image; img.style.cssText='visibility:hidden;width:100%;max-height:65vh;object-fit:contain';
  const box=n('section'); box.style.visibility='hidden';
  box.append(n('h3',data.stem));
  const choices=n('div');
  [...data.options,'모르겠어요'].forEach((text,i)=>{
    const label=n('label'), radio=n('input'); radio.type='radio';radio.name=data.identity;
    radio.onchange=()=>{if(!start||frozen)return;answer=i;const t=performance.now()-start;if(first===null)first=t;last=t;confirm.disabled=false;};
    label.append(radio,document.createTextNode(' '+text)); label.style.cssText='display:block;padding:12px;border:1px solid #c4d1e0;border-radius:8px;margin:8px 0;cursor:pointer';choices.append(label);
  });
  const confirm=n('button','답변 확정'); confirm.disabled=true; confirm.style.cssText='padding:12px 24px;background:#1768a5;color:white;border:0;border-radius:8px;font-size:16px';
  let interrupted=false;
  try { interrupted=sessionStorage.getItem(data.identity)!==null;sessionStorage.setItem(data.identity,'opened'); } catch(e) { interrupted=true; }
  const visibility=()=>{if(!start||frozen)return;if(document.hidden){hiddenAt=performance.now();leaves++;}else if(hiddenAt!==null){hiddenMs+=performance.now()-hiddenAt;hiddenAt=null;}};
  document.addEventListener('visibilitychange',visibility);
  confirm.onclick=()=>{
    if(frozen||answer===null||!start)return;
    const end=performance.now();if(hiddenAt!==null)hiddenMs+=end-hiddenAt;frozen=true;confirm.disabled=true;
    choices.querySelectorAll('input').forEach(x=>x.disabled=true);
    const event={identity:data.identity,answer,elapsed_ms:end-start,hidden_ms:hiddenMs,tab_leave_count:leaves,first_selection_ms:first,last_selection_ms:last,display_epoch_ms:performance.timeOrigin+start,confirmed_epoch_ms:performance.timeOrigin+end,interrupted,viewport_width:innerWidth,viewport_height:innerHeight};
    warning.textContent='응답을 저장하고 있습니다…';
    setStateValue('response',event);
  };
  box.append(choices,confirm);root.append(img,box);
  img.onload=async()=>{await img.decode();root.scrollIntoView({block:'start'});requestAnimationFrame(()=>requestAnimationFrame(()=>{
    img.style.visibility='visible';box.style.visibility='visible';start=performance.now();if(document.hidden){hiddenAt=start;leaves++;}
    warning.textContent=interrupted?'중단된 문항입니다. 답변하지 말고 운영자에게 알려 주세요.':'슬라이드를 보고 질문에 답해 주세요.';
    if(interrupted)choices.querySelectorAll('input').forEach(x=>x.disabled=true);
  }));};
  img.onerror=()=>warning.textContent='이미지를 표시하지 못했습니다. 운영자에게 알려 주세요.';
  return ()=>document.removeEventListener('visibilitychange',visibility);
}
