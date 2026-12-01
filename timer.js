export default function(component) {
  const {parentElement,data,setStateValue}=component;
  const root=parentElement.querySelector('#trial');
  if(root.dataset.identity===data.identity)return;
  root.dataset.identity=data.identity;root.replaceChildren();
  root.style.cssText='display:grid;grid-template-columns:minmax(0,1.7fr) minmax(280px,1fr);gap:20px;align-items:start';
  const node=(tag,text)=>{const e=document.createElement(tag);if(text!==undefined)e.textContent=text;return e;};
  const sources=data.images||[data.image];
  let start=0,hiddenAt=null,hiddenMs=0,leaves=0,first=null,last=null,answer=null,frozen=false,page=0,changes=0,disposed=false;
  const visits=[],seen=new Set([0]);
  const warning=node('p','이미지를 불러오고 있습니다…');warning.style.gridColumn='1/-1';root.append(warning);
  const visual=node('section'),img=node('img');img.alt='평가할 슬라이드';img.style.cssText='visibility:hidden;width:100%;max-height:65vh;object-fit:contain';
  const nav=node('div'),prev=node('button','이전 페이지'),counter=node('span'),next=node('button','다음 페이지');
  nav.style.cssText='display:flex;justify-content:space-between;gap:12px;margin:12px 0';
  nav.append(prev,counter,next);nav.style.visibility='hidden';visual.append(img,nav);
  const box=node('section');box.style.visibility='hidden';box.append(node('h3',data.stem));
  const choices=node('div');
  const confirm=node('button','답변 확정');confirm.disabled=true;confirm.style.cssText='padding:12px 24px;background:#1768a5;color:white;border:0;border-radius:8px;font-size:16px';
  [...data.options,'모르겠어요'].forEach((text,i)=>{
    const label=node('label'),radio=node('input');radio.type='radio';radio.name=data.identity;
    radio.onchange=()=>{if(!start||frozen)return;answer=i;const t=performance.now()-start;if(first===null)first=t;last=t;confirm.disabled=false;};
    label.append(radio,document.createTextNode(' '+text));label.style.cssText='display:block;padding:12px;border:1px solid #c4d1e0;border-radius:8px;margin:8px 0;cursor:pointer';choices.append(label);
  });
  let interrupted=false;
  try{interrupted=sessionStorage.getItem(data.identity)!==null;sessionStorage.setItem(data.identity,'opened');}catch(e){interrupted=true;}
  const visibility=()=>{if(!start||frozen)return;if(document.hidden){hiddenAt=performance.now();leaves++;}else if(hiddenAt!==null){hiddenMs+=performance.now()-hiddenAt;hiddenAt=null;}};
  document.addEventListener('visibilitychange',visibility);
  function updatePage(){img.src=sources[page];counter.textContent=(page+1)+' / '+sources.length+' 페이지';prev.disabled=page===0||frozen;next.disabled=page===sources.length-1||frozen;}
  function turn(delta){if(!start||frozen||interrupted)return;page+=delta;seen.add(page);changes++;visits.push({page:page+1,elapsed_ms:performance.now()-start});updatePage();}
  prev.onclick=()=>turn(-1);next.onclick=()=>turn(1);
  confirm.onclick=()=>{
    if(frozen||answer===null||!start)return;
    const end=performance.now();if(hiddenAt!==null)hiddenMs+=end-hiddenAt;frozen=true;confirm.disabled=true;prev.disabled=true;next.disabled=true;
    choices.querySelectorAll('input').forEach(x=>x.disabled=true);
    const event={identity:data.identity,answer,elapsed_ms:end-start,hidden_ms:hiddenMs,tab_leave_count:leaves,first_selection_ms:first,last_selection_ms:last,display_epoch_ms:performance.timeOrigin+start,confirmed_epoch_ms:performance.timeOrigin+end,interrupted,viewport_width:innerWidth,viewport_height:innerHeight,page_count:sources.length,pages_seen:[...seen].map(p=>p+1),page_change_count:changes,page_visits:visits};
    warning.textContent='응답을 저장하고 있습니다…';setStateValue('response',event);
  };
  box.append(choices,confirm);root.append(visual,box);
  const preload=src=>new Promise((resolve,reject)=>{const im=new Image();im.onload=()=>im.decode().then(resolve,reject);im.onerror=reject;im.src=src;});
  Promise.all(sources.map(preload)).then(async()=>{
    if(disposed)return;updatePage();await img.decode();root.scrollIntoView({block:'start'});
    requestAnimationFrame(()=>requestAnimationFrame(()=>{
      if(disposed)return;img.style.visibility='visible';box.style.visibility='visible';nav.style.visibility=sources.length>1?'visible':'hidden';
      start=performance.now();visits.push({page:1,elapsed_ms:0});if(document.hidden){hiddenAt=start;leaves++;}
      warning.textContent=interrupted?'중단된 문항입니다. 답변하지 말고 운영자에게 알려 주세요.':sources.length>1?'자료는 '+sources.length+'페이지입니다. 필요한 페이지를 넘겨보며 답해 주세요.':'슬라이드를 보고 질문에 답해 주세요.';
      if(interrupted){choices.querySelectorAll('input').forEach(x=>x.disabled=true);prev.disabled=true;next.disabled=true;}
    }));
  }).catch(()=>{warning.textContent='자료를 표시하지 못했습니다. 운영자에게 알려 주세요.';});
  return()=>{disposed=true;document.removeEventListener('visibilitychange',visibility);};
}
