const $=id=>document.getElementById(id);
const fmt=x=>Number(x).toLocaleString('ko-KR',{maximumFractionDigits:3});
const FILES={basic:'./io-2023.xlsx',small:'./io-2023-small.xlsx',mid:'./io-2023-mid.xlsx',large:'./io-2023-large.xlsx'};
const LABEL={basic:'기본부문(380)',small:'소분류(165)',mid:'중분류(83)',large:'대분류(33)'};
let level='basic', loaded={}, tags={}, booted=false, worker, nextId=0, requests=new Map(), sectors=[], rowChoices=[], cells=[], basket=[], result=null;
function text(tag,value){const e=document.createElement(tag);e.textContent=value;return e;}
function call(type,payload){return new Promise((resolve,reject)=>{const id=++nextId;requests.set(id,{resolve,reject});worker.postMessage({id,type,payload});});}
function startWorker(){worker=new Worker('./worker.js');worker.onmessage=({data:d})=>{if(d.type==='status'){$('status').textContent=d.text;return;}const p=requests.get(d.id);if(!p)return;requests.delete(d.id);d.ok?p.resolve(d.result):p.reject(Error(d.error));};worker.onerror=e=>{for(const p of requests.values())p.reject(Error(e.message||'Worker 실행 오류'));requests.clear();};}
const lab=x=>x.code+' '+x.name+(x.tag?' ('+x.tag+')':'');
function options(el,list){el.replaceChildren(...list.map(x=>{const o=document.createElement('option');o.value=x.code;o.textContent=lab(x);return o;}));}
function invalidate(){result=null;$('results').hidden=true;$('ripple-body').hidden=true;$('ripple-empty').hidden=false;}
const IDS=['link-sort','fd-search','fd-sector','sheet','row','sector','add','run','row-search','col-search','sector-search','amount','level'];
function setEnabled(on){for(const id of IDS)$(id).disabled=!on;}
async function useLevel(lv){
 invalidate();basket=[];renderBasket();setEnabled(false);$('load-basic').disabled=true;
 try{
  if(!booted){$('status').textContent='Python 실행 환경 준비 중… (처음 한 번, 30초 안팎)';startWorker();await call('boot');booted=true;
   try{const r=await fetch('./classification.xlsx');if(r.ok)tags=await call('classify',{buffer:await r.arrayBuffer()});}catch(e){}}
  if(!loaded[lv]){
   $('status').textContent=LABEL[lv]+' 엑셀 내려받는 중…';
   const r=await fetch(FILES[lv]);if(!r.ok)throw Error(FILES[lv]+' 다운로드 실패 (HTTP '+r.status+')');
   $('status').textContent=LABEL[lv]+' 읽기와 계수 검증 중…';
   loaded[lv]=await call('load',{level:lv,buffer:await r.arrayBuffer()});
   if(lv==='basic')for(const s of loaded[lv].sectors)s.tag=tags[s.code]||'';
  }
  level=lv;const d=loaded[lv];sectors=d.sectors;options($('sector'),sectors);
  for(const id of ['sector-search','row-search','col-search'])$(id).value='';
  $('sheet').replaceChildren(...d.sheets.map(s=>{const o=text('option',s);o.value=s;return o;}));$('row').replaceChildren();
  $('validation').textContent=LABEL[lv]+'\n'+JSON.stringify(d.residuals,null,2)+'\n최대 절대 잔차: 허용값 1e-8 미만';
  $('level').value=lv;options($('fd-sector'),sectors);$('fd-search').value='';setEnabled(true);await explore();await loadLinkage();await loadItems();await loadProfile();
  $('status').textContent='준비 완료 · '+LABEL[lv]+' · '+sectors.length+'개 부문 · '+d.sheets.length+'개 시트 · 계수 검증 통과';
  $('load-basic').textContent='자료 불러오기 완료';
 }catch(e){$('status').textContent='준비 실패: '+e.message+' — 새로고침 후 재시도하세요.';$('level').disabled=false;$('load-basic').disabled=false;if(loaded[level]){setEnabled(true);}}
}
let exploreSeq=0;
async function explore(){const seq=++exploreSeq;try{const d=await call('explore',{level,sheet:$('sheet').value,row:$('row').value});if(seq!==exploreSeq)return;rowChoices=d.rows;filterRows(d.selected);cells=d.cells;$('unit').textContent=d.unit;$('explore-caption').textContent=$('sheet').value+' / 행: '+d.selected+' '+d.name;renderCells();}catch(e){$('status').textContent=e.message;}}
function filterRows(selected){const q=$('row-search').value.trim();options($('row'),rowChoices.filter(r=>(r.code+' '+r.name).includes(q)));if([...$('row').options].some(o=>o.value===selected))$('row').value=selected;}
function renderCells(){const q=$('col-search').value.trim();$('cells').replaceChildren(...cells.filter(c=>(c.code+' '+c.name).includes(q)).map(c=>{const tr=document.createElement('tr');for(const v of [c.code,c.name,c.value===null?'빈 셀':typeof c.value==='number'?fmt(c.value):c.value])tr.append(text('td',v));return tr;}));}
$('sheet').onchange=()=>{$('row-search').value='';$('row').replaceChildren();explore();};$('row').onchange=explore;
$('row-search').oninput=()=>{filterRows();if($('row').value)explore();else{$('cells').replaceChildren();$('explore-caption').textContent='일치하는 행이 없습니다.';}};
$('col-search').oninput=renderCells;
$('sector-search').oninput=()=>{const q=$('sector-search').value.trim();options($('sector'),sectors.filter(s=>lab(s).includes(q)));};
function renderBasket(){$('basket').replaceChildren(...basket.map((s,i)=>{const li=text('li',s.code+' '+s.name+' / '+fmt(s.amount)+'백만원 ');const b=text('button','삭제');b.type='button';b.onclick=()=>{basket.splice(i,1);invalidate();renderBasket();};li.append(b);return li;}));$('sim-status').textContent=basket.length?basket.length+'개 입력 준비. 계산 버튼을 누르세요.':'시나리오를 추가하세요.';}
$('scenario').onsubmit=e=>{e.preventDefault();const amount=Number($('amount').value),s=sectors.find(s=>s.code===$('sector').value);if(!s||!Number.isFinite(amount)||amount<=0){$('sim-status').textContent='산업과 양의 증가액을 확인하세요.';return;}basket.push({...s,amount});invalidate();renderBasket();};
$('level').onchange=()=>{if(booted)useLevel($('level').value);};
$('clear').onclick=()=>{basket=[];invalidate();renderBasket();};
$('run').onclick=async()=>{if(!basket.length){$('sim-status').textContent='시나리오를 먼저 추가하세요.';return;}const snapshot=basket.map(s=>({...s}));$('run').disabled=true;$('sim-status').textContent='계산 중…';try{const r=await call('simulate',{level,shocks:snapshot});const rp=await call('ripple',{level,shocks:snapshot}).catch(()=>null);if(JSON.stringify(snapshot)!==JSON.stringify(basket)){$('sim-status').textContent='입력이 변경되었습니다. 다시 계산하세요.';return;}result=r;renderResult();if(rp)renderRipple(rp);$('sim-status').textContent='계산 완료. 아래 결과는 현재 시나리오에 대응합니다.';}catch(e){invalidate();$('sim-status').textContent='계산 실패: '+e.message;}finally{$('run').disabled=false;}};

function renderRipple(d){
 $('ripple-empty').hidden=true;$('ripple-body').hidden=false;
 const R=d.rounds,T=d.total,p=v=>(v/T*100).toFixed(1)+'%',n=v=>fmt(Math.round(v));
 const k95=R.find(r=>r.cumulative>=T*.95),name=r=>r.round===0?'직접':r.round+'차';
 $('ripple-summary').textContent='직접 수요 '+n(d.demand)+'백만원이 '+(R[1]?'1차에서 '+n(R[1].total)+'백만원(전체의 '+p(R[1].total)+'), ':'')+(R[2]?'2차에서 '+n(R[2].total)+'백만원(전체의 '+p(R[2].total)+')':'')+'으로 이어져 모두 합하면 '+n(T)+'백만원(생산유발승수 '+(T/d.demand).toFixed(2)+')이 됩니다. '+(k95?'전체 효과의 95%는 '+name(k95)+' 단계까지 나타납니다.':'전체 효과의 95%에 이르려면 '+R.length+'단계 이상이 필요합니다.');
 const rows=R.map(r=>({label:name(r),amt:r.total,start:r.cumulative-r.total,direct:r.round===0})).concat(d.rest>0.5?[{label:(R.length)+'차 이후',amt:d.rest,start:R[R.length-1].cumulative,rest:true}]:[]);
 const W=640,rh=30,top=14,ml=64,mr=84,H=top+rows.length*rh+34,sx=v=>ml+v/T*(W-ml-mr);
 const s=svg('svg',{viewBox:`0 0 ${W} ${H}`,role:'img','aria-label':'단계별 파급 폭포 차트'});
 rows.forEach((r,i)=>{const y=top+i*rh;
  s.append(svg('text',{x:ml-10,y:y+rh/2+4,'text-anchor':'end',class:'ax'},r.label));
  s.append(svg('rect',{x:sx(r.start),y:y+4,width:Math.max(1.5,sx(r.start+r.amt)-sx(r.start)),height:rh-10,class:r.direct?'rp-direct':r.rest?'rp-rest':'rp-step'}));
  s.append(svg('text',{x:sx(r.start+r.amt)+6,y:y+rh/2+4},'+'+n(r.amt)));});
 const yb=top+rows.length*rh;
 s.append(svg('line',{x1:sx(T),x2:sx(T),y1:top,y2:yb+4,class:'ref'}),svg('text',{x:sx(T),y:yb+20,'text-anchor':'middle',class:'ax'},'합계 '+n(T)+' (승수 '+(T/d.demand).toFixed(2)+')'));
 $('ripple-chart').replaceChildren(s);
 $('ripple-rows').replaceChildren(...R.map(r=>{const tr=document.createElement('tr');[name(r),n(r.total),p(r.cumulative),r.top.map(t=>t.name+' '+n(t.amount)).join(' · ')].forEach(v=>tr.append(text('td',v)));return tr;}));
}
function renderResult(){$('results').hidden=false;$('cards').replaceChildren(...[['수요 증가액',result.demand],['생산유발액',result.production],['수입유발액',result.imports],['부가가치유발액',result.valueAdded]].map(([title,v])=>{const d=text('div',title);d.className='card';d.append(text('strong',fmt(v)),text('span','백만원'));return d;}));const max=Math.max(...result.rows.map(r=>r.production),1);$('bars').replaceChildren(...result.rows.slice(0,15).map(r=>{const d=text('div',r.name+' · '+fmt(r.production)+'백만원');d.className='bar';const t=document.createElement('div');t.className='track';const f=document.createElement('div');f.className='fill';f.style.width=Math.max(0,r.production/max*100)+'%';t.append(f);d.append(t);return d;}));$('result-rows').replaceChildren(...result.rows.map(r=>{const tr=document.createElement('tr');[r.code,r.name,fmt(r.production),fmt(r.imports),fmt(r.valueAdded)].forEach(v=>tr.append(text('td',v)));return tr;}));}
function csvCell(v){let s=String(v);if(/^[=+@-]/.test(s)&&typeof v!=='number')s="'"+s;return '"'+s.replaceAll('"','""')+'"';}
$('download').onclick=()=>{if(!result)return;const rows=[['산업코드','산업명','생산유발액_백만원','수입유발액_백만원','부가가치유발액_백만원'],...result.rows.map(r=>[r.code,r.name,r.production,r.imports,r.valueAdded])];const url=URL.createObjectURL(new Blob(['\ufeff'+rows.map(r=>r.map(csvCell).join(',')).join('\r\n')],{type:'text/csv;charset=utf-8'}));const a=document.createElement('a');a.href=url;a.download='io-2023-'+level+'-results.csv';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);};


let linkRows=[];
async function loadLinkage(){const d=await call('linkage',{level});linkRows=d.rows;renderLinkage();drawLinkChart();}
const NS='http://www.w3.org/2000/svg';
function svg(n,at,t){const e=document.createElementNS(NS,n);for(const k in at)e.setAttribute(k,at[k]);if(t!==undefined)e.textContent=t;return e;}
const KIND=[['전·후방','both','전·후방 연쇄 산업'],['후방','back','후방연쇄 중심'],['전방','fwd','전방연쇄 중심'],['독립','ind','독립적 산업']];
const kindOf=t=>KIND.find(k=>t.startsWith(k[0]))[1];
function drawLinkChart(){
 const W=640,H=470,m={l:56,r:18,t:18,b:48},rows=linkRows,xs=rows.map(r=>r.backward),ys=rows.map(r=>r.forward);
 const x0=Math.min(...xs,.9)*.95,x1=Math.max(...xs,1.1)*1.05,y0=Math.min(...ys,.9)*.95,y1=Math.max(...ys,1.1)*1.05,lg=Math.log;
 const sx=v=>m.l+(lg(v)-lg(x0))/(lg(x1)-lg(x0))*(W-m.l-m.r),sy=v=>H-m.b-(lg(v)-lg(y0))/(lg(y1)-lg(y0))*(H-m.t-m.b);
 const s=svg('svg',{viewBox:`0 0 ${W} ${H}`,role:'img','aria-label':'산업별 후방·전방연쇄효과 산점도'});
 const X=sx(1),Y=sy(1),R=W-m.r,B=H-m.b;
 s.append(svg('rect',{x:X,y:m.t,width:R-X,height:Y-m.t,class:'q-both'}),svg('line',{x1:X,x2:X,y1:m.t,y2:B,class:'ref'}),svg('line',{x1:m.l,x2:R,y1:Y,y2:Y,class:'ref'}),svg('rect',{x:m.l,y:m.t,width:W-m.l-m.r,height:H-m.t-m.b,class:'frame'}));
 for(const v of [.5,.75,1,1.5,2,3,4,6,8,12,16]){if(v>x0&&v<x1){s.append(svg('text',{x:sx(v),y:B+16,'text-anchor':'middle'},v));}if(v>y0&&v<y1){s.append(svg('text',{x:m.l-8,y:sy(v)+4,'text-anchor':'end'},v));}}
 s.append(svg('text',{x:(m.l+R)/2,y:H-8,'text-anchor':'middle',class:'ax'},'후방연쇄효과(영향력계수) → 클수록 다른 산업을 많이 끌어올림'),svg('text',{x:14,y:(m.t+B)/2,'text-anchor':'middle',class:'ax',transform:`rotate(-90 14 ${(m.t+B)/2})`},'전방연쇄효과(감응도계수) →'));
 s.append(svg('text',{x:R-6,y:m.t+16,'text-anchor':'end',class:'qt'},'전·후방 연쇄'),svg('text',{x:R-6,y:B-8,'text-anchor':'end',class:'qt'},'후방연쇄 중심'),svg('text',{x:m.l+6,y:m.t+16,class:'qt'},'전방연쇄 중심'),svg('text',{x:m.l+6,y:B-8,class:'qt'},'독립적'));
 const r0=rows.length>200?3:4.5;
 for(const r of rows){const c=svg('circle',{cx:sx(r.backward),cy:sy(r.forward),r:r0,class:'dot-'+kindOf(r.type)});c.append(svg('title',{},r.code+' '+r.name+'\n후방 '+r.backward.toFixed(3)+' · 전방 '+r.forward.toFixed(3)+'\n'+r.type));s.append(c);}
 const placed=[];
 for(const r of rows.filter(r=>kindOf(r.type)==='both').sort((a,b)=>b.backward+b.forward-a.backward-a.forward).slice(0,5)){let ty=sy(r.forward)-6;while(placed.some(p=>Math.abs(p-ty)<13))ty+=13;placed.push(ty);s.append(svg('text',{x:sx(r.backward)+7,y:ty,class:'pt'},r.name));}
 $('link-chart').replaceChildren(s);
 $('link-legend').replaceChildren(...KIND.map(k=>{const sp=document.createElement('span');const d=document.createElement('i');d.className='sw dot-'+k[1];sp.append(d,k[2]+' '+rows.filter(r=>kindOf(r.type)===k[1]).length+'개');return sp;}));
}

function renderLinkage(){const k=$('link-sort').value;$('link-rows').replaceChildren(...[...linkRows].sort((a,b)=>b[k]-a[k]).map(r=>{const tr=document.createElement('tr');[r.code,r.name,r.backward.toFixed(3),r.forward.toFixed(3),fmt(Math.round(r.scale)),r.type].forEach(v=>tr.append(text('td',v)));return tr;}));}
async function loadItems(){const code=$('fd-sector').value;if(!code){$('fd-rows').replaceChildren();return;}
 const d=await call('items',{level,code}),s=sectors.find(x=>x.code===code),tot=d.production[d.production.length-1]||1;
 $('fd-caption').textContent=(s?s.code+' '+s.name:code)+' — 최종수요 항목별 유발액(백만원)';
 const mx=Math.max(...d.production.slice(0,-1))||1;
 $('fd-chart').replaceChildren(...d.items.slice(0,-1).map((n,i)=>{const b=document.createElement('div');b.className='bar';b.append(text('span',n+' · '+fmt(Math.round(d.production[i]))+'백만원 ('+(d.production[i]/tot*100).toFixed(1)+'%)'));const t=document.createElement('div');t.className='track';const f=document.createElement('div');f.className='fill';f.style.width=(d.production[i]/mx*100)+'%';t.append(f);b.append(t);return b;}));
 $('fd-rows').replaceChildren(...d.items.map((n,i)=>{const tr=document.createElement('tr');[n,fmt(d.production[i]),fmt(d.imports[i]),fmt(d.valueAdded[i]),(d.production[i]/tot*100).toFixed(1)+'%'].forEach(v=>tr.append(text('td',v)));return tr;}));}
$('link-sort').onchange=renderLinkage;$('fd-sector').onchange=loadItems;
$('fd-search').oninput=()=>{const q=$('fd-search').value.trim();options($('fd-sector'),sectors.filter(s=>lab(s).includes(q)));loadItems();};
const FESTIVAL=[['5811',3000],['5812',1000],['5820',2500],['5200',1500],['5321',700],['7902',800],['8002',500]];
$('preset-festival').onclick=async()=>{const b=$('preset-festival');b.disabled=true;try{if(!loaded.basic||level!=='basic'){$('level').value='basic';await useLevel('basic');}
 if(!loaded.basic)return;basket=FESTIVAL.map(([c,v])=>({...sectors.find(x=>x.code===c),amount:v}));invalidate();renderBasket();$('simulation').scrollIntoView({behavior:'smooth'});}finally{b.disabled=false;}};
$('load-basic').onclick=()=>useLevel($('level').value);

/* ================= 과제물2 연구질문용 확장 =================
   RQ1 분류 눈금 비교 · RQ2 시나리오 비교 · RQ3 수출·내수 의존도 */
const rowEl=(vals,nums=[],cls={})=>{const tr=document.createElement('tr');vals.forEach((v,i)=>{const c=text('td',v);const k=[nums.includes(i)?'num':'',cls[i]||''].filter(Boolean).join(' ');if(k)c.className=k;tr.append(c);});return tr;};
const pct=(v,d=1)=>v===null||v===undefined||!Number.isFinite(v)?'–':(v*100).toFixed(d)+'%';
const shortName=(s,n=11)=>s.length>n?s.slice(0,n-1)+'…':s;
function saveCsv(name,rows){const url=URL.createObjectURL(new Blob(['\ufeff'+rows.map(r=>r.map(csvCell).join(',')).join('\r\n')],{type:'text/csv;charset=utf-8'}));const a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
function legendEl(el,segs){el.replaceChildren(...segs.map(s=>{const sp=document.createElement('span');const i=document.createElement('i');i.className='sw '+s.cls;sp.append(i,s.label);return sp;}));}
function stackedBar(el,rows,segs,label){
 const W=640,rh=34,top=12,ml=150,mr=16,H=top+rows.length*rh+10;
 const s=svg('svg',{viewBox:`0 0 ${W} ${H}`,role:'img','aria-label':label});
 rows.forEach((r,i)=>{const y=top+i*rh;let x=ml;
  const t=svg('text',{x:ml-8,y:y+rh/2+3,'text-anchor':'end',class:'ax'},shortName(r.label));t.append(svg('title',{},r.label));s.append(t);
  r.parts.forEach((v,k)=>{const w=Math.max(0,v)*(W-ml-mr);s.append(svg('rect',{x,y:y+4,width:w,height:rh-12,class:segs[k].cls}));if(w>34)s.append(svg('text',{x:x+w/2,y:y+rh/2+3,'text-anchor':'middle',class:'in'},(v*100).toFixed(0)+'%'));x+=w;});});
 el.replaceChildren(s);
}
async function ensureLoaded(lv,say){
 if(loaded[lv])return;
 say(LABEL[lv]+' 엑셀 내려받는 중…');
 const r=await fetch(FILES[lv]);if(!r.ok)throw Error(FILES[lv]+' 다운로드 실패 (HTTP '+r.status+')');
 say(LABEL[lv]+' 읽기와 계수 검증 중…');
 loaded[lv]=await call('load',{level:lv,buffer:await r.arrayBuffer()});
 if(lv==='basic')for(const s of loaded[lv].sectors)s.tag=tags[s.code]||'';
}

/* ---------- RQ1 분류 눈금 비교 ---------- */
const PAIRS=[['basic','small'],['basic','mid'],['basic','large'],['small','mid'],['small','large'],['mid','large']];
let lvSummary=[],pairData=[];
function renderCmp(){
 $('cmp-body').hidden=false;
 $('lv-rows').replaceChildren(...lvSummary.map(r=>rowEl([LABEL[r.level],r.n,r.core,pct(r.core/r.n),r.meanMultiplier.toFixed(3),r.coreTop.join(' · ')],[1,2,3,4])));
 $('pair-rows').replaceChildren(...pairData.map(d=>rowEl([LABEL[d.fine],LABEL[d.coarse],d.coreFine,d.kept,d.lost,pct(d.coreFine?d.kept/d.coreFine:null),d.promoted],[2,3,4,5,6])));
 const keep=$('pair-sel').value;
 $('pair-sel').replaceChildren(...pairData.map((d,i)=>{const o=text('option',LABEL[d.fine]+' → '+LABEL[d.coarse]);o.value=i;return o;}));
 $('pair-sel').value=keep!==''&&pairData[keep]?keep:'2';
 renderPairDetail();
}
function pairRows(){
 const d=pairData[$('pair-sel').value];if(!d)return[];
 const f=$('pair-status').value,ord={'소실':0,'유지':1,'편입':2};
 return d.rows.filter(r=>!f||r.status===f).sort((a,b)=>ord[a.status]-ord[b.status]||(b.backward+b.forward)-(a.backward+a.forward));
}
function renderPairDetail(){
 const d=pairData[$('pair-sel').value];if(!d){$('pair-detail').replaceChildren();return;}
 const rows=pairRows(),cls={'유지':'s-keep','소실':'s-lost','편입':'s-add'};
 $('pair-caption').textContent=LABEL[d.fine]+' → '+LABEL[d.coarse]+' · 핵심 '+d.coreFine+'개 중 유지 '+d.kept+'개, 소실 '+d.lost+'개 · 상위 분류에서 새로 편입 '+d.promoted+'개 (총산출 단위 백만원)';
 $('pair-detail').replaceChildren(...rows.map(r=>rowEl([r.code,r.name,r.backward.toFixed(3),r.forward.toFixed(3),fmt(Math.round(r.scale)),r.pcode+' '+r.pname,r.pback.toFixed(3),r.pfwd.toFixed(3),r.status],[2,3,4,6,7],{8:cls[r.status]})));
}
$('cmp-run').onclick=async()=>{
 const btn=$('cmp-run'),say=t=>{$('cmp-status').textContent=t;};
 btn.disabled=true;
 try{
  if(!booted){say('분석 환경 준비 중… (처음 한 번, 30초 안팎)');await useLevel($('level').value);}
  if(!booted)throw Error('자료를 불러오지 못했습니다. 상단 상태 메시지를 확인하세요.');
  $('level').disabled=true;
  for(const lv of ['large','mid','small','basic'])await ensureLoaded(lv,say);
  say('분류별 비교 계산 중…');
  lvSummary=(await call('levels',{})).rows;
  pairData=[];for(const [f,c] of PAIRS)pairData.push(await call('compare',{fine:f,coarse:c}));
  renderCmp();say('비교 완료 · 4개 분류 · '+PAIRS.length+'개 비교 쌍');
 }catch(e){say('비교 실패: '+e.message);}
 finally{btn.disabled=false;if(booted)$('level').disabled=false;}
};
$('pair-sel').onchange=renderPairDetail;$('pair-status').onchange=renderPairDetail;
$('pair-csv').onclick=()=>{const d=pairData[$('pair-sel').value];if(!d)return;saveCsv('io-2023-'+d.fine+'-to-'+d.coarse+'-core.csv',[['산업코드','산업명','후방','전방','총산출_백만원','상위코드','상위부문','상위후방','상위전방','판정'],...pairRows().map(r=>[r.code,r.name,r.backward,r.forward,r.scale,r.pcode,r.pname,r.pback,r.pfwd,r.status])]);};

/* ---------- RQ2 시나리오 비교 ---------- */
const PRESETS=[
 {name:'방문객 소비형',items:FESTIVAL.map(([c,v])=>[c,v])},
 {name:'문화·오락 집중형',items:[['7902',3500],['8002',2500],['8001',1000],['7903',1000],['5811',1000],['5820',1000]]},
 {name:'건설·인프라형',items:[['5124',3000],['5111',2000],['5122',1500],['5030',1500],['5020',1000],['7210',1000]]}
];
const PRESET_NAMES={'5811':'일반음식점','5812':'기타음식점','5820':'숙박','5200':'도소매','5321':'도로여객운송','7902':'연극·음악·예술','8002':'오락서비스','8001':'스포츠서비스','7903':'기타 문화서비스','5124':'도시토목','5111':'도로시설','5122':'상하수도시설','5030':'건축보수','5020':'비주거용 건물','7210':'건축·토목 관련 서비스'};
let scenarios=[];
$('preset-list').replaceChildren(...PRESETS.map(p=>text('li',p.name+': '+p.items.map(([c,v])=>(PRESET_NAMES[c]||c)+' '+fmt(v)).join(', ')+' (백만원)')));
$('preset-btns').replaceChildren(...PRESETS.map(p=>{const b=text('button',p.name+' 시뮬레이터에 불러오기');b.type='button';b.onclick=async()=>{b.disabled=true;try{if(!loaded.basic||level!=='basic'){$('level').value='basic';await useLevel('basic');}if(!loaded.basic)return;basket=p.items.map(([c,v])=>({...sectors.find(x=>x.code===c),amount:v}));invalidate();renderBasket();$('simulation').scrollIntoView({behavior:'smooth'});}finally{b.disabled=false;}};return b;}));
async function runScenario(name,shocks,lv){
 const r=await call('simulate',{level:lv,shocks}),rp=await call('ripple',{level:lv,shocks});
 const T=rp.total,R=rp.rounds,sh=k=>R[k]?R[k].total/T:0;
 return {name,level:lv,demand:r.demand,production:r.production,imports:r.imports,valueAdded:r.valueAdded,multiplier:r.multiplier,
  direct:sh(0),r1:sh(1),r2:sh(2),later:Math.max(0,1-sh(0)-sh(1)-sh(2)),top:r.rows.slice(0,3).map(x=>x.name)};
}
function renderScenarios(){
 $('sc-empty').hidden=scenarios.length>0;$('sc-body').hidden=!scenarios.length;if(!scenarios.length)return;
 const seg1=[{cls:'sg1',label:'국내 부가가치로 남는 몫'},{cls:'sg3',label:'수입으로 새는 몫'}],seg2=[{cls:'sg0',label:'직접'},{cls:'sg1',label:'1차'},{cls:'sg2',label:'2차'},{cls:'sg3',label:'3차 이후'}];
 legendEl($('sc-legend1'),seg1);legendEl($('sc-legend2'),seg2);
 stackedBar($('sc-chart1'),scenarios.map(s=>({label:s.name,parts:[s.valueAdded/s.demand,s.imports/s.demand]})),seg1,'시나리오별 부가가치·수입유발 비중');
 stackedBar($('sc-chart2'),scenarios.map(s=>({label:s.name,parts:[s.direct,s.r1,s.r2,s.later]})),seg2,'시나리오별 파급 단계 비중');
 $('sc-rows').replaceChildren(...scenarios.map((s,i)=>{const tr=rowEl([s.name,LABEL[s.level],fmt(Math.round(s.demand)),s.multiplier.toFixed(3),fmt(Math.round(s.valueAdded)),(s.valueAdded/s.demand).toFixed(3),fmt(Math.round(s.imports)),(s.imports/s.demand).toFixed(3),pct(s.direct),pct(s.r1),pct(s.r2),pct(s.later),s.top.join(' · ')],[2,3,4,5,6,7,8,9,10,11]);
  const td=document.createElement('td'),b=text('button','삭제');b.type='button';b.onclick=()=>{scenarios.splice(i,1);renderScenarios();};td.append(b);tr.append(td);return tr;}));
}
$('sc-presets').onclick=async()=>{
 const btn=$('sc-presets'),say=t=>{$('sc-status').textContent=t;};btn.disabled=true;
 try{
  if(!loaded.basic||level!=='basic'){say('기본부문 자료 준비 중…');$('level').value='basic';await useLevel('basic');}
  if(!loaded.basic||level!=='basic')throw Error('기본부문 자료를 불러오지 못했습니다.');
  say('프리셋 계산 중…');
  scenarios=scenarios.filter(s=>!(s.level==='basic'&&PRESETS.some(p=>p.name===s.name)));
  for(const p of PRESETS){const shocks=p.items.map(([c,v])=>({...sectors.find(x=>x.code===c),amount:v}));scenarios.push(await runScenario(p.name,shocks,'basic'));}
  renderScenarios();say('프리셋 3개를 비교표에 저장했습니다.');
 }catch(e){say('계산 실패: '+e.message);}finally{btn.disabled=false;}
};
$('sc-save').onclick=async()=>{
 const say=t=>{$('sc-status').textContent=t;};
 if(!booted||!basket.length){say('시뮬레이터에 시나리오를 먼저 추가하세요.');return;}
 const btn=$('sc-save');btn.disabled=true;
 try{const name=$('sc-name').value.trim()||('시나리오 '+(scenarios.length+1));scenarios.push(await runScenario(name,basket.map(s=>({...s})),level));renderScenarios();say('"'+name+'"을(를) 저장했습니다.');$('sc-name').value='';}
 catch(e){say('저장 실패: '+e.message);}finally{btn.disabled=false;}
};
$('sc-clear').onclick=()=>{scenarios=[];renderScenarios();$('sc-status').textContent='비교표를 비웠습니다.';};
$('sc-csv').onclick=()=>{if(!scenarios.length)return;saveCsv('io-2023-scenario-compare.csv',[['시나리오','분류','수요_백만원','생산유발승수','부가가치유발액_백만원','부가가치유발계수','수입유발액_백만원','수입유발계수','직접비중','1차비중','2차비중','3차이후비중','생산유발상위3'],...scenarios.map(s=>[s.name,LABEL[s.level],s.demand,s.multiplier,s.valueAdded,s.valueAdded/s.demand,s.imports,s.imports/s.demand,s.direct,s.r1,s.r2,s.later,s.top.join(' / ')])]);};

/* ---------- RQ3 수출·내수 의존도 ---------- */
let profRows=[];
const GN={exp:'수출 의존형',mix:'혼합형',dom:'내수 의존형',na:'산출 없음'},GC={exp:'dot-both',mix:'dot-ind',dom:'dot-back'};
async function loadProfile(){try{profRows=(await call('profile',{level})).rows;}catch(e){profRows=[];console.error(e);}renderDependence();}
function depThresholds(){let hi=Number($('dep-hi').value)/100,lo=Number($('dep-lo').value)/100;if(!Number.isFinite(hi))hi=.5;if(!Number.isFinite(lo))lo=.2;return [hi,Math.min(lo,hi)];}
function renderDependence(){
 $('dep-empty').hidden=profRows.length>0;$('dep-body').hidden=!profRows.length;if(!profRows.length)return;
 const [hi,lo]=depThresholds(),grp=r=>r.exp===null?'na':r.exp>=hi?'exp':r.exp<lo?'dom':'mix';
 const all=profRows.map(r=>({...r,g:grp(r)})),totalScale=all.reduce((a,r)=>a+r.scale,0)||1;
 $('dep-cards').replaceChildren(...['exp','mix','dom'].map(g=>{const rs=all.filter(r=>r.g===g),sc=rs.reduce((a,r)=>a+r.scale,0)||0;
  const w=k=>sc>0?rs.reduce((a,r)=>a+r[k]*r.scale,0)/sc:null,core=rs.filter(r=>r.backward>=1&&r.forward>=1).length;
  const d=text('div',GN[g]);d.className='card';d.append(text('strong',rs.length+'개'),text('span','총산출 비중 '+pct(sc/totalScale)+' · 수입유발계수(가중평균) '+(w('mCoef')===null?'–':w('mCoef').toFixed(3))+' · 부가가치유발계수 '+(w('vCoef')===null?'–':w('vCoef').toFixed(3))+' · 전·후방 핵심 '+core+'개'));return d;}));
 drawDepChart(all,hi,lo);
 const q=$('dep-search').value.trim(),f=$('dep-filter').value,k=$('dep-sort').value;
 const rows=all.filter(r=>(!f||r.g===f)&&(!q||(r.code+' '+r.name).includes(q))).sort((a,b)=>(b[k]??-Infinity)-(a[k]??-Infinity));
 $('dep-caption').textContent=LABEL[level]+' · '+rows.length+'개 산업 · 수출 의존형 ≥ '+(hi*100).toFixed(0)+'%, 내수 의존형 < '+(lo*100).toFixed(0)+'% (총산출 단위 백만원)';
 $('dep-rows').replaceChildren(...rows.map(r=>{const tr=rowEl([r.code,r.name,fmt(Math.round(r.scale)),pct(r.cons),pct(r.inv),pct(r.exp),r.mCoef.toFixed(3),r.vCoef.toFixed(3),GN[r.g]],[2,3,4,5,6,7]);
  const td=document.createElement('td'),b=text('button','+100억');b.type='button';b.title='시뮬레이터에 이 산업 수요 100억 원 추가';b.onclick=()=>addToBasket(r.code);td.append(b);tr.append(td);return tr;}));
}
function addToBasket(code){const s=sectors.find(x=>x.code===code);if(!s)return;basket.push({...s,amount:10000});invalidate();renderBasket();$('sim-status').textContent=s.name+' 수요 100억 원을 시나리오에 추가했습니다. 계산 버튼을 누르세요.';$('simulation').scrollIntoView({behavior:'smooth'});}
function drawDepChart(all,hi,lo){
 const W=640,H=420,m={l:56,r:18,t:18,b:48},pts=all.filter(r=>r.exp!==null),ymax=Math.max(...pts.map(r=>r.mCoef),.1)*1.05;
 const sx=v=>m.l+Math.min(1,Math.max(0,v))*(W-m.l-m.r),sy=v=>H-m.b-v/ymax*(H-m.t-m.b),B=H-m.b,R=W-m.r;
 const s=svg('svg',{viewBox:`0 0 ${W} ${H}`,role:'img','aria-label':'산업별 수출 비중과 수입유발계수 산점도'});
 s.append(svg('rect',{x:m.l,y:m.t,width:W-m.l-m.r,height:H-m.t-m.b,class:'frame'}));
 for(const v of [0,.2,.4,.6,.8,1])s.append(svg('text',{x:sx(v),y:B+16,'text-anchor':'middle'},(v*100)+'%'));
 const st=ymax>.6?.2:.1;for(let v=0;v<=ymax;v+=st)s.append(svg('text',{x:m.l-8,y:sy(v)+4,'text-anchor':'end'},v.toFixed(1)));
 for(const v of [hi,lo])if(v>=0&&v<=1)s.append(svg('line',{x1:sx(v),x2:sx(v),y1:m.t,y2:B,class:'ref'}));
 s.append(svg('text',{x:(m.l+R)/2,y:H-8,'text-anchor':'middle',class:'ax'},'수출 비중 (생산유발액 기준) →'),svg('text',{x:14,y:(m.t+B)/2,'text-anchor':'middle',class:'ax',transform:`rotate(-90 14 ${(m.t+B)/2})`},'수입유발계수 →'));
 const r0=pts.length>200?3:4.5;
 for(const r of pts){const c=svg('circle',{cx:sx(r.exp),cy:sy(r.mCoef),r:r0,class:GC[r.g]});c.append(svg('title',{},r.code+' '+r.name+'\n수출 비중 '+pct(r.exp)+' · 수입유발계수 '+r.mCoef.toFixed(3)+'\n'+GN[r.g]));s.append(c);}
 $('dep-chart').replaceChildren(s);
 legendEl($('dep-legend'),['exp','mix','dom'].map(g=>({cls:GC[g],label:GN[g]+' '+all.filter(r=>r.g===g).length+'개'})));
}
for(const id of ['dep-hi','dep-lo','dep-filter','dep-sort'])$(id).onchange=renderDependence;
$('dep-hi').oninput=renderDependence;$('dep-lo').oninput=renderDependence;$('dep-search').oninput=renderDependence;
$('dep-csv').onclick=()=>{if(!profRows.length)return;const [hi,lo]=depThresholds();saveCsv('io-2023-'+level+'-export-dependence.csv',[['산업코드','산업명','총산출_백만원','소비비중','투자비중','수출비중','수입유발계수','부가가치유발계수','후방연쇄','전방연쇄','유형'],...profRows.map(r=>[r.code,r.name,r.scale,r.cons??'',r.inv??'',r.exp??'',r.mCoef,r.vCoef,r.backward,r.forward,r.exp===null?GN.na:r.exp>=hi?GN.exp:r.exp<lo?GN.dom:GN.mix])]);};
