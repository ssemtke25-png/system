// 대중교통 : 내 땅 지도에 버스정류장·전철역 점을 띄움 (「대중교통」 단추)
//   · 지도를 동네가 보일 만큼 확대했을 때만(줌 16 이상) 화면에 걸친 칸 파일(data/life/b/위도칸_경도칸.json)만 받음 · 한 번 받은 칸은 기억
//   · 아이콘은 생활 탭과 같은 동그라미(🚌·🚇) · 화면 가운데서 가까운 300곳까지만 · 정류장을 누르면 그때만 실시간 도착을 물어봄 (config.js 의 BUS_URL)
(function(){
const map=window.__map,btn=document.getElementById('bTransit');if(!map||!btn)return;
const MINZ=16,CS=0.05,esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const st=document.createElement('style');st.textContent=`
.trp{font-size:13px}.trp b.tn{font-size:15px}.trp .tk{color:#008a17;font-size:12px;font-weight:700;margin-left:4px}.trp .tk.sub{color:#0e3d7e}.trp .trs{color:#555;margin-top:4px;line-height:1.45}
.arv{margin-top:8px;padding-top:8px;border-top:1px solid #e5e7eb;font-size:13px}.arh{display:flex;align-items:center;gap:6px;margin-bottom:4px}.arh small{color:#888;flex:1}.arvr{border:1px solid #cfd4dc;background:#fff;border-radius:50%;width:26px;height:26px;cursor:pointer;font-size:14px;line-height:1;padding:0}.arvr.spin{animation:arsp 1s linear infinite}@keyframes arsp{to{transform:rotate(360deg)}}
.arl{list-style:none;margin:0;padding:0}.arl li{display:flex;align-items:baseline;gap:6px;padding:4px 0;border-bottom:1px dashed #eceef2}.arl li:last-child{border-bottom:0}.arl .bn{font-weight:800;color:#008a17;min-width:36px}.arl .bt{color:#8a8f98;font-size:11px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0;flex:1}.arl .bw{margin-left:auto;text-align:right;white-space:nowrap}.arl .bw em{font-style:normal;font-weight:800;color:#1b2340}.arl .bw em.soon{color:#e03131}.arl li.off .bn{color:#9aa0a8}.arl li.off .bw{color:#aab0b8;font-size:12px}
.trpm span{display:flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:50%;background:#fff;border:3px solid;font-size:14px;line-height:1;box-shadow:0 1px 5px rgba(0,0,0,.45);box-sizing:border-box}.trpm.s span{width:30px;height:30px;font-size:16px}
.arvm{border:0;background:none;color:#1a5fd0;font-weight:700;cursor:pointer;padding:4px 0;font-size:12px}.arx{margin:4px 0;color:#666}.arvn{color:#999;font-size:11px;display:block;margin-top:2px}`;
document.head.appendChild(st);
const IB=L.divIcon({className:'trpm',iconSize:[26,26],iconAnchor:[13,13],html:'<span style="border-color:#008a17">🚌</span>'}),IS=L.divIcon({className:'trpm s',iconSize:[30,30],iconAnchor:[15,15],html:'<span style="border-color:#0e3d7e">🚇</span>'}),G=L.layerGroup(),cells={},drawn=new Set();let on=false,SUB=null,told=false;
const MOB=()=>matchMedia('(max-width:860px),(max-height:520px)').matches;   // 휴대폰 : 말풍선을 오른쪽 지도 단추 왼편에 맞춤
const get=u=>fetch(u).then(r=>r.ok?r.json():null).catch(()=>null);
// 버스 : [이름, 경도, 위도, 노선(' · '), 정류장ID('|'), 도시코드('|')]
function busPop(r){const AR=!!(r[4]&&r[5]&&window.BUS_URL),rs=r[3]?r[3].split(' · '):[];
  return `<div class="trp"><b class="tn">${esc(r[0])}</b><span class="tk">🚌 버스정류장</span>`
    +(!AR&&rs.length?`<div class="trs">${esc(rs.slice(0,12).join(' · '))}${rs.length>12?` 외 ${rs.length-12}개 노선`:''}</div>`:'')
    +(AR?'<div class="arv"><div class="arh"><b>🚌 실시간 도착</b><small>불러오는 중…</small></div></div>':'')+'</div>'}
function addBus(r){const k='b'+r[1]+','+r[2]+r[0];if(drawn.has(k))return;drawn.add(k);
  const m=L.marker([r[2],r[1]],{icon:IB,keyboard:false});
  if(!MOB())m.bindTooltip(esc(r[0]),{direction:'top',offset:[0,-4]});
  m.on('mouseover',()=>busPre(r[4],r[5]));m.on('click',()=>{const pb=document.createElement('div');pb.innerHTML=busPop(r);   // 요소로 넣어야 pp.update() 때 내용이 처음 글로 되돌아가지 않음
    const pp=L.popup(MOB()?{maxWidth:innerWidth-180,minWidth:Math.min(200,innerWidth-180),autoPanPaddingTopLeft:[12,80],autoPanPaddingBottomRight:[118,20],offset:[0,-6]}:{maxWidth:300,autoPanPadding:[20,20],offset:[0,-6]}).setLatLng([r[2],r[1]]).setContent(pb).openOn(map);
    const el=pb.querySelector('.arv');if(el)arv(r,el,pp)});
  G.addLayer(m)}
function addSub(s){const k='s'+s.n;if(drawn.has(k))return;drawn.add(k);
  const m=L.marker([s.y,s.x],{icon:IS,keyboard:false,zIndexOffset:500});
  if(!MOB())m.bindTooltip('🚇 '+esc(s.n),{direction:'top',offset:[0,-6]});
  const LT=isLocalMetro(s.l);  const SA=!!(window.BUS_URL&&inSeoul(s.x,s.y));if(SA)m.on('mouseover',()=>subGet(s.n));
  m.on('click',()=>{const pb=document.createElement('div');pb.innerHTML=`<div class="trp"><b class="tn">${esc(s.n)}</b><span class="tk sub">🚇 전철역</span>${s.l?`<div class="trs">${esc(s.l)}</div>`:''}${SA?'<div class="arv">🚇 실시간 도착 불러오는 중…</div>':''}${LT?'<div class="arv">🚇 열차 시간표 불러오는 중…</div>':''}</div>`;
    const pp=L.popup(MOB()?{maxWidth:innerWidth-180,minWidth:Math.min(200,innerWidth-180),autoPanPaddingTopLeft:[12,80],autoPanPaddingBottomRight:[118,20],offset:[0,-8]}:{maxWidth:320,autoPanPadding:[20,20],offset:[0,-8]}).setLatLng([s.y,s.x]).setContent(pb).openOn(map);
    if(SA)subArv(s.n,pb.querySelector('.arv'),pp);if(LT)sttArv(s.n,s.l,pb.querySelector('.arv'),pp)});
  G.addLayer(m)}
// 실시간 도착 : 생활 탭과 같은 모양 (노선 하나에 한 줄 · 오는 노선이 위)
// 실시간 도착 받기 : 같은 정류장은 20초 동안 다시 묻지 않음 (말풍선 다시 열면 바로 나옴) · 마우스를 올리면 미리 물어 둠
const BC=new Map();
function busGet(c,id,fresh){const k=c+':'+id,o=BC.get(k);if(!fresh&&o&&Date.now()-o.t<20000)return o.p;const hd={};
  if(window.SUPABASE_ANON){hd.apikey=SUPABASE_ANON;hd.Authorization='Bearer '+SUPABASE_ANON}
  const t0=performance.now(),p=fetch(BUS_URL+(c==='SUBWAY'?'?subway='+encodeURIComponent(id):'?city='+encodeURIComponent(c)+'&node='+encodeURIComponent(id)),{headers:hd,signal:AbortSignal.timeout?AbortSignal.timeout(18000):undefined}).then(x=>x.json())
    .then(j=>{console.log('실시간 도착',c,id,Math.round(performance.now()-t0)+'ms');return j}).catch(e=>{console.warn('실시간 도착 못 받음',id,e);BC.delete(k);return null});
  if(BC.size>300)BC.clear();BC.set(k,{t:Date.now(),p});return p}
function busQ(ids,cs){const I=String(ids).split('|'),C=String(cs).split('|'),P=I.map((id,i)=>[C[i]||C[0],id]).filter(x=>x[1]),Q=[],qc=new Set();
  for(const x of P)if(Q.length<3&&!qc.has(x[0])){qc.add(x[0]);Q.push(x)}for(const x of P)if(Q.length<3&&!Q.includes(x))Q.push(x);return Q}   // 도시마다 하나씩 먼저 (최대 3곳)
function busPre(ids,cs){if(ids&&cs&&window.BUS_URL)busQ(ids,cs).forEach(([c,id])=>busGet(c,id))}
// 서울 지하철 실시간 도착 (서울 구간 역만) : 호선·방향마다 한 줄 · 가장 빠른 열차와 다음 열차
const inSeoul=(x,y)=>y>37.41&&y<37.72&&x>126.76&&x<127.19;
function subGet(n,fresh){return busGet('SUBWAY',n,fresh)}
async function subArv(n,el,pp,fresh){const j=await busGet('SUBWAY',n,fresh);if(!document.body.contains(el))return;
  const tm=new Date().toTimeString().slice(0,5),L0=(j&&j.list)||[],G=new Map();
  for(const x of L0){const k=x.line+'|'+x.ud;if(!G.has(k))G.set(k,[]);G.get(k).push(x)}
  const sec=x=>x.t>=0?x.t:/도착|진입/.test(x.msg)?0:/전역/.test(x.msg)?90:(m=>m?+m[1]*120:9999)(x.msg.match(/\[(\d+)\]번째/));
  const rows=[...G.values()].map(a=>a.sort((p,q)=>sec(p)-sec(q))).sort((a,b)=>a[0].line.localeCompare(b[0].line,'ko')||sec(a[0])-sec(b[0]));
  const when=x=>x.t>=0?(x.t<60?'<em class="soon">곧 도착</em>':`<em>${Math.round(x.t/60)}분</em>`):`<em${/도착|진입/.test(x.msg)?' class="soon"':''}>${esc(x.msg.replace(/\s*\(.*\)$/,'').replace(/\[(\d+)\]번째 전역/,'$1정거장 전'))}</em>`;
  const line=a=>{const x=a[0],d=x.dir.replace(/\s*-\s*/,' (').replace(/방면$/,'방면)').replace(/\($/,'');return `<li><span class="bn" style="color:#0e3d7e">${esc(x.line)}</span><small class="bt">${esc(d||x.ud)}</small><span class="bw">${when(x)}${x.last?'<small> · 막차</small>':''}${a[1]&&a[1].t>=0?`<small> · 다음 ${Math.max(1,Math.round(a[1].t/60))}분</small>`:''}</span></li>`};
  el.innerHTML=`<div class="arh"><b>🚇 실시간 도착</b><small>${tm} 기준</small><button type="button" class="arvr" title="다시 보기" aria-label="다시 보기">↻</button></div>`
    +(!j||j.error?'<p class="arx">실시간 정보를 받지 못했어요</p>':rows.length?`<ul class="arl">${rows.map(line).join('')}</ul>`:'<p class="arx">지금 오고 있는 열차 정보가 없어요</p>')
    +'<small class="arvn">서울시 지하철 도착 정보예요 (서울 구간 역만)</small>';
  el.querySelector('.arvr').onclick=e=>{e.stopPropagation();e.preventDefault();el.querySelector('.arvr').classList.add('spin');subArv(n,el,pp,true)};
  pp.update()}
// 지방 도시철도 (부산·대구·대전·광주·김해) : 시간표 파일로 '다음 열차'를 계산 (실시간 아님)
const isLocalMetro=l=>/부산|대구|대전|광주|김해/.test(String(l||''));
const STT={};
async function sttArv(n,lines,el,pp){const u='data/life/stt/'+encodeURIComponent(n)+'.json';
  const j=await (STT[u]=STT[u]||fetch(u).then(r=>r.ok?r.json():null).catch(()=>null));if(!document.body.contains(el))return;
  const cs=String(lines||'').match(/부산|대구|대전|광주|김해/g)||[],now=new Date(),dw=now.getDay(),dk=dw===6?'2':dw===0?'3':'1',cur=now.getHours()*60+now.getMinutes();
  const mn=t=>{let m=+t.slice(0,2)*60+ +t.slice(2,4);if(m<180)m+=1440;return m};   // 새벽 0~3시 열차는 다음날로
  const rows=[];
  for(const x of (j&&j.L)||[]){if(cs.length&&!cs.some(c=>x.ln.includes(c)))continue;
    const k=x.d[dk]?dk:x.d['1']?'1':Object.keys(x.d)[0];if(!k)continue;const T=x.d[k],E=x.e[k]||[];const nx=[];
    for(let i=0;i<T.length&&nx.length<2;i++){const m=mn(T[i]);if(m>=cur)nx.push({m,t:T[i],to:x.dn[E[i]]||''})}
    rows.push({ln:x.ln.replace(/도시철도\s*/,''),ud:x.ud==='U'?'상행':'하행',nx})}
  rows.sort((a,b)=>a.ln.localeCompare(b.ln,'ko')||(a.nx[0]?a.nx[0].m:9e9)-(b.nx[0]?b.nx[0].m:9e9));
  const hm=t=>t.slice(0,2)+':'+t.slice(2,4);
  const line=r=>{const a=r.nx[0],b=r.nx[1];return `<li${a?'':' class="off"'}><span class="bn" style="color:#0e3d7e">${esc(r.ln)}</span><small class="bt">${esc(a&&a.to?a.to+'행':r.ud)}</small><span class="bw">${a?(a.m-cur<1?'<em class="soon">곧 출발</em>':`<em>${a.m-cur}분</em>`)+`<small> (${hm(a.t)})</small>`+(b?`<small> · 다음 ${b.m-cur}분</small>`:''):'오늘 운행 끝'}</span></li>`};
  el.innerHTML=`<div class="arh"><b>🚇 열차 시간표</b><small>${now.toTimeString().slice(0,5)} 기준 · ${dk==='1'?'평일':dk==='2'?'토요일':'일요일·공휴일'}</small></div>`
    +(rows.length?`<ul class="arl">${rows.map(line).join('')}</ul>`:'<p class="arx">이 역 시간표가 아직 없어요</p>')
    +'<small class="arvn">시간표 기준이라 실제 도착과 다를 수 있어요 · 공휴일은 요일 기준으로 보여요</small>';
  pp.update()}
async function arv(r,el,pp){const Q=busQ(r[4],r[5]),rs=Q.map(()=>undefined),fresh=!!arv.fresh;arv.fresh=false;
  let left=Q.length;Q.forEach(([c,id],i)=>busGet(c,id,fresh).then(j=>{rs[i]=j;left--;if(document.body.contains(el))draw()}));   // 먼저 온 도시부터 바로 그림 (느린 도시를 기다리지 않음)
  function draw(){if(left&&rs.every(j=>j===undefined))return;
  const A=[],seen=new Set();rs.forEach(j=>(j&&j.list||[]).forEach(b=>{const q=b.no+'_'+b.t;if(!seen.has(q)){seen.add(q);A.push(b)}}));A.sort((a,b)=>a.t-b.t);
  const tm=new Date().toTimeString().slice(0,5),bad=!left&&rs.every(j=>!j||j.error);
  const key=t=>String(t).replace(/^(농어촌|일반|좌석|간선|지선|마을|급행|광역|순환|직행|시내|시외|공항|심야|맞춤)\s*/,'').replace(/\s+/g,'').toUpperCase();
  const R=(r[3]?r[3].split(' · '):[]).map(t=>{const m=t.match(/^(\S+)\s+(.+)$/);return{ty:m&&!/\d/.test(m[1])?m[1]:'',no:m&&!/\d/.test(m[1])?m[2]:t,k:key(t)}});
  rs.forEach(j=>(j&&j.routes||[]).forEach(no=>{const k=key(no);if(!R.some(x=>x.k===k))R.push({ty:'',no:String(no),k})}));   // 서울 버스 : 노선 목록을 응답에서 받음
  const used=new Set(),rows=[];
  for(const b of A){const k=key(b.no),hit=R.find(x=>x.k===k);if(used.has(k)){const pr=rows.find(x=>x.k===k);if(pr&&!pr.nx)pr.nx=b;continue}used.add(k);rows.push({k,no:hit?hit.no:b.no,ty:hit?hit.ty:(b.tp||'').replace(/버스$/,''),b})}
  for(const x of R)if(!used.has(x.k)){used.add(x.k);rows.push({k:x.k,no:x.no,ty:x.ty})}
  const when=b=>b.t<60?'<em class="soon">곧 도착</em>':`<em>${Math.round(b.t/60)}분</em>${b.n?` · ${b.n}정류장 전`:''}`;
  const line=x=>{const m=String(x.no).match(/^([^\[]+)\[(.+)\]$/),no=m?m[1]:x.no,sub=[x.ty,m&&m[2]].filter(Boolean).join(' · ');   // 401[농성동맞춤노선(평일,오전)] → 번호는 크게, 괄호 안은 작게
    return `<li${x.b?'':' class="off"'}><span class="bn">${esc(no)}</span>${sub?`<small class="bt">${esc(sub)}</small>`:''}<span class="bw">${x.b?when(x.b)+(x.nx?`<small> · 다음 ${Math.max(1,Math.round(x.nx.t/60))}분</small>`:''):'도착 정보 없음'}</span></li>`};
  const N=8,more=rows.length-N;
  el.innerHTML=`<div class="arh"><b>🚌 실시간 도착</b><small>${tm} 기준${left?' · 더 받는 중…':''}</small><button type="button" class="arvr" title="다시 보기" aria-label="다시 보기">↻</button></div>`
    +(bad?'<p class="arx">실시간 정보를 받지 못했어요</p>':rows.length?`<ul class="arl">${rows.slice(0,N).map(line).join('')}</ul>`+(more>0?`<ul class="arl arm" hidden>${rows.slice(N).map(line).join('')}</ul><button type="button" class="arvm">노선 ${more}개 더 보기 ▾</button>`:''):'<p class="arx">지금 오고 있는 버스 정보가 없어요</p>')
    +'<small class="arvn">버스 위치로 어림한 시간이에요</small>';
  el.querySelector('.arvr').onclick=e=>{L.DomEvent.stop(e);el.querySelector('.arvr').classList.add('spin');arv.fresh=true;arv(r,el,pp)};
  const mb=el.querySelector('.arvm');if(mb)mb.onclick=e=>{L.DomEvent.stop(e);const u=el.querySelector('.arm');u.hidden=!u.hidden;mb.textContent=u.hidden?`노선 ${more}개 더 보기 ▾`:'접기 ▴';pp.update()};
  pp.update()}}
// 화면에 걸친 칸만 받아서 그림
let seq=0;
async function load(){if(!on)return;const z=map.getZoom();
  if(z<MINZ){if(map.hasLayer(G))map.removeLayer(G);if(!told&&window.tip){told=true;tip('지도를 조금 더 확대하면 버스정류장·전철역이 보여요')}return}
  if(!map.hasLayer(G))G.addTo(map);const s=++seq,b=map.getBounds(),ks=[];
  for(let i=Math.floor(b.getSouth()/CS);i<=Math.floor(b.getNorth()/CS);i++)for(let j=Math.floor(b.getWest()/CS);j<=Math.floor(b.getEast()/CS);j++)ks.push(i+'_'+j);
  if(ks.length>9)return;
  await Promise.all(ks.map(k=>cells[k]?cells[k]:(cells[k]=get('data/life/b/'+k+'.json').then(d=>d||[]))));
  if(s!==seq||!on)return;
  G.clearLayers();drawn.clear();   // 화면 둘레 점만 남김 (멀리 간 자리 점은 지움)
  const c=map.getCenter(),V=[];for(const k of ks)(await cells[k]).forEach(r=>{if(b.pad(.1).contains([r[2],r[1]]))V.push(r)});
  if(V.length>300)V.sort((p,q)=>Math.hypot(p[2]-c.lat,p[1]-c.lng)-Math.hypot(q[2]-c.lat,q[1]-c.lng));V.slice(0,300).forEach(addBus);   // 그림 점은 화면 가운데서 가까운 300곳까지
  if(!SUB){SUB=get('data/life/subway.json').then(d=>{const m={};for(const r of d||[]){const o=m[r[0]];if(o&&Math.abs(o.y-r[3])<.01&&Math.abs(o.x-r[2])<.01){for(const l of String(r[1]).split(' · '))if(l&&!o.ls.includes(l))o.ls.push(l)}else m[o?r[0]+'@'+r[2]:r[0]]={n:r[0],x:r[2],y:r[3],ls:String(r[1]).split(' · ').filter(Boolean)}}return Object.values(m).map(o=>({n:o.n,x:o.x,y:o.y,l:o.ls.join(' · ')}))})}
  (await SUB).forEach(o=>{if(b.pad(.2).contains([o.y,o.x]))addSub(o)})}
function set(v){on=v;btn.setAttribute('aria-pressed',v);if(v){if(map.getZoom()<MINZ&&window.tip)tip('지도를 조금 더 확대하면 버스정류장·전철역이 보여요'),told=true;load()}else{seq++;map.removeLayer(G)}}
btn.addEventListener('click',()=>set(!on));
map.on('moveend',()=>{clearTimeout(load._t);load._t=setTimeout(load,150)});
})();
