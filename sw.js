// 홈 화면 앱용 : 우리 파일만 잠깐 저장 (지도·브이월드 자료는 항상 새로 받음)
const V='sg-v235',FILES=['./','index.html','config.js','contacts.js','lx.js','manifest.webmanifest','icon-192.png','apt.html','tour.html','life.html','guide.html','gp.html','weather.js','cctv.js','mascot.js','market.js','school.js','dokdo.js','reb.js','sig.js','rv.js','transit.js'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(V).then(c=>c.addAll(FILES)).catch(()=>{}));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==V&&k!=='sg-data').map(k=>caches.delete(k)))));self.clients.claim()});
// 새 버전이 먼저 : 인터넷이 되면 항상 새 파일, 안 되면 저장해 둔 파일
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
  // 잘 안 바뀌는 자료(관광지·생활 시설 칸·공역·시장·시군 경계) : 저장해 둔 게 있으면 바로 보여 주고, 뒤에서 새것으로 바꿔 둠
  // 실거래(data/apt)·땅값 변동률(data/reb)·자료 점검은 여기서 빼서 항상 최신으로 받음
  if(/\/data\/(tour|life)\/|\/data\/(airspace|market|tour_courses|sgg)\./.test(u.pathname)){e.respondWith(caches.open('sg-data').then(x=>x.match(e.request).then(hit=>{const net=fetch(e.request,{cache:'no-cache'}).then(r=>{if(r.ok)x.put(e.request,r.clone());return r}).catch(()=>hit);return hit||net})));return}
  e.respondWith(fetch(e.request,{cache:'no-cache'}).then(r=>{const c=r.clone();caches.open(V).then(x=>x.put(e.request,c));return r}).catch(()=>caches.match(e.request)))});
