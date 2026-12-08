// 버스·지하철 실시간 도착 (Supabase Edge Function · 누구나 부를 수 있는 읽기 전용)
//   ?city=도시코드&node=정류장ID   → 국토교통부 TAGO 버스도착정보 (전국, 서울 제외)
//   ?city=SEOUL&node=정류소번호(5자리) → 서울시 버스도착정보 (정류소정보조회 getStationByUid)
//   ?subway=역이름                → 서울시 지하철 실시간 도착정보 (서울 구간 역만)
// 인증키는 이 함수의 비밀값에만 있고 사이트에는 드러나지 않아요.
//   DATA_GO_KR_KEY   : 공공데이터포털 Encoding 키 (TAGO·서울 버스 둘 다 이 키, 서울 버스는 활용신청만 따로)
//   SEOUL_SUBWAY_KEY : 서울 열린데이터광장 「실시간 지하철」 인증키
// 같은 정류장·역은 20초 동안 한 번만 물어봐요 (호출 수 아끼기).
const KEY = Deno.env.get('DATA_GO_KR_KEY') ?? '';
const SUB = Deno.env.get('SEOUL_SUBWAY_KEY') ?? '';
const H = {
  'access-control-allow-origin': '*',
  'access-control-allow-headers': 'authorization, apikey, content-type, x-client-info',
  'content-type': 'application/json; charset=utf-8',
  'cache-control': 'public, max-age=15',
};
const cache = new Map<string, { t: number; b: string }>();
const out = (o: unknown, status = 200) => new Response(JSON.stringify(o), { status, headers: H });
const keep = (k: string, o: unknown) => { const b = JSON.stringify(o); if (cache.size > 3000) cache.clear(); cache.set(k, { t: Date.now(), b }); return new Response(b, { headers: H }); };
async function get(urls: string[], ms = 7000) {   // 앞 주소가 안 되면 다음 주소로
  for (const u of urls) { try { const r = await fetch(u, { signal: AbortSignal.timeout(ms) }); const t = await r.text(); if (t) return t; } catch (_) { /* 다음 */ } }
  return '';
}

// 서울 버스 : "3분12초후[2번째 전]" · "곧 도착" · "출발대기" · "운행종료" 같은 안내문을 초·정류장 수로 바꿈
const STP: Record<string, string> = { '1': '공항버스', '2': '마을버스', '3': '간선버스', '4': '지선버스', '5': '순환버스', '6': '광역버스', '7': '인천버스', '8': '경기버스', '0': '공용버스' };
function seoulMsg(m: string) {
  m = String(m ?? '');
  if (!m || /운행종료|출발대기|회차지|정보없음|도착정보 없음/.test(m)) return null;
  if (/곧 도착/.test(m)) return { t: 30, n: (m.match(/\[(\d+)번째/) || [, '1'])[1] };
  const mm = m.match(/(\d+)분/), ss = m.match(/(\d+)초/), nn = m.match(/\[(\d+)번째/);
  if (!mm && !ss) return null;
  return { t: (mm ? +mm[1] * 60 : 0) + (ss ? +ss[1] : 0), n: nn ? nn[1] : '0' };
}
async function seoulBus(ars: string) {
  const q = `serviceKey=${KEY}&arsId=${ars}&resultType=json`;
  const txt = await get([`http://ws.bus.go.kr/api/rest/stationinfo/getStationByUid?${q}`, `https://ws.bus.go.kr/api/rest/stationinfo/getStationByUid?${q}`]);
  let d: any; try { d = JSON.parse(txt); } catch { return { error: '서울 버스 정보를 받지 못했어요', raw: txt.slice(0, 160) }; }
  const h = d?.msgHeader ?? {};
  if (h.headerCd && String(h.headerCd) !== '0' && String(h.headerCd) !== '4') return { error: '서울 버스 오류 ' + h.headerCd + ' ' + (h.headerMsg ?? '') };
  let it = d?.msgBody?.itemList ?? []; if (!Array.isArray(it)) it = [it];
  const list: any[] = [];
  for (const x of it) {
    const no = String(x.rtNm ?? ''); if (!no) continue;
    const tp = STP[String(x.routeType ?? '')] ?? '';
    for (const m of [x.arrmsg1, x.arrmsg2]) { const a = seoulMsg(m); if (a) list.push({ no, t: a.t, n: +a.n || 0, tp }); }
    if (!list.some((y) => y.no === no)) list.push({ no, t: -1, n: 0, tp });   // 지금 오는 차가 없어도 노선 이름은 알려 줌 (화면에서 '도착 정보 없음')
  }
  return { at: Date.now(), list: list.filter((x) => x.t >= 0).sort((a, b) => a.t - b.t), routes: [...new Set(list.map((x) => x.no))] };
}

// 서울 지하철 : 호선 번호 → 이름
const LN: Record<string, string> = { '1001': '1호선', '1002': '2호선', '1003': '3호선', '1004': '4호선', '1005': '5호선', '1006': '6호선', '1007': '7호선', '1008': '8호선', '1009': '9호선',
  '1061': '중앙선', '1063': '경의중앙선', '1065': '공항철도', '1067': '경춘선', '1075': '수인분당선', '1077': '신분당선', '1092': '우이신설선', '1093': '서해선', '1081': '경강선', '1032': 'GTX-A' };
async function seoulSubway(name: string) {
  const tries = [...new Set([name, name.replace(/역$/, ''), name.replace(/\(.*\)/, '').replace(/역$/, '').trim()])].filter(Boolean);
  let rows: any[] = [], err = '';
  for (const n of tries) {
    const p = `${SUB}/json/realtimeStationArrival/0/40/${encodeURIComponent(n)}`;
    const txt = await get([`http://swopenapi.seoul.go.kr/api/subway/${p}`, `https://swopenapi.seoul.go.kr/api/subway/${p}`]);
    let d: any; try { d = JSON.parse(txt); } catch { err = '지하철 정보를 받지 못했어요'; continue; }
    const e = d?.errorMessage ?? d?.RESULT ?? {};
    if (e.code && !/INFO-000/.test(e.code)) { err = (e.code + ' ' + (e.message ?? '')).trim(); if (/INFO-200/.test(e.code)) continue; break; }   // INFO-200 : 그런 역 없음 → 다음 이름으로
    rows = d?.realtimeArrivalList ?? []; if (rows.length) break;
  }
  if (!rows.length && err && !/INFO-200/.test(err)) return { error: err };
  const now = Date.now();
  const list = rows.map((x: any) => {
    const made = Date.parse(String(x.recptnDt ?? '').replace(' ', 'T') + '+09:00'), lag = isNaN(made) ? 0 : Math.max(0, Math.round((now - made) / 1000));   // 정보가 만들어진 뒤 지난 시간만큼 당김
    const t = +x.barvlDt > 0 ? Math.max(0, +x.barvlDt - lag) : -1;
    return { line: LN[String(x.subwayId)] ?? String(x.subwayId ?? ''), dir: String(x.trainLineNm ?? ''), ud: String(x.updnLine ?? ''), t, msg: String(x.arvlMsg2 ?? ''), at: String(x.arvlMsg3 ?? ''), last: String(x.lstcarAt ?? '') === '1' };
  });
  return { at: now, list };
}

Deno.serve(async (req) => {
  if (req.method === 'OPTIONS') return new Response('ok', { headers: H });
  const q = new URL(req.url).searchParams;
  const sw = (q.get('subway') ?? '').trim();
  if (sw) {
    if (sw.length > 30 || /[<>"'&/\\]/.test(sw)) return out({ error: '역 이름이 이상해요' }, 400);
    if (!SUB) return out({ error: '지하철 인증키가 설정되지 않았어요' }, 500);
    const k = 'S:' + sw, c = cache.get(k); if (c && Date.now() - c.t < 20000) return new Response(c.b, { headers: H });
    return keep(k, await seoulSubway(sw));
  }
  const city = q.get('city') ?? '', node = q.get('node') ?? '';
  if (!KEY) return out({ error: '인증키가 설정되지 않았어요' }, 500);
  if (city === 'SEOUL') {
    if (!/^\d{5}$/.test(node)) return out({ error: '정류소 번호가 이상해요' }, 400);
    const k = 'B:' + node, c = cache.get(k); if (c && Date.now() - c.t < 20000) return new Response(c.b, { headers: H });
    return keep(k, await seoulBus(node));
  }
  if (!/^\d{2,6}$/.test(city) || !/^[A-Za-z0-9_]{3,24}$/.test(node)) return out({ error: '정류장 정보가 이상해요' }, 400);
  const k = city + ':' + node, c = cache.get(k);
  if (c && Date.now() - c.t < 20000) return new Response(c.b, { headers: H });
  const p = new URLSearchParams({ cityCode: city, nodeId: node, _type: 'json', numOfRows: '60', pageNo: '1' });
  const path = `/1613000/ArvlInfoInqireService/getSttnAcctoArvlPrearngeInfoList?serviceKey=${KEY}&${p}`;
  const txt = await get([`http://apis.data.go.kr${path}`, `https://apis.data.go.kr${path}`]);
  let d: any;
  try { d = JSON.parse(txt); } catch { return out({ error: '버스 정보를 받지 못했어요', raw: txt.slice(0, 120) }, 502); }
  const h = d?.response?.header ?? {};
  if (h.resultCode && !['00', '0000'].includes(String(h.resultCode))) return out({ error: '버스 정보 오류 ' + h.resultCode + ' ' + (h.resultMsg ?? '') }, 502);
  let it = d?.response?.body?.items?.item ?? [];
  if (!Array.isArray(it)) it = [it];
  const list = it.map((x: any) => ({ no: String(x.routeno ?? ''), t: +x.arrtime || 0, n: +x.arrprevstationcnt || 0, tp: String(x.routetp ?? '') }))
    .filter((x: any) => x.no).sort((a: any, b: any) => a.t - b.t);
  return keep(k, { at: Date.now(), list });
});
