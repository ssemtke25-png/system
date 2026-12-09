# 전국 생활 시설(마트·편의점·약국·병원 등) 모으기 (소상공인시장진흥공단_상가(상권)정보, 공공데이터포털)
#
# 사용법
#   python scripts/store_fetch.py        ← 이어 받을 게 있으면 이어서, 없으면 분기 첫 달 5일에만 새로 시작
#   python scripts/store_fetch.py new    ← 지금 새로 받기 시작
#
# 결과
#   data/life/s/{위도×20}_{경도×20}.json ← 0.05도(약 5km) 칸마다 [이름, 종류, 경도, 위도]
#   data/life/b/…                       ← 버스정류장 [이름, 경도, 위도] (같은 칸)
#   * 파일로 시작할 때 : data/life/src/stores.json.gz · bus.json.gz 를 올리고 'file'로 실행
#   data/life/_store_progress.json   ← 이어 받기 기록 (다 끝나면 지워짐)
#   * 바뀐 칸 파일만 덮어써서 저장소 기록이 불어나지 않게 함
import os, sys, json, time, datetime, glob, re, urllib.request, urllib.parse
import kr_relay  # noqa: F401  (해외 서버에서 정부 사이트를 받을 때 서울 중계소를 거침)

KEY = os.environ.get('DATA_GO_KR_KEY', '').strip()
ARG = sys.argv[1] if len(sys.argv) > 1 else 'auto'
BUDGET = int(os.environ.get('STORE_BUDGET', '900'))
URL = 'https://apis.data.go.kr/B553077/api/open/sdsc2/storeListInDong'
OUT = os.path.join(os.path.dirname(__file__), '..', 'data', 'life')
SDIR = os.path.join(OUT, 's')
PROG = os.path.join(OUT, '_store_progress.json')
TMP = os.path.join(OUT, '_store_tmp')          # 받는 중인 시군구별 임시 파일 (다 받으면 칸 파일로 합침)

# 생활 시설 종류 : 상권업종 소분류 이름으로 고름 (분류 코드가 바뀌어도 버티게) · 생활 화면(life.html)의 종류와 똑같이 맞춤
KINDS = [   # 순서가 중요 : 앞에서 먼저 맞는 종류로 들어감 (동물병원 → 병원보다 먼저, 필라테스 학원 → 학원보다 먼저, 반찬 → 식료품보다 먼저)
    ('vet', re.compile(r'동물병원|동물의원|수의')),
    ('pharm', re.compile(r'약국')),
    ('hosp', re.compile(r'(종합|일반|요양|한방|치과)?병원')),
    ('clinic', re.compile(r'의원|치과|한의원|보건소|보건지소|보건진료소')),
    ('conv', re.compile(r'편의점')),
    ('food', re.compile(r'정육|반찬|과일|채소|청과')),
    ('mart', re.compile(r'대형마트|슈퍼마켓|식료품 ?소매|농협|하나로')),
    ('fitness', re.compile(r'헬스|피트니스|필라테스|요가|크로스핏|체력단련')),
    ('academy', re.compile(r'학원|교습소')),
    ('laundry', re.compile(r'세탁|빨래방')),
    ('fuel', re.compile(r'주유소|충전소')),
]

# 시군구 코드 : 실거래 스크립트의 목록을 그대로 씀
def sgg_list():
    src = open(os.path.join(os.path.dirname(__file__), 'apt_fetch.py'), encoding='utf-8').read()
    block = src[src.index('SGG = ['):src.index('# 행정구역이 바뀐 곳')]
    return re.findall(r"'(\d{5})'", block)

calls = 0
class OutOfBudget(Exception): pass

def call(sgg, page):
    global calls
    if calls >= BUDGET: raise OutOfBudget()
    q = urllib.parse.urlencode({'serviceKey': KEY, 'divId': 'signguCd', 'key': sgg, 'numOfRows': 1000, 'pageNo': page, 'type': 'json'})
    for t in range(4):
        try:
            calls += 1
            with urllib.request.urlopen(URL + '?' + q, timeout=40) as r: txt = r.read().decode('utf-8', 'replace'); break
        except Exception as e:
            if getattr(e, 'code', None) == 429: print('오늘 호출 한도(429)에 닿았어요.'); raise OutOfBudget()
            print('  재시도', sgg, page, e); time.sleep(3 + 5 * t)
    else:
        print('응답이 계속 없어서 오늘은 여기까지'); raise OutOfBudget()
    if call.first: print('첫 응답 예시:', txt[:400]); call.first = False
    try: d = json.loads(txt)
    except ValueError:
        if 'LIMITED' in txt or 'EXCEEDS' in txt: print('오늘 호출 한도에 닿았어요.'); raise OutOfBudget()
        if '<returnReasonCode>04<' in txt: print('서버가 응답을 못 하고 있어요(04). 내일 이어서 받아요.'); raise OutOfBudget()
        raise SystemExit(f'{sgg} 응답이 JSON이 아니에요 (인증키·활용신청 확인): {txt[:400]}')
    h = d.get('header', {}) or d.get('response', {}).get('header', {})
    code = str(h.get('resultCode', ''))
    if code in ('03',):  # 자료 없음
        return [], 0
    if code not in ('00', '0000', ''):
        raise SystemExit(f'{sgg} 오류 {code} {h.get("resultMsg")}')
    b = d.get('body', {}) or d.get('response', {}).get('body', {})
    items = b.get('items') or []
    if isinstance(items, dict): items = items.get('item', [])
    return (items if isinstance(items, list) else [items]), int(b.get('totalCount') or 0)
call.first = True

def kind_of(it):
    name = ' '.join(str(it.get(k) or '') for k in ('indsSclsNm', 'indsMclsNm'))
    for k, rx in KINDS:
        if rx.search(name): return k
    return None

def fetch_sgg(sgg):
    rows, page, got = [], 1, 0
    while True:
        items, total = call(sgg, page)
        for it in items:
            k = kind_of(it)
            if not k: continue
            try: x, y = round(float(it.get('lon')), 6), round(float(it.get('lat')), 6)
            except (TypeError, ValueError): continue
            if not (124 < x < 132 and 33 < y < 39): continue
            rows.append([str(it.get('bizesNm') or '').strip(), k, x, y])
        got += len(items)
        if got >= total or not items: return rows
        page += 1; time.sleep(0.15)

G = 20   # 칸 크기 1/20도
def cell(x, y): return f'{int(y * G)}_{int(x * G)}'

def build_grid():
    # 시군구 임시 파일을 모아 칸 파일로 → 내용이 바뀐 칸만 덮어씀
    cells = {}; med = medical()
    for f in glob.glob(os.path.join(TMP, '*.json')):
        for r in json.load(open(f, encoding='utf-8')):
            if med and r[1] in MEDK: continue          # 약국·병의원은 심평원 자료로 (전화번호 있음)
            cells.setdefault(cell(r[2], r[3]), []).append(r)
    for r in med or []: cells.setdefault(cell(r[2], r[3]), []).append(r)
    for rows in cells.values(): rows.sort(key=lambda r: (r[1], r[0]))
    changed = write_cells(cells, SDIR)
    json.dump({'updated': datetime.date.today().isoformat(), 'cells': len(cells), 'count': sum(len(v) for v in cells.values()), 'medical': med_hash(), 'routes': route_hash()},
              open(os.path.join(OUT, 'store_index.json'), 'w', encoding='utf-8'), ensure_ascii=False)
    return len(cells), changed

SRCD = os.path.join(OUT, 'src')   # 파일로 시작할 때 올리는 곳 : stores.json.gz · bus.json.gz
MEDF = os.path.join(SRCD, 'medical.json.gz')   # 건강보험심사평가원 병의원·약국 (scripts/make_medical.py 로 만듦)
MEDK = {'pharm', 'clinic', 'hosp'}
def med_hash():
    import hashlib
    return hashlib.md5(open(MEDF, 'rb').read()).hexdigest() if os.path.exists(MEDF) else ''
def medical():
    import gzip
    return json.load(gzip.open(MEDF, 'rt', encoding='utf-8')) if os.path.exists(MEDF) else None
def route_hash():
    import hashlib
    f = os.path.join(SRCD, 'busroutes.json.gz')
    return hashlib.md5(open(f, 'rb').read()).hexdigest() if os.path.exists(f) else ''
def med_changed():
    ix = os.path.join(OUT, 'store_index.json')
    old = json.load(open(ix, encoding='utf-8')) if os.path.exists(ix) else {}
    return med_hash() != old.get('medical', '') or route_hash() != old.get('routes', '')

def write_cells(cells, d):
    os.makedirs(d, exist_ok=True); changed = 0
    for k, rows in cells.items():
        body = json.dumps(rows, ensure_ascii=False, separators=(',', ':'))
        p = os.path.join(d, f'{k}.json')
        if os.path.exists(p) and open(p, encoding='utf-8').read() == body: continue
        open(p, 'w', encoding='utf-8').write(body); changed += 1
    for p in glob.glob(os.path.join(d, '*.json')):
        if os.path.basename(p)[:-5] not in cells: os.remove(p); changed += 1
    return changed

def from_file():
    import gzip
    st = os.path.join(SRCD, 'stores.json.gz')
    if os.path.exists(st):
        rows = json.load(gzip.open(st, 'rt', encoding='utf-8'))
        for f in glob.glob(os.path.join(TMP, '*.json')): os.remove(f)
        os.makedirs(TMP, exist_ok=True)
        json.dump(rows, open(os.path.join(TMP, 'file.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        cells, changed = build_grid(); print(f'생활 시설 {len(rows):,}곳 (약국·병의원은 심평원 {len(medical() or []):,}곳으로) → 칸 {cells}개 (바뀐 칸 {changed}개)')
        import shutil; shutil.rmtree(TMP, ignore_errors=True)   # 임시 파일은 저장소에 남기지 않음
    bu = os.path.join(SRCD, 'bus.json.gz')
    if os.path.exists(bu):
        rows = json.load(gzip.open(bu, 'rt', encoding='utf-8')); cells = {}
        rf = os.path.join(SRCD, 'busroutes.json.gz')   # 정류장별 버스 번호 (scripts/bus_route_fetch.py)
        RT = json.load(gzip.open(rf, 'rt', encoding='utf-8')) if os.path.exists(rf) else {}
        withr = 0
        # 정류장ID 앞 3글자(예: DGB=대구, GYB=경산)로 도시코드를 알아냄 : 두 도시 정류장이 한 곳으로 합쳐진 경우 ID마다 제 도시코드를 붙이려고
        from collections import Counter
        pc = {}
        for r in rows:
            if len(r) > 4 and r[3] and r[4] and '|' not in str(r[3]): pc.setdefault(str(r[3])[:3], Counter())[str(r[4])] += 1
        PC = {k: v.most_common(1)[0][0] for k, v in pc.items() if v.most_common(1)[0][1] >= 0.98 * sum(v.values())}   # 여러 도시가 같이 쓰는 앞글자(TSB·GGB 등)는 빼고
        out = []
        import re
        try: ARS = json.load(gzip.open(os.path.join(SRCD, 'seoul_ars.json.gz'), 'rt'))   # 서울 정류소 ID → 정류소번호 (서울시 버스정류소 위치정보)
        except Exception: ARS = {}
        FAKE = re.compile(r'(?i)^b?test|테스트|가상정류|\(가상|가상\)|미정차|^차고지')   # 버스회사가 시험용으로 넣은 정류장 : test·테스트·(가상)·가상정류소·미정차 (가상리 같은 진짜 동네 이름은 그대로)
        fake = 0
        for r in rows:
            if FAKE.search(str(r[0])): fake += 1; continue
            o = [r[0], r[1], r[2]]
            if len(r) > 3 and RT:
                ns = []
                for i in str(r[3]).split('|'):
                    for n in (RT.get(i) or '').split(' · '):
                        if n and n not in ns: ns.append(n)
                if ns: o.append(' · '.join(ns)); withr += 1
            if len(r) > 4 and r[3] and r[4]:   # 실시간 도착용 : [이름, 경도, 위도, 버스번호('' 가능), 정류장ID('|'로 여럿), 도시코드]
                if len(o) == 3: o.append('')
                ids = str(r[3]).split('|'); cs = [PC.get(i[:3], str(r[4])) for i in ids]
                # 서울 정류장은 TAGO에 도착 정보가 없음 → 서울 정류소번호(ARS 5자리)로 바꿔 '도시코드 SEOUL'로 둠 (서울 버스 API로 물어봄)
                pr = []
                for i, c in zip(ids, cs):
                    a = ARS.get(re.sub(r'^[A-Z]+', '', i)) if (c == '11' or i.startswith('SEB')) else None
                    q = (a, 'SEOUL') if a else (i, c)
                    if q not in pr: pr.append(q)
                if any(c == 'SEOUL' for _, c in pr): pr = [q for q in pr if q[1] != '11']   # 번호를 찾았으면 TAGO 서울 ID는 뺌 (물어도 빈 답)
                ids = [q[0] for q in pr]; cs = [q[1] for q in pr]
                o += ['|'.join(ids), '|'.join(cs) if len(set(cs)) > 1 else cs[0]]   # 도시코드도 ID 순서대로 ('|'), 모두 같으면 하나만
            out.append(o)
        # 두 도시 자료에 같은 정류장이 따로 들어 있으면(대구·칠곡, 구미·칠곡처럼) 하나로 합침 : 노선·ID·도시코드를 모음
        #   · 40m 안 · 서로 다른 도시 자료 · 이름이 같거나 한쪽이 다른 쪽으로 시작 (칠곡 자료 「사곡전원리빙필」 = 구미 자료 「사곡전원리빙필건너」)
        #   · 같은 도시 안의 길 건너 정류장은 그대로 둠 · 후보가 여럿이면 가장 가까운 쪽 (길 건너 두 정류장이 30m 안에 붙어 있는 곳이 많음)
        import math
        def nm(x): return re.sub(r'\s+', '', str(x))
        def same(a, b):
            a, b = nm(a), nm(b)
            return a == b or (min(len(a), len(b)) >= 2 and (a.startswith(b) or b.startswith(a)))
        grid, keep, merged = {}, [], 0
        gk = lambda x, y: (round(x * 1000), round(y * 1000))
        for o in out:
            cand = []
            gx, gy = gk(o[1], o[2])
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    for q in grid.get((gx + dx, gy + dy), ()):
                        if len(q) > 5 and len(o) > 5 and set(str(q[5]).split('|')) & set(str(o[5]).split('|')): continue
                        if not same(q[0], o[0]): continue
                        d = math.hypot((q[1] - o[1]) * 88000, (q[2] - o[2]) * 111000)
                        if d < 40: cand.append((d, id(q), q))
            near = min(cand)[2] if cand else None
            if not near: grid.setdefault((gx, gy), []).append(o); keep.append(o); continue
            merged += 1
            if len(o) > 3 and o[3] and not (len(near) > 3 and near[3]) or (nm(o[0]) != nm(near[0]) and len(nm(o[0])) > len(nm(near[0])) and len(o) > 3 and o[3]): near[0] = o[0]   # 이름은 노선이 붙은 쪽, 둘 다면 더 자세한 쪽
            if len(o) > 3 and o[3]:
                ns = [n for n in (near[3].split(' · ') if len(near) > 3 and near[3] else [])]
                for n in o[3].split(' · '):
                    if n not in ns: ns.append(n)
                if len(near) == 3: near.append('')
                near[3] = ' · '.join(ns)
            if len(o) > 5:
                if len(near) == 3: near.append('')
                if len(near) == 4: near += ['', '']
                I = [i for i in near[4].split('|') if i]; C = near[5].split('|') if near[5] else []
                C = C + [C[0]] * (len(I) - len(C)) if C else []
                oc = o[5].split('|')
                for k, i in enumerate(o[4].split('|')):
                    if i and i not in I: I.append(i); C.append(oc[k] if k < len(oc) else oc[0])
                near[4] = '|'.join(I); near[5] = '|'.join(C) if len(set(C)) > 1 else (C[0] if C else '')
        for o in keep: cells.setdefault(cell(o[1], o[2]), []).append(o)
        print(f'시험용 정류장 빼기 {fake:,}곳 · 두 도시 자료에 겹쳐 있어 합친 정류장 {merged:,}곳')
        if RT: print(f'버스 번호가 붙은 정류장 {withr:,}곳')
        ch = write_cells(cells, os.path.join(OUT, 'b')); print(f'버스정류장 {len(rows):,}곳 → 칸 {len(cells)}개 (바뀐 칸 {ch}개)')

def unpack_zone():
    # 초등학교 통학구역(학구도) : src/zone.json.gz 가 바뀌었을 때만 칸 파일로 풀어 둠
    import gzip, hashlib
    zf = os.path.join(SRCD, 'zone.json.gz'); zd = os.path.join(OUT, 'zone'); mk = os.path.join(zd, '_src.txt')
    if not os.path.exists(zf): return
    h = hashlib.md5(open(zf, 'rb').read()).hexdigest()
    if os.path.exists(mk) and open(mk).read().strip() == h: return
    cells = json.load(gzip.open(zf, 'rt', encoding='utf-8'))
    os.makedirs(zd, exist_ok=True)
    for p in glob.glob(os.path.join(zd, '*.json')):
        if os.path.basename(p)[:-5] not in cells: os.remove(p)
    ch = 0
    for k, rows in cells.items():
        body = json.dumps(rows, ensure_ascii=False, separators=(',', ':')); p = os.path.join(zd, f'{k}.json')
        if os.path.exists(p) and open(p, encoding='utf-8').read() == body: continue
        open(p, 'w', encoding='utf-8').write(body); ch += 1
    open(mk, 'w').write(h); print(f'통학구역 칸 {len(cells)}개 (바뀐 칸 {ch}개)')

def main():
    unpack_zone()
    if ARG == 'file' or (ARG == 'auto' and os.path.isdir(SRCD) and (not os.path.isdir(SDIR) or med_changed())):
        return from_file()
    if not KEY: raise SystemExit('DATA_GO_KR_KEY 가 없어요')
    os.makedirs(TMP, exist_ok=True)
    prog = json.load(open(PROG, encoding='utf-8')) if os.path.exists(PROG) else None
    today = datetime.date.today()
    if ARG == 'new' or (not prog and (not os.path.isdir(SDIR) or (today.month in (1, 4, 7, 10) and today.day == 5))):
        prog = {'started': today.isoformat(), 'done': []}
        for f in glob.glob(os.path.join(TMP, '*.json')): os.remove(f)
    if not prog: print('이어 받을 것도 없고 갱신일(분기 첫 달 5일)도 아니에요. 끝.'); return
    todo = [c for c in sgg_list() if c not in prog['done']]
    print(f'남은 시군구 {len(todo)}곳 · 이번 실행 호출 한도 {BUDGET}')
    try:
        for sgg in todo:
            rows = fetch_sgg(sgg)
            json.dump(rows, open(os.path.join(TMP, f'{sgg}.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
            prog['done'].append(sgg); json.dump(prog, open(PROG, 'w', encoding='utf-8'))
            print(sgg, '생활 시설', len(rows), '곳 · 누적 호출', calls)
    except OutOfBudget:
        json.dump(prog, open(PROG, 'w', encoding='utf-8'))
        print(f'이번엔 여기까지 (호출 {calls}번). 끝낸 시군구 {len(prog["done"])}곳. 다음 실행에서 이어서 받아요.')
        return
    cells, changed = build_grid()
    os.remove(PROG)
    print(f'다 받았어요. 칸 파일 {cells}개 (바뀐 칸 {changed}개) · 호출 {calls}번')

main()
