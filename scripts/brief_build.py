# 「경북 부동산 동향」(월간) 만들기 : 저장소에 모아 둔 자료 → data/brief/out/{기준월}/
#   python scripts/brief_build.py            ← 지가변동률이 나온 가장 최근 달 기준
#   python scripts/brief_build.py 202610     ← 기준월 지정
# 결과
#   경북부동산동향_{기준월}.pdf   ← 미리보기 (게시판용 한글 양식이 정해지면 그 양식에 채움)
#   표_{기준월}.xlsx              ← 시군별 표 (한글 표에 그대로 옮길 수 있게)
#   본문_{기준월}.txt             ← 문장 초안 (한글에 골라붙이기 할 수 있게 표시 기호 없이)
#   그림_*.png                    ← 그래프
# 원칙 : 숫자와 증감만 (원인·전망 같은 해석 문장은 쓰지 않음) · 시군은 직제순 · 대구 제외
import os, sys, json, glob, datetime, statistics, base64
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
D = lambda *p: os.path.join(ROOT, 'data', *p)

# 경북 시군 직제순 : (이름, 지가변동률 지역 이름, 실거래 시군구 코드들)
SG = [('포항시', '포항시', ['47111', '47113']), ('경주시', '경주시', ['47130']), ('김천시', '김천시', ['47150']), ('안동시', '안동시', ['47170']),
      ('구미시', '구미시', ['47190']), ('영주시', '영주시', ['47210']), ('영천시', '영천시', ['47230']), ('상주시', '상주시', ['47250']),
      ('문경시', '문경시', ['47280']), ('경산시', '경산시', ['47290']), ('의성군', '의성군', ['47730']), ('청송군', '청송군', ['47750']),
      ('영양군', '영양군', ['47760']), ('영덕군', '영덕군', ['47770']), ('청도군', '청도군', ['47820']), ('고령군', '고령군', ['47830']),
      ('성주군', '성주군', ['47840']), ('칠곡군', '칠곡군', ['47850']), ('예천군', '예천군', ['47900']), ('봉화군', '봉화군', ['47920']),
      ('울진군', '울진군', ['47930']), ('울릉군', '울릉군', ['47940'])]
PY = 3.3058

def prev(ym, k=1):
    y, m = int(ym[:4]), int(ym[4:]) - k
    while m < 1: y -= 1; m += 12
    return f'{y}{m:02d}'
def chg(v, d=1, unit='%', up='증가', dn='감소'):   # 문장용 : '30.6% 증가' · '0.4% 감소'
    if v is None: return '비교 불가'
    if round(v, d) == 0: return '변동 없음'
    return f"{abs(v):,.{d}f}{unit} {up if v > 0 else dn}"
def ymk(ym): return f'{ym[:4]}년 {int(ym[4:])}월'
def pct(a, b): return None if not b else (a - b) / b * 100
def sgn(v, d=1, unit='%'):
    if v is None: return '-'
    return f"{'△' if v < 0 else ''}{abs(v):,.{d}f}{unit}"   # 공문서 표기 : 감소는 △

# ───────── 지가변동률 (부동산원, data/reb/land/경북.json · land_rate.json) ─────────
def land(ym):
    g = json.load(open(D('reb', 'land', '경북.json'), encoding='utf-8')); t = json.load(open(D('reb', 'land_rate.json'), encoding='utf-8'))
    ms = g['months']
    if ym not in ms: return None
    i = ms.index(ym); yr = [j for j, m in enumerate(ms) if m[:4] == ym[:4] and j <= i]
    by = {v['nm']: v['v'] for v in g['regions'].values() if v['lv'] <= 1}
    top = {v['nm']: v['v'] for v in t['regions'].values() if v['lv'] == 0}
    def cum(v):   # 올해 1월부터 기준월까지 누계 (월 변동률을 곱으로 이음)
        x = 1.0
        for j in yr:
            if v[j] is None: return None
            x *= 1 + v[j] / 100
        return (x - 1) * 100
    row = lambda v: {'m': v[i], 'p': v[i - 1] if i else None, 'c': cum(v), 's': v[max(0, i - 23):i + 1]}
    out = {'ms': ms[max(0, i - 23):i + 1], '경북': row(by['경북']), '전국': row(top['전국']), '지방': row(top['지방']), 'sg': {}}
    for nm, ln, _ in SG:
        if ln in by: out['sg'][nm] = row(by[ln])
    # 시도 순위 (17개 시도 중 몇 번째로 높은지)
    sido = {k: v[i] for k, v in top.items() if k not in ('전국', '수도권', '지방', '대도시', '시지역', '군지역') and v[i] is not None}
    out['rank'] = sorted(sido, key=lambda k: -sido[k]).index('경북') + 1 if '경북' in sido else None
    out['nsido'] = len(sido)
    return out

# ───────── 아파트 매매 실거래 (국토부, data/apt/{시군구}/) ─────────
def apt(ym):
    yms = [prev(ym, k) for k in range(23, -1, -1)]
    rows = {}
    for nm, _, codes in SG:
        rs = []
        for c in codes:
            for f in glob.glob(D('apt', c, '*.json')):
                rs += [r for r in json.load(open(f, encoding='utf-8')).get('rows', []) if not r.get('c') and r.get('p')]
        rows[nm] = rs
    def stat(rs, m):
        x = [r for r in rs if r['d'][:6] == m]
        per = [r['p'] / float(r['a']) * PY for r in x if float(r.get('a') or 0) > 0]
        return {'n': len(x), 'med': statistics.median(per) if len(per) >= 5 else None}   # 5건 미만이면 중위값을 내지 않음
    out = {'yms': yms, 'sg': {}, 'all': None}
    allr = [r for v in rows.values() for r in v]
    for nm in rows:
        out['sg'][nm] = {'now': stat(rows[nm], ym), 'prev': stat(rows[nm], prev(ym)), 'yago': stat(rows[nm], prev(ym, 12)),
                         'series': [stat(rows[nm], m)['n'] for m in yms]}
    out['all'] = {'now': stat(allr, ym), 'prev': stat(allr, prev(ym)), 'yago': stat(allr, prev(ym, 12)), 'series': [stat(allr, m)['n'] for m in yms],
                  'medser': [stat(allr, m)['med'] for m in yms]}
    x = [dict(r, sg=nm) for nm, v in rows.items() for r in v if r['d'][:6] == ym]
    cx = {}
    for r in x: cx.setdefault((r['sg'], r.get('umd', ''), r['n']), []).append(r)
    out['busy'] = sorted(([k[0], k[1], k[2], len(v), statistics.median([r['p'] for r in v])] for k, v in cx.items()), key=lambda v: (-v[3], -v[4]))[:10]
    out['high'] = [[r['sg'], r.get('umd', ''), r['n'], float(r['a']), r.get('f', ''), r['p'], r['d']] for r in sorted(x, key=lambda r: -r['p'])[:10]]
    return out

def eok(v):
    e, m = divmod(int(round(v)), 10000)
    return (f'{e}억' if e else '') + (f' {m:,}만' if m and e else f'{m:,}만' if m else '') + '원'

# ───────── 아파트 전월세 (국토부 전월세 실거래, data/apt/rent/{시군구}/ · scripts/rent_fetch.py) ─────────
#   줄 : [계약일, 전용㎡, 층, 보증금(만원), 월세(만원), 구분 1신규·2갱신·0, 종전 보증금, 종전 월세]
RENT_DIR = os.environ.get('BRIEF_RENT_DIR') or D('apt', 'rent')
def rent(ym):
    rows = {}
    for nm, _, codes in SG:
        rs = []
        for c in codes:
            for f in glob.glob(os.path.join(RENT_DIR, c, '*.json')):
                for k, v in json.load(open(f, encoding='utf-8')).get('cx', {}).items(): rs += v
        rows[nm] = rs
    if not any(rows.values()): return None
    def st(rs, m):
        x = [r for r in rs if r[0][:6] == m]
        if not x: return {'n': 0, 'j': 0, 'w': 0, 'jr': None, 'jp': None, 'rn': None, 'up': None}
        j = [r for r in x if not r[4]]; w = [r for r in x if r[4]]
        per = [r[3] / float(r[1]) * PY for r in j if float(r[1] or 0) > 0]
        rn = [r for r in x if r[5] == 2]; d = [(r[3] - r[6]) / r[6] * 100 for r in j if r[5] == 2 and len(r) > 6 and r[6]]
        return {'n': len(x), 'j': len(j), 'w': len(w), 'jr': len(j) / len(x) * 100,
                'jp': statistics.median(per) if len(per) >= 5 else None,                       # 3.3㎡당 전세 보증금 중위 (전세 5건 이상)
                'rn': len(rn) / len(x) * 100 if any(r[5] for r in x) else None,                # 갱신 계약 비율
                'up': statistics.median(d) if len(d) >= 5 else None}                           # 전세 갱신 때 보증금 변동률 중위
    allr = [r for v in rows.values() for r in v]
    have = sorted({r[0][:6] for r in allr})
    yms = [m for m in [prev(ym, k) for k in range(11, -1, -1)] if m in have]
    return {'yms': yms, 'all': {'now': st(allr, ym), 'prev': st(allr, prev(ym)), 'series': [st(allr, m) for m in yms]},
            'sg': {nm: {'now': st(rows[nm], ym), 'prev': st(rows[nm], prev(ym))} for nm in rows}}

# ───────── 부동산원 R-ONE 재료 (data/brief/*.json · scripts/brief_fetch.py) ─────────
def rone(ym):
    out = {}
    for key, item in (('land_tx', '필지수'), ('pure_tx', '필지수'), ('house_tx', '동(호)수'), ('apt_idx', '지수'), ('apt_jidx', '지수')):
        f = D('brief', f'{key}.json')
        if not os.path.exists(f): continue
        V = {}
        for r in json.load(open(f, encoding='utf-8'))['rows']:
            if r['i'] != item or r['v'] in (None, ''): continue
            nm = r['r'].split('>')[-1] if r['r'].count('>') == 1 else r['r'] if '>' not in r['r'] else None
            if nm: V.setdefault(nm, {})[r['m']] = float(r['v'])
        if ym not in V.get('경북', {}): continue
        idx = key.endswith('idx')
        def one(v):
            if ym not in v: return None
            if idx:
                yr0 = v.get(prev(ym, int(ym[4:])))   # 지난해 12월
                return {'v': v[ym], 'm': pct(v[ym], v.get(prev(ym))), 'y': pct(v[ym], v.get(prev(ym, 12))), 'c': pct(v[ym], yr0),
                        's': [pct(v.get(prev(ym, k)), v.get(prev(ym, k + 1))) for k in range(11, -1, -1)]}
            return {'v': v[ym], 'p': v.get(prev(ym)), 'yago': v.get(prev(ym, 12)), 'm': pct(v[ym], v.get(prev(ym))), 'y': pct(v[ym], v.get(prev(ym, 12))),
                    's': [v.get(prev(ym, k)) for k in range(23, -1, -1)]}
        out[key] = {'경북': one(V['경북']), '전국': one(V.get('전국', {})), 'sg': {n: one(V[n]) for n, _, _ in SG if n in V and one(V[n])}}
    out['yms'] = [prev(ym, k) for k in range(23, -1, -1)]
    return out


# ───────── 그림 ─────────
def charts(ym, L, R, od):
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    for f in font_manager.findSystemFonts():
        if 'NotoSansCJK' in f or 'NanumGothic' in f or 'malgun' in f.lower(): font_manager.fontManager.addfont(f)
    plt.rcParams['font.family'] = [n for n in ('Malgun Gothic', 'NanumGothic', 'Noto Sans CJK KR', 'Noto Sans CJK JP') if any(n == x.name for x in font_manager.fontManager.ttflist)][:1] or ['sans-serif']
    plt.rcParams['axes.unicode_minus'] = False
    INK, BLUE, LB, GREY, RED = '#1b2340', '#1b64be', '#b7c7e3', '#9aa3b2', '#d7262b'
    out = {}
    def ax0(w=7.2, h=1.8):
        fig, ax = plt.subplots(figsize=(w, h)); ax.spines[['top', 'right']].set_visible(False); ax.tick_params(labelsize=8); return fig, ax
    def xl(ax, ms):
        ax.set_xticks([i for i in range(len(ms)) if i % 3 == 0 or i == len(ms) - 1]); ax.set_xticklabels([f'{ms[i][2:4]}.{ms[i][4:]}' for i in ax.get_xticks()], fontsize=8)
    def save(fig, name):
        p = os.path.join(od, name); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); out[name] = p
    if L:
        fig, ax = ax0(4.6, 2.6); x = range(len(L['ms']))
        ax.plot(x, L['전국']['s'], color=GREY, lw=2, label='전국'); ax.plot(x, L['경북']['s'], color=BLUE, lw=2.4, marker='o', ms=3, label='경북')
        ax.axhline(0, color='#ccc', lw=.8); xl(ax, L['ms']); ax.set_ylabel('%', fontsize=8); ax.legend(frameon=False, fontsize=8, loc='upper left')
        save(fig, '그림_1_지가변동률_추이.png')
        nm = [n for n, _, _ in SG if n in L['sg']]; v = [L['sg'][n]['m'] for n in nm]
        fig, ax = ax0(4.6, 2.6); ax.bar(range(len(nm)), v, color=[RED if x < 0 else BLUE for x in v]); ax.axhline(0, color='#888', lw=.8)
        ax.axhline(L['경북']['m'], color=INK, lw=1, ls='--'); ax.text(len(nm) - .5, L['경북']['m'], f" 경북 {L['경북']['m']:.3f}", fontsize=7.5, va='bottom', ha='right')
        ax.set_xticks(range(len(nm))); ax.set_xticklabels([n[:-1] for n in nm], fontsize=7, rotation=90); ax.set_ylabel('%', fontsize=8)
        save(fig, '그림_2_시군별_지가변동률.png')
    ms = R['yms']
    if 'land_tx' in R:
        fig, ax = ax0(); x = range(len(ms)); a = R['land_tx']['경북']['s']; b = R.get('pure_tx', {}).get('경북', {}) or {}
        ax.bar(x, [v or 0 for v in a], color=[BLUE if i == len(ms) - 1 else LB for i in x], label='전체 토지')
        if b: ax.plot(x, b['s'], color=INK, lw=2, marker='o', ms=3, label='순수 토지')
        xl(ax, ms); ax.set_ylabel('필지', fontsize=8); ax.legend(frameon=False, fontsize=8, loc='upper left')
        save(fig, '그림_3_토지거래량.png')
    if 'house_tx' in R:
        fig, ax = ax0(); x = range(len(ms)); a = R['house_tx']['경북']['s']
        ax.bar(x, [v or 0 for v in a], color=[BLUE if i == len(ms) - 1 else LB for i in x]); xl(ax, ms); ax.set_ylabel('호', fontsize=8)
        save(fig, '그림_4_주택매매거래량.png')
    if 'apt_idx' in R:
        m12 = ms[-12:]; fig, ax = ax0(); x = range(12)
        for key, lab, c, ls in (('apt_idx', '경북 매매', BLUE, '-'), ('apt_jidx', '경북 전세', RED, '-')):
            if key in R: ax.plot(x, R[key]['경북']['s'], color=c, lw=2.2, ls=ls, marker='o', ms=3, label=lab)
        for key, lab, c in (('apt_idx', '전국 매매', GREY), ('apt_jidx', '전국 전세', '#e6a3a5')):
            if key in R and R[key]['전국']: ax.plot(x, R[key]['전국']['s'], color=c, lw=1.4, ls='--', label=lab)
        ax.axhline(0, color='#ccc', lw=.8); ax.set_xticks(list(x)); ax.set_xticklabels([f'{m[2:4]}.{m[4:]}' for m in m12], fontsize=8)
        ax.set_ylabel('전월 대비 %', fontsize=8); ax.legend(frameon=False, fontsize=7.5, ncol=4, loc='upper left')
        save(fig, '그림_5_아파트가격지수_변동률.png')
    return out

# ───────── 공통 숫자 꾸러미 ─────────
def n0(v): return '-' if v is None else f'{v:,.0f}'
def g(R, k, w='경북'): return (R.get(k) or {}).get(w) if w in ('경북', '전국') else ((R.get(k) or {}).get('sg') or {}).get(w)

def rent_chart(W, od, imgs):
    if not W or not W['yms']: return
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(7.2, 2.2)); ax.spines[['top', 'right']].set_visible(False); ax.tick_params(labelsize=8)
    x = range(len(W['yms'])); j = [s['j'] for s in W['all']['series']]; w = [s['w'] for s in W['all']['series']]
    ax.bar(x, j, color='#1b64be', label='전세'); ax.bar(x, w, bottom=j, color='#b7c7e3', label='월세')
    ax.set_xticks(list(x)); ax.set_xticklabels([f'{m[2:4]}.{m[4:]}' for m in W['yms']], fontsize=8); ax.set_ylabel('건', fontsize=8)
    ax.legend(frameon=False, fontsize=8, loc='upper left'); p = os.path.join(od, '그림_6_아파트_전월세.png'); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); imgs['그림_6_아파트_전월세.png'] = p

# ───────── 문장 (사실만) ─────────
def sentences(ym, L, R, A, W, short=False):
    t = []   # (절 이름표, 문장, 보조 문장인가)
    if L:
        e, k = L['경북'], L['전국']
        t.append(('지가', f"{ymk(ym)} 경북 지가변동률은 {sgn(e['m'], 3)}로 전월({sgn(e['p'], 3)})보다 {chg(e['m'] - e['p'], 3, '%p', '높고', '낮고')}, 전국({sgn(k['m'], 3)})보다 {chg(e['m'] - k['m'], 3, '%p', '높다', '낮다')}. {ym[:4]}년 누계는 경북 {sgn(e['c'], 3)}, 전국 {sgn(k['c'], 3)}이다.", 0))
        sg = L['sg']; up = sorted(sg, key=lambda n: -sg[n]['m']); neg = [n for n, _, _ in SG if n in sg and sg[n]['m'] < 0]
        t.append(('지가', f"시군별로는 {', '.join(f'{n}({sgn(sg[n]['m'], 3)})' for n in up[:3])} 순으로 높았고, " + (f"하락한 시군은 {len(neg)}곳({', '.join(neg)})이다." if neg else '하락한 시군은 없다.'), 1))
    for key, lab, unit in (('land_tx', '토지 거래(전체)', '필지'), ('pure_tx', '순수토지 거래', '필지'), ('house_tx', '주택 매매 거래', '호')):
        x = g(R, key)
        if not x: continue
        t.append((key, f"{lab}는 {n0(x['v'])}{unit}로 전월({n0(x['p'])}{unit}) 대비 {chg(x['m'])}, 전년 동월({n0(x['yago'])}{unit}) 대비 {chg(x['y'])}하였다.", 0))
        sg = R[key]['sg']; top = sorted(sg, key=lambda n: -sg[n]['v'])[:3]
        t.append((key, f"거래가 많은 시군은 {', '.join(f'{n}({n0(sg[n]['v'])}{unit})' for n in top)} 순이다.", 1))
    for key, lab in (('apt_idx', '아파트 매매가격지수'), ('apt_jidx', '아파트 전세가격지수')):
        x = g(R, key); k = g(R, key, '전국')
        if x: t.append(('price', f"{lab}는 경북 전월 대비 {sgn(x['m'], 2)}, 올해 누계 {sgn(x['c'], 2)}이다" + (f" (전국 전월 대비 {sgn(k['m'], 2)}, 누계 {sgn(k['c'], 2)})." if k else '.'), 0))
    if A:
        a = A['all']
        if a['now']['med']: t.append(('price', f"{ymk(ym)} 거래된 경북 아파트의 3.3㎡당 중위 가격은 {a['now']['med']:,.0f}만 원이다" + (f" (전월 {a['prev']['med']:,.0f}만 원)." if a['prev']['med'] else '.'), 1))
    if W:
        a, b = W['all']['now'], W['all']['prev']
        t.append(('rent', f"{ymk(ym)} 경북 아파트 전월세 계약은 {a['n']:,}건(전세 {a['j']:,}건, 월세 {a['w']:,}건)으로 전월({b['n']:,}건) 대비 {chg(pct(a['n'], b['n']))}하였다. 전세 비중은 {a['jr']:.1f}%이다." if a['n'] else f"{ymk(ym)} 경북 아파트 전월세 계약 자료가 없다.", 0))
        if a['jp']: t.append(('rent', f"전세 계약의 3.3㎡당 보증금 중위값은 {a['jp']:,.0f}만 원이다" + (f" (전월 {b['jp']:,.0f}만 원)." if b['jp'] else '.'), 1))
        if a['rn'] is not None: t.append(('rent', f"갱신 계약은 전체의 {a['rn']:.1f}%이며" + (f", 전세 갱신 때 보증금 변동률 중위값은 {sgn(a['up'])}이다." if a['up'] is not None else '이다.'), 1))
    return t if not short else [x for x in t if not x[2]]

SRC = '자료 : 한국부동산원(전국지가변동률조사, 부동산거래현황, 전국주택가격동향조사), 국토교통부(아파트 매매·전월세 실거래가 공개 자료)'
NOTE = ['지가 누계는 월 변동률을 이어 계산한 값', '가격지수 변동률은 지수에서 계산하며 부동산원 공표 지역(경북 11개 시군)만 있음',
        '실거래 가격은 해제 거래를 빼고, 3.3㎡당 중위값은 5건 이상일 때만 냄', '전월세는 아파트만', '△는 감소(하락)']

def text(ym, L, R, A, W, short):
    t = [f"이달의 경북 부동산 {ymk(ym)}{' (한 장 보기)' if short else ''}"]
    for key, x, sub in sentences(ym, L, R, A, W, short): t += [('    ' if sub else '') + x] if sub else ['', x]
    return '\n'.join(t + ['', SRC, '유의 : ' + ' · '.join(NOTE)])

# ───────── 표 ─────────
def tables(ym, L, R, A, W):
    T = {}
    if L:
        T['land'] = ('시군별 지가변동률 (단위 %)', ['구분', ymk(ym), '전월', f'{ym[:4]}년 누계'],
                     [[n, sgn(L[n]['m'], 3), sgn(L[n]['p'], 3), sgn(L[n]['c'], 3)] for n in ('전국', '경북')] +
                     [[n, sgn(L['sg'][n]['m'], 3), sgn(L['sg'][n]['p'], 3), sgn(L['sg'][n]['c'], 3)] for n, _, _ in SG if n in L['sg']])
    if 'land_tx' in R:
        def lr(n):
            a, b = (g(R, 'land_tx', n) or {}), (g(R, 'pure_tx', n) or {})
            return [n, n0(a.get('v')), sgn(a.get('m')), sgn(a.get('y')), n0(b.get('v')), sgn(b.get('m')), sgn(b.get('y'))]
        T['tx'] = ('시군별 토지 거래량 (단위 필지)', ['구분', '전체 토지', '전월比', '전년동월比', '순수 토지', '전월比', '전년동월比'], [lr('전국'), lr('경북')] + [lr(n) for n, _, _ in SG])
    if 'house_tx' in R:
        def hr(n):
            a = g(R, 'house_tx', n) or {}
            return [n, n0(a.get('v')), n0(a.get('p')), n0(a.get('yago')), sgn(a.get('m')), sgn(a.get('y'))]
        T['house'] = ('시군별 주택 매매 거래량 (단위 호)', ['구분', ymk(ym), '전월', '전년 동월', '전월比', '전년동월比'], [hr('전국'), hr('경북')] + [hr(n) for n, _, _ in SG])
    if 'apt_idx' in R:
        def ir(n):
            a, b = (g(R, 'apt_idx', n) or {}), (g(R, 'apt_jidx', n) or {})
            return [n, sgn(a.get('m'), 2), sgn(a.get('c'), 2), sgn(a.get('y'), 2), sgn(b.get('m'), 2), sgn(b.get('c'), 2), sgn(b.get('y'), 2)]
        T['idx'] = ('아파트 가격지수 변동률 (단위 %)', ['구분', '매매 전월比', '매매 누계', '매매 전년동월比', '전세 전월比', '전세 누계', '전세 전년동월比'],
                    [ir(n) for n in ['전국', '경북'] + [n for n, _, _ in SG if g(R, 'apt_idx', n)]])
    if A:
        T['med'] = ('아파트 매매 3.3㎡당 중위 가격 (단위 만원 · 5건 이상)', ['구분', ymk(ym), '전월', '전년 동월'],
                    [[n, n0(s['now']['med']), n0(s['prev']['med']), n0(s['yago']['med'])] for n, s in [('경북', A['all'])] + [(n, A['sg'][n]) for n, _, _ in SG] if s['now']['med']])
        T['busy'] = ('거래가 많은 아파트 단지', ['시군', '읍면동', '단지', '거래', '중위 금액'], [[b[0], b[1], b[2], f'{b[3]}건', eok(b[4])] for b in A['busy']])
        T['high'] = ('금액이 높은 아파트 매매', ['시군', '읍면동', '단지', '전용', '층', '금액'], [[h[0], h[1], h[2], f'{h[3]:.0f}㎡', h[4], eok(h[5])] for h in A['high']])
    def wr(n, s): return [n, n0(s['now']['n']), n0(s['now']['j']), n0(s['now']['w']), sgn(s['now']['jr']).replace('%', '') if s['now']['jr'] is not None else '-', n0(s['now']['jp']), sgn(pct(s['now']['n'], s['prev']['n']))]
    T['rent'] = ('시군별 아파트 전월세 계약', ['구분', '계약(건)', '전세', '월세', '전세 비중(%)', '3.3㎡당 전세(만원)', '전월比'],
                 ([wr('경북', W['all'])] + [wr(n, W['sg'][n]) for n, _, _ in SG]) if W else [['경북'] + ['수집 중'] + ['-'] * 5] + [[n] + ['-'] * 6 for n, _, _ in SG])
    return T

def summary_table(ym, L, R, W):
    def r(n):
        l = L['경북'] if n == '경북' else L['전국'] if n == '전국' else L['sg'].get(n, {})
        a, b, h = (g(R, 'land_tx', n) or {}), (g(R, 'pure_tx', n) or {}), (g(R, 'house_tx', n) or {})
        w = (W['all'] if n == '경북' else W['sg'].get(n)) if W and n != '전국' else None
        return [n, sgn(l.get('m'), 3), n0(a.get('v')), sgn(a.get('m')), n0(b.get('v')), n0(h.get('v')), sgn(h.get('m')), n0(w['now']['n']) if w else '-']
    return ('경북 시군 한눈에 보기', ['구분', '지가변동률(%)', '토지 거래(필지)', '전월比', '순수토지(필지)', '주택 매매(호)', '전월比', '아파트 전월세(건)'],
            [r('전국'), r('경북')] + [r(n) for n, _, _ in SG])

def excel(path, T):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    wb = Workbook(); wb.remove(wb.active); th = Side(style='thin', color='999999')
    for i, (title, head, rows) in enumerate(T, 1):
        ws = wb.create_sheet(f'{i}_' + title.split(' (')[0][:20])
        ws.append([title]); ws['A1'].font = Font(bold=True, size=12); ws.append([]); ws.append(head)
        for c in ws[3]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='E8ECF3'); c.alignment = Alignment(horizontal='center', wrap_text=True)
        for r in rows: ws.append(r)
        for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
            for j, c in enumerate(row):
                c.border = Border(top=th, bottom=th, left=th, right=th)
                if j and c.row > 3: c.alignment = Alignment(horizontal='right')
        for j in range(len(head)): ws.column_dimensions[chr(65 + j)].width = 26 if head[j] == '단지' else 14
    wb.save(path)

# ───────── 시군 지도 (data/sgg.geojson) ─────────
def sg_map(vals, od, name, unit='%', d=3, title=''):
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.patches import Polygon
    from matplotlib.colors import TwoSlopeNorm
    G = json.load(open(D('sgg.geojson'), encoding='utf-8'))
    code2 = {c: n for n, _, cs in SG for c in cs}
    v = [x for x in vals.values() if x is not None]
    if not v: return None
    lim = max(abs(min(v)), abs(max(v))) or 1
    norm = TwoSlopeNorm(vmin=-lim, vcenter=0, vmax=lim); cmap = plt.get_cmap('RdBu')   # 빨강 = 하락·감소, 파랑 = 상승·증가
    fig = plt.figure(figsize=(6.4, 5.6)); ax = fig.add_axes([0, 0, .86, 1]); ins = fig.add_axes([.84, .78, .14, .16])
    cen = {}
    for f in G['features']:
        c = f['properties']['c']
        if c not in code2: continue
        nm = code2[c]; val = vals.get(nm); a = ins if nm == '울릉군' else ax
        polys = f['geometry']['coordinates'] if f['geometry']['type'] == 'MultiPolygon' else [f['geometry']['coordinates']]
        for P in polys:
            a.add_patch(Polygon(P[0], closed=True, fc=cmap(norm(val)) if val is not None else '#eeeeee', ec='white', lw=.8))
            xs = [q[0] for q in P[0]]; ys = [q[1] for q in P[0]]
            cen.setdefault(nm, []).append((len(xs), sum(xs) / len(xs), sum(ys) / len(ys), a))
    for nm, L in cen.items():
        n, x, y, a = max(L)
        if nm == '포항시': x, y = 129.22, 36.08
        val = vals.get(nm)
        dark = val is not None and abs(norm(val) - .5) > .3   # 진한 칸은 흰 글씨
        a.text(x, y, f"{nm[:-1]}\n{sgn(val, d, unit) if val is not None else '-'}", ha='center', va='center', fontsize=6.8 if a is ax else 6, color='white' if dark else '#1b2340', linespacing=1.1, fontweight='bold' if dark else 'normal')
    for a in (ax, ins): a.autoscale_view(); a.set_aspect(1.2); a.axis('off')
    ins.set_xlim(130.76, 130.96); ins.set_ylim(37.42, 37.56)   # 울릉도만 크게
    ins.set_title('울릉군 (위치 옮김)', fontsize=6, color='#5b6580', pad=2)
    if title: ax.set_title(title, fontsize=9, loc='left', color='#1b2340')
    p = os.path.join(od, name); fig.savefig(p, dpi=200, bbox_inches='tight', transparent=True); plt.close(fig); return p

# ───────── 보고서 (PDF) : 경북 꼴 · 지도로 시작 · 땅 → 집 → 시군 순 ─────────
CSS = """@page{size:A4;margin:16mm 15mm 18mm}*{box-sizing:border-box}
body{font-family:"Malgun Gothic","Noto Sans CJK KR",sans-serif;color:#1d2a26;font-size:10pt;line-height:1.55;margin:0}
.blk{break-inside:avoid;page-break-inside:avoid}
.pb{page-break-before:always}
.cv{height:262mm;display:flex;flex-direction:column}
.cv .t1{font-size:12pt;color:#0d5c4a;font-weight:700;margin-top:6mm}
.cv h1{font-size:34pt;line-height:1.1;margin:2mm 0 1mm;letter-spacing:-.03em}.cv h1 em{font-style:normal;color:#0d5c4a}
.cv .t2{font-size:10.5pt;color:#5d6a66;border-bottom:1px solid #cfd8d5;padding-bottom:4mm}
.cv .map{flex:1;display:flex;align-items:center;justify-content:center}.cv .map img{width:88%}
.cv .mc{font-size:8.5pt;color:#5d6a66;text-align:center;margin-top:-4mm}
.strip{display:flex;border-top:3px solid #0d5c4a;border-bottom:1px solid #cfd8d5;margin-top:4mm}
.strip div{flex:1;padding:6px 8px;border-left:1px solid #cfd8d5}.strip div:first-child{border-left:0}
.strip span{display:block;font-size:8.5pt;color:#5d6a66}.strip b{font-size:15pt;letter-spacing:-.02em}.strip small{display:block;font-size:7.8pt;color:#5d6a66}.strip .na b{color:#aab4b1}
.cv .org{display:flex;justify-content:space-between;font-size:9pt;color:#5d6a66;margin-top:4mm}
.part{margin:0 0 8px;padding-bottom:5px;border-bottom:1px solid #0d5c4a;display:flex;align-items:flex-end;gap:10px;page-break-after:avoid}
.part i{font-style:normal;font-family:Georgia,serif;font-size:30pt;line-height:.9;color:#0d5c4a}.part h2{font-size:17pt;margin:0;line-height:1.1}.part span{margin-left:auto;font-size:8.5pt;color:#5d6a66}
h3{font-size:10.8pt;margin:9px 0 3px;color:#0d5c4a;page-break-after:avoid}
ul.t{margin:2px 0 4px;padding-left:15px}ul.t li{margin:1px 0}ul.t li.s{list-style:"· ";color:#3e4b47}
img{width:100%;margin:0 0 2px}table{width:100%;border-collapse:collapse;font-size:8.4pt;line-height:1.35;margin:2px 0 6px;page-break-inside:avoid}
th{border-top:2px solid #1d2a26;border-bottom:1px solid #1d2a26;padding:3px 4px;font-weight:700;background:#f2f6f5}td{border-bottom:1px solid #e1e7e5;padding:1.5px 5px;text-align:right}
td.l{text-align:left}tr.hl td{font-weight:700;background:#f7faf9}
.sgl td:first-child{font-weight:700;width:52px}
.wait{color:#5d6a66;padding:6px 0 6px 10px;border-left:3px solid #c9a227;margin:6px 0}
.memo{border-top:1px solid #1d2a26;margin-top:6px;padding-top:6px;color:#5d6a66;min-height:18mm}
.two{display:flex;gap:10px;align-items:flex-start}.mp{justify-content:center}.mp>div{flex:0 0 auto!important}.mp img{height:58mm;width:auto}.two>div{flex:1;min-width:0}
.note{font-size:7.6pt;line-height:1.45;color:#5d6a66;border-top:1px solid #e1e7e5;padding-top:4px;margin-top:8px}"""

def html_table(t, h3=True, cls=''):
    title, head, rows = t
    lefts = {i for i, h in enumerate(head) if h in ('시군', '읍면동', '단지', '구분')}
    tr = ''.join(f'<tr class="{"hl" if r[0] in ("경북", "전국") else ""}">' + ''.join(f'<td class="{"l" if i in lefts else ""}">{c}</td>' for i, c in enumerate(r)) + '</tr>' for r in rows)
    return (f'<h3>{title}</h3>' if h3 else '') + f'<table class="{cls}"><thead><tr>{"".join(f"<th>{h}</th>" for h in head)}</tr></thead><tbody>{tr}</tbody></table>'

def strip(ym, L, R, A, W, which):
    def k(t, v, s, na=False): return f'<div class="{"na" if na else ""}"><span>{t}</span><b>{v}</b><small>{s}</small></div>'
    K = {}
    if L: K['land'] = k('지가변동률', sgn(L['경북']['m'], 3), f"전국 {sgn(L['전국']['m'], 3)}")
    for key, t, u in (('land_tx', '토지 거래', '필지'), ('pure_tx', '순수토지 거래', '필지'), ('house_tx', '주택 매매', '호')):
        x = g(R, key)
        if x: K[key] = k(t, f"{n0(x['v'])}{u}", f"전월 대비 {sgn(x['m'])}")
    for key, t in (('apt_idx', '아파트 매매가격'), ('apt_jidx', '아파트 전세가격')):
        x = g(R, key)
        if x: K[key] = k(t, sgn(x['m'], 2), f"지수 전월 대비 · 누계 {sgn(x['c'], 2)}")
    K['rent'] = k('아파트 전월세', f"{W['all']['now']['n']:,}건", f"전세 {W['all']['now']['jr']:.0f}%") if W and W['all']['now']['n'] else k('아파트 전월세', '수집 중', '국토교통부', True)
    K['unsold'] = k('미분양 주택', '연결 중', '국토교통부', True)
    return '<div class="strip">' + ''.join(K[x] for x in which if x in K) + '</div>'

def sg_lines(ym, L, R, W):
    rows = []
    for n, _, _ in SG:
        l = L['sg'].get(n, {}); a, b, h = (g(R, 'land_tx', n) or {}), (g(R, 'pure_tx', n) or {}), (g(R, 'house_tx', n) or {})
        w = W['sg'].get(n) if W else None
        rows.append([n, sgn(l.get('m'), 3), f"{n0(a.get('v'))} ({sgn(a.get('m'))})", f"{n0(b.get('v'))} ({sgn(b.get('m'))})", f"{n0(h.get('v'))} ({sgn(h.get('m'))})", n0(w['now']['n']) if w else '-'])
    return ('', ['시군', '지가변동률(%)', '토지 거래 필지 (전월 대비)', '순수토지 필지 (전월 대비)', '주택 매매 호 (전월 대비)', '아파트 전월세(건)'], rows)

def pdf(ym, L, R, A, W, imgs, path, short, no='제1호 · 시험판'):
    def img(n): return f'<img src="data:image/png;base64,{base64.b64encode(open(imgs[n], "rb").read()).decode()}">' if n in imgs and imgs[n] else ''
    S = sentences(ym, L, R, A, W, short)
    def ps(*keys, only_main=False): return '<ul class="t">' + ''.join(f'<li class="{"s" if sub else ""}">{x}</li>' for k, x, sub in S if k in keys and not (only_main and sub)) + '</ul>'
    def part(n, t, src=''): return f'<div class="part"><i>{n}</i><h2>{t}</h2><span>{src}</span></div>'
    T = tables(ym, L, R, A, W)
    ALL = ['land', 'land_tx', 'pure_tx', 'house_tx', 'apt_idx', 'apt_jidx', 'rent', 'unsold']
    if short:
        body = f"""<div class="part" style="border-bottom-width:3px"><h2 style="font-size:21pt">이달의 경북 부동산</h2><span>{ymk(ym)} · {no} · 한 장 보기</span></div>
<div class="two"><div>{img('지도_지가.png')}</div><div>{ps('지가', 'land_tx', 'pure_tx', 'house_tx', 'price', 'rent', only_main=True)}</div></div>
{strip(ym, L, R, A, W, ALL[:4])}{strip(ym, L, R, A, W, ALL[4:])}<div class="pb"></div>{html_table(sg_lines(ym, L, R, W), False, 'sgl')}"""
    else:
        body = f"""<div class="cv"><div class="t1">경상북도 월간 부동산 통계</div><h1>이달의 <em>경북</em> 부동산</h1>
<div class="t2">{ymk(ym)} · {no} · 땅값 · 거래 · 아파트 가격 · 전월세</div>
<div class="map">{img('지도_지가.png')}</div><div class="mc">시군별 지가변동률({ymk(ym)}, %) · 파랑 상승 · 빨강 하락 · 자료 한국부동산원</div>
{strip(ym, L, R, A, W, ['land', 'land_tx', 'house_tx', 'rent'])}<div class="org"><span>경상북도 건설도시국 토지정보과</span><span>매월 발행</span></div></div>"""
        def blk(*x): return '<div class="blk">' + ''.join(x) + '</div>'
        body += '<div class="pb"></div>' + part('Ⅰ', '땅', '지가 · 토지 거래') + blk('<h3>지가</h3>', ps('지가'), '<div class="two"><div>', img('그림_1_지가변동률_추이.png'), '</div><div>', img('그림_2_시군별_지가변동률.png'), '</div></div>') + html_table(T['land'])
        if 'tx' in T: body += blk('<h3>토지 거래</h3>', ps('land_tx', 'pure_tx'), img('그림_3_토지거래량.png')) + html_table(T['tx'])
        body += '<div class="pb"></div>' + part('Ⅱ', '집', '주택 매매 · 아파트 가격 · 전월세')
        if 'house' in T: body += blk('<h3>주택 매매</h3>', ps('house_tx'), img('그림_4_주택매매거래량.png')) + html_table(T['house'])
        if 'idx' in T: body += blk('<h3>아파트 가격</h3>', ps('price'), img('그림_5_아파트가격지수_변동률.png')) + html_table(T['idx'])
        if 'med' in T: body += html_table(T['med'])
        body += blk('<h3>아파트 전월세</h3>', (ps('rent') + img('그림_6_아파트_전월세.png')) if W else '<div class="wait">국토교통부 아파트 전월세 실거래를 받는 중입니다.</div>') + html_table(T['rent'])
        if 'med' in T: body += html_table(T['busy']) + html_table(T['high'])
        body += '<div class="pb"></div>' + part('Ⅲ', '우리 시군', '22개 시군 · 직제순') + '<div class="two mp"><div style="flex:.9">' + (img('지도_토지거래.png') if imgs.get('지도_토지거래.png') else '') + '</div><div style="flex:1.1">' + (img('지도_전월세.png') if imgs.get('지도_전월세.png') else '') + '</div></div>' + html_table(sg_lines(ym, L, R, W), False, 'sgl')
        body += part('Ⅳ', '공급과 알림') + '<h3>주택 공급</h3><div class="wait">국토교통부 주택통계(인허가·착공·준공·미분양) 연결 중입니다.</div>'
        body += '<h3>알림</h3><div class="memo">이달의 정책·제도 소식과 도·시군 알림을 담당자가 적는 칸입니다.</div>'
    body += f'<p class="note">{SRC}<br>유의 : {" · ".join(NOTE)}</p>'
    hp = path[:-4] + '.html'; open(hp, 'w', encoding='utf-8').write(f'<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><style>{CSS}</style></head><body>{body}</body></html>')
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(); pg = b.new_page(); pg.goto('file://' + os.path.abspath(hp))
            pg.pdf(path=path, format='A4', print_background=True, display_header_footer=True, header_template='<span></span>',
                   footer_template=f'<div style="width:100%;font-size:7.5pt;color:#8a9692;padding:0 15mm;display:flex;justify-content:space-between;font-family:sans-serif"><span>이달의 경북 부동산 · {ymk(ym)}</span><span class="pageNumber"></span></div>')
            b.close()
        os.remove(hp)
    except Exception as e: print('PDF는 못 만들었어요 (HTML로 남김) :', e)

def main():
    gb = json.load(open(D('reb', 'land', '경북.json'), encoding='utf-8'))
    ym = sys.argv[1] if len(sys.argv) > 1 else gb['months'][-1]
    L, A, R, W = land(ym), apt(ym), rone(ym), rent(ym)
    od = D('brief', 'out', ym); os.makedirs(od, exist_ok=True)
    for f in glob.glob(os.path.join(od, '*')): os.remove(f)
    imgs = charts(ym, L, R, od); rent_chart(W, od, imgs)
    if L: imgs['지도_지가.png'] = sg_map({n: L['sg'][n]['m'] for n in L['sg']}, od, '지도_지가.png')
    if W: imgs['지도_전월세.png'] = sg_map({n: pct(v['now']['n'], v['prev']['n']) for n, v in W['sg'].items()}, od, '지도_전월세.png', '%', 1, f'아파트 전월세 계약 전월 대비 ({ymk(ym)})')
    if 'land_tx' in R: imgs['지도_토지거래.png'] = sg_map({n: v['m'] for n, v in R['land_tx']['sg'].items()}, od, '지도_토지거래.png', '%', 1, f'토지 거래량 전월 대비 ({ymk(ym)})')
    for short, tag in ((False, '자세히'), (True, '요약')):
        open(os.path.join(od, f'본문_{tag}_{ym}.txt'), 'w', encoding='utf-8').write(text(ym, L, R, A, W, short))
        pdf(ym, L, R, A, W, imgs, os.path.join(od, f'이달의경북부동산_{tag}_{ym}.pdf'), short)
    T = tables(ym, L, R, A, W)
    excel(os.path.join(od, f'표_{ym}.xlsx'), [summary_table(ym, L, R, W)] + list(T.values()))
    print('만들었어요 :', od, sorted(os.listdir(od)))

if __name__ == '__main__': main()
