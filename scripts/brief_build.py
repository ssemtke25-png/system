# 「경북 부동산 동향」(월간) 만들기 : 저장소에 모아 둔 자료 → data/brief/out/{기준월}/
#   python scripts/brief_build.py            ← 지가변동률이 나온 가장 최근 달 기준
#   python scripts/brief_build.py 202610     ← 기준월 지정
# 결과
#   경북부동산동향_{기준월}.pdf   ← 미리보기 (게시판용 한글 양식이 정해지면 그 양식에 채움)
#   표_{기준월}.xlsx              ← 시군별 표 (한글 표에 그대로 옮길 수 있게)
#   통계_{기준월}.html            ← 누르며 보는 통계 화면 (파일 하나 · 인터넷 없이 열림 · 틀 scripts/brief_dash.html · 시군 경계 data/brief/sgg_map.json)
#   본문_{기준월}.txt             ← 문장 초안 (한글에 골라붙이기 할 수 있게 표시 기호 없이)
#   그림_*.png                    ← 그래프
# 원칙 : 숫자와 증감만 (원인·전망 같은 해석 문장은 쓰지 않음) · 시군은 직제순 · 대구 제외
import os, sys, json, glob, datetime, statistics, base64, re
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
GK = .8   # 그래프 크기 배율 : 작게 그려 쪽 너비에 맞추면 글씨가 1.25배 커 보임 (본문 13pt에 맞춤)

def prev(ym, k=1):
    y, m = int(ym[:4]), int(ym[4:]) - k
    while m < 1: y -= 1; m += 12
    return f'{y}{m:02d}'
from decimal import Decimal, ROUND_HALF_UP
def rnd(v, d):   # 반올림 (엑셀과 같게 : 5는 올림) · 파이썬 round 는 31.25 → 31.2 라서 안 씀
    return None if v is None else float(Decimal(repr(v)).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))
def chg(v, d=1, unit='%', up='증가', dn='감소'):   # 문장용 : '30.6% 증가' · '0.4% 감소'
    if v is None: return '비교 불가'
    if rnd(v, d) == 0: return '변동 없음'
    return f"{abs(rnd(v, d)):,.{d}f}{unit} {up if v > 0 else dn}"
def ymk(ym): return f'{ym[:4]}년 {int(ym[4:])}월'
def pct(a, b): return None if not b else (a - b) / b * 100
def sgn(v, d=1, unit='%', plus=True):   # 표기 : 상승·증가 +, 하락·감소 - (본문 문장은 plus=False)
    if v is None: return '-'
    if rnd(v, d) == 0: return f"{0:.{d}f}{unit}"
    return f"{'-' if v < 0 else '+' if plus else ''}{abs(rnd(v, d)):,.{d}f}{unit}"
def ts(v, d=1, unit='%'): return sgn(v, d, unit, False)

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
    out['busy'] = sorted(([k[0], k[1], k[2], len(v), statistics.median([r['p'] for r in v])] for k, v in cx.items()), key=lambda v: (-v[3], -v[4]))[:int(os.environ.get('BRIEF_BUSY', 15))]
    best = {}
    for r in x:
        if r['sg'] not in best or r['p'] > best[r['sg']]['p']: best[r['sg']] = r
    out['top_sg'] = [[n, (best[n].get('umd', '') if n in best else '-'), (best[n]['n'] if n in best else '거래 없음'), (f"{float(best[n]['a']):.0f}㎡" if n in best else '-'), (best[n].get('f', '') if n in best else '-'), (eok(best[n]['p']) if n in best else '-')] for n, _, _ in SG]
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
            'sg': {nm: {'now': st(rows[nm], ym), 'prev': st(rows[nm], prev(ym)), 'series': [st(rows[nm], m) for m in yms]} for nm in rows}}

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


# ───────── 토지 거래 나눠 보기 (부동산원 · 매입자 거주지별 · 지목별 : 토지거래 / 매입자 연령대별 : 토지매매) ─────────
SPL = [('buyer_home', '매입자 거주지', '합계', [('관할시군구내', '같은 시군'), ('관할시도내', '도내 다른 시군'), ('관할시도외_서울', '서울'), ('관할시도외_기타', '그 밖의 시도')]),
       ('land_jimok', '지목', '지목별합계', [('대지', '대지'), ('답', '답'), ('전', '전'), ('임야', '임야'), ('공장', '공장'), ('기타', '기타')]),
       ('buyer_age', '매입자 연령대', '합계', [('20대이하', '20대 이하'), ('30대', '30대'), ('40대', '40대'), ('50대', '50대'), ('60대', '60대'), ('70대이상', '70대 이상'), ('기타', '기타')])]
SPD = {}   # main 에서 채움 (토지 거래 나눠 보기)
OUT = {}   # main 에서 채움 (도 밖 매입자 비중 월별)
def split(ym):
    out = {}
    for key, lab, tot, cats in SPL:
        f = D('brief', f'{key}.json')
        if not os.path.exists(f): continue
        V = {}
        for r in json.load(open(f, encoding='utf-8'))['rows']:
            if r['m'] != ym or r['i'] != '필지수': continue
            nm = r['r'] if '>' not in r['r'] else r['r'].split('>')[1] if r['r'].count('>') == 1 else None
            if nm: V.setdefault(nm, {})[r['c']] = float(r['v'] or 0)
        if '경북' not in V or not V['경북'].get(tot): continue
        out[key] = {'lab': lab, 'tot': tot, 'cats': cats, 'v': V}
    return out
def out_series():   # 경북 토지 거래 중 도 밖 매입자 비중 (월별) : 서울 · 그 밖의 시도 · 둘의 합
    f = D('brief', 'buyer_home.json')
    if not os.path.exists(f): return None
    M = {}
    for r in json.load(open(f, encoding='utf-8'))['rows']:
        if r['r'] == '경북' and r['i'] == '필지수': M.setdefault(r['m'], {})[r['c']] = float(r['v'] or 0)
    ms = sorted(m for m, v in M.items() if v.get('합계'))
    if not ms: return None
    sv = [M[m].get('관할시도외_서울', 0) / M[m]['합계'] * 100 for m in ms]; ot = [M[m].get('관할시도외_기타', 0) / M[m]['합계'] * 100 for m in ms]
    return {'ms': ms, 'seoul': sv, 'etc': ot, 'out': [a + b for a, b in zip(sv, ot)], 'raw': M}
def sh(S, key, nm, c):   # 비중 (%)
    v = (S.get(key) or {}).get('v', {}).get(nm) or {}; t = v.get(S[key]['tot']) if key in S else None
    return None if not t else v.get(c, 0) / t * 100

# ───────── 그림 ─────────
def unit(ax, u):   # 단위는 축 이름 대신 왼쪽 위에 똑바로
    ax.set_ylabel(''); ax.annotate(f'({u})', xy=(0, 1.03), xycoords='axes fraction', fontsize=9.5, color='#5d6a66', ha='center', va='bottom')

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
    def ax0(w=7.2, h=1.4):
        fig, ax = plt.subplots(figsize=(w * GK, h * GK)); ax.spines[['top', 'right']].set_visible(False); ax.tick_params(labelsize=10); return fig, ax
    def xl(ax, ms):
        t = [i for i in range(len(ms)) if (len(ms) - 1 - i) % 3 == 0]; ax.set_xticks(t); ax.set_xticklabels([f'{ms[i][2:4]}.{ms[i][4:]}' for i in ax.get_xticks()], fontsize=10)
    def save(fig, name):
        p = os.path.join(od, name); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); out[name] = p
    if L:
        fig, ax = ax0(7.2, 1.45); x = range(len(L['ms']))
        ax.plot(x, L['전국']['s'], color=GREY, lw=2, label='전국'); ax.plot(x, L['경북']['s'], color=BLUE, lw=2.4, marker='o', ms=3, label='경북')
        ax.axhline(0, color='#ccc', lw=.8); xl(ax, L['ms']); unit(ax, '%'); ax.legend(frameon=False, fontsize=9.5, loc='lower right', bbox_to_anchor=(1, 1.0), ncol=2, borderaxespad=0)
        save(fig, '그림_1_지가변동률_추이.png')
        # 옆 표와 줄이 맞게 전국·경북도 맨 위에 (표 순서 그대로)
        nm = ['전국', '경북'] + [n for n, _, _ in SG if n in L['sg']]; v = [L[n]['m'] if n in ('전국', '경북') else L['sg'][n]['m'] for n in nm]
        fig, ax = ax0(3.4, 5.6); y = range(len(nm))
        ax.barh(y, v, color=[GREY if n == '전국' else INK if n == '경북' else BLUE if x < 0 else RED for n, x in zip(nm, v)], height=.62); ax.axvline(0, color='#888', lw=.8)
        ax.set_ylim(len(nm) - .5, -.5); ax.margins(y=0)
        ax.axvline(L['경북']['m'], color=INK, lw=1, ls='--', label=f"경북 {sgn(L['경북']['m'], 3)}")
        ax.set_yticks(list(y)); ax.set_yticklabels(nm, fontsize=9.5); ax.tick_params(axis='x', labelsize=9.5)
        ax.legend(frameon=False, fontsize=9.5, loc='lower left', bbox_to_anchor=(0, 1.0), borderaxespad=0); ax.annotate('(%)', xy=(1, 1.01), xycoords='axes fraction', fontsize=9.5, color='#5d6a66', ha='right', va='bottom')
        save(fig, '그림_2_시군별_지가변동률.png')
    ms = R['yms']
    if 'land_tx' in R:
        fig, ax = ax0(); x = range(len(ms)); a = R['land_tx']['경북']['s']; b = R.get('pure_tx', {}).get('경북', {}) or {}
        ax.bar(x, [v or 0 for v in a], color=[BLUE if i == len(ms) - 1 else LB for i in x], label='전체 토지')
        if b: ax.plot(x, b['s'], color=INK, lw=2, marker='o', ms=3, label='순수 토지')
        xl(ax, ms); unit(ax, '필지'); ax.legend(frameon=False, fontsize=9.5, loc='lower right', bbox_to_anchor=(1, 1.0), ncol=2, borderaxespad=0)
        save(fig, '그림_3_토지거래량.png')
    if 'house_tx' in R:
        fig, ax = ax0(); x = range(len(ms)); a = R['house_tx']['경북']['s']
        ax.bar(x, [v or 0 for v in a], color=[BLUE if i == len(ms) - 1 else LB for i in x]); xl(ax, ms); unit(ax, '호')
        save(fig, '그림_4_주택매매거래량.png')
    if 'apt_idx' in R:
        m12 = ms[-12:]; fig, ax = ax0(7.2, 2.6); x = range(12)
        for key, lab, c, ls in (('apt_idx', '경북 매매', BLUE, '-'), ('apt_jidx', '경북 전세', RED, '-')):
            if key in R: ax.plot(x, R[key]['경북']['s'], color=c, lw=2.2, ls=ls, marker='o', ms=3, label=lab)
        for key, lab, c in (('apt_idx', '전국 매매', GREY), ('apt_jidx', '전국 전세', '#e6a3a5')):
            if key in R and R[key]['전국']: ax.plot(x, R[key]['전국']['s'], color=c, lw=1.4, ls='--', label=lab)
        ax.axhline(0, color='#ccc', lw=.8); ax.set_xticks(list(x)); ax.set_xticklabels([f'{m[2:4]}.{m[4:]}' for m in m12], fontsize=10)
        unit(ax, '전월 대비 %'); ax.legend(frameon=False, fontsize=9.5, loc='lower right', bbox_to_anchor=(1, 1.0), ncol=4, borderaxespad=0)
        save(fig, '그림_5_아파트가격지수_변동률.png')
    return out

def split_chart(S, od, imgs):
    if not S: return
    import matplotlib.pyplot as plt
    ks = [k for k, *_ in SPL if k in S]
    fig, axs = plt.subplots(len(ks), 1, figsize=(7.2 * GK, (1.1 * len(ks) + .15) * GK))
    axs = axs if len(ks) > 1 else [axs]
    PAL = ['#0f3d7a', '#1b64be', '#5b8fd6', '#9dbbe6', '#cfdcf0', '#e8eef7', '#b9bfc8']
    for ax, k in zip(axs, ks):
        x = S[k]; ax.spines[['top', 'right', 'left', 'bottom']].set_visible(False); ax.set_xticks([]); ax.set_xlim(0, 100)
        cats = x['cats']; cols = PAL[:len(cats) - (1 if cats[-1][0] == '기타' else 0)] + (['#b9bfc8'] if cats[-1][0] == '기타' else [])
        for yi, nm in enumerate(('경북', '전국')):
            left = 0
            for (c, lab), col in zip(cats, cols):
                w = sh(S, k, nm, c) or 0
                ax.barh(yi, w, left=left, color=col, height=.62, edgecolor='white', linewidth=.6)
                if w >= 6: ax.text(left + w / 2, yi, f'{rnd(w, 1):.1f}', ha='center', va='center', fontsize=9, fontweight='bold', color='white' if col in PAL[:3] else '#1b2340')
                left += w
        ax.set_yticks([0, 1]); ax.set_yticklabels(['경북', '전국'], fontsize=10); ax.set_ylim(1.5, -.5); ax.tick_params(length=0)
        ax.set_title(x['lab'] + (' (토지 매매)' if k == 'buyer_age' else ''), fontsize=10.5, fontweight='bold', loc='left', pad=3)
        ax.legend([plt.Rectangle((0, 0), 1, 1, color=c) for c in cols], [l for _, l in cats], frameon=False, fontsize=9, ncol=len(cats),
                  loc='upper left', bbox_to_anchor=(0, -.02), handlelength=1, handleheight=.9, columnspacing=.9, borderaxespad=0)
    fig.tight_layout(h_pad=1.2)
    p = os.path.join(od, '그림_7_토지거래_나눠보기.png'); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); imgs['그림_7_토지거래_나눠보기.png'] = p

def out_chart(O, ym, od, imgs):
    if not O or ym not in O['ms']: return
    import matplotlib.pyplot as plt
    i = O['ms'].index(ym); ms = O['ms'][:i + 1]; x = range(len(ms))
    fig, ax = plt.subplots(figsize=(7.2 * GK, 1.55 * GK)); ax.spines[['top', 'right']].set_visible(False); ax.tick_params(labelsize=10)
    ax.bar(x, O['seoul'][:i + 1], color='#1b64be', width=.62, label='서울')
    ax.bar(x, O['etc'][:i + 1], bottom=O['seoul'][:i + 1], color='#b7c7e3', width=.62, label='그 밖의 시도')
    for j in x: ax.text(j, O['out'][j] + .6, f"{rnd(O['out'][j], 1):.1f}", ha='center', va='bottom', fontsize=9, color='#1b2340', fontweight='bold' if j == len(ms) - 1 else 'normal')
    ax.set_ylim(0, max(O['out'][:i + 1]) * 1.22); ax.set_xticks(list(x)); ax.set_xticklabels([f'{m[2:4]}.{m[4:]}' if (len(ms) - 1 - j) % 2 == 0 else '' for j, m in enumerate(ms)], fontsize=10); unit(ax, '%')
    ax.legend(frameon=False, fontsize=9.5, loc='lower right', bbox_to_anchor=(1, 1.0), ncol=2, borderaxespad=0)
    p = os.path.join(od, '그림_8_도밖_매입자_비중.png'); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); imgs['그림_8_도밖_매입자_비중.png'] = p

# ───────── 공통 숫자 꾸러미 ─────────
def n0(v): return '-' if v is None else f'{rnd(v, 0):,.0f}'
def g(R, k, w='경북'): return (R.get(k) or {}).get(w) if w in ('경북', '전국') else ((R.get(k) or {}).get('sg') or {}).get(w)

def rent_chart(W, od, imgs):
    if not W or not W['yms']: return
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(7.2 * GK, 1.9 * GK)); ax.spines[['top', 'right']].set_visible(False); ax.tick_params(labelsize=10)
    x = range(len(W['yms'])); j = [s['j'] for s in W['all']['series']]; w = [s['w'] for s in W['all']['series']]
    ax.bar(x, j, color='#1b64be', label='전세'); ax.bar(x, w, bottom=j, color='#b7c7e3', label='월세')
    ax.set_xticks(list(x)); ax.set_xticklabels([f'{m[2:4]}.{m[4:]}' for m in W['yms']], fontsize=10); unit(ax, '건')
    ax.legend(frameon=False, fontsize=9.5, loc='lower right', bbox_to_anchor=(1, 1.0), ncol=2, borderaxespad=0); p = os.path.join(od, '그림_6_아파트_전월세.png'); fig.savefig(p, dpi=200, bbox_inches='tight'); plt.close(fig); imgs['그림_6_아파트_전월세.png'] = p

# ───────── 문장 (사실만) ─────────
def sentences(ym, L, R, A, W, short=False):
    S = SPD
    t = []   # (절 이름표, 문장, 보조 문장인가)
    if L:
        e, k = L['경북'], L['전국']
        t.append(('지가', f"{ymk(ym)} 경북 지가변동률은 {ts(e['m'], 3)}로 전월({ts(e['p'], 3)})보다 {chg(e['m'] - e['p'], 3, '%p', '높고', '낮고')}, 전국({ts(k['m'], 3)})보다 {chg(e['m'] - k['m'], 3, '%p', '높다', '낮다')}. {ym[:4]}년 누계는 경북 {ts(e['c'], 3)}, 전국 {ts(k['c'], 3)}이다.", 0))
        sg = L['sg']; up = sorted(sg, key=lambda n: -sg[n]['m']); neg = [n for n, _, _ in SG if n in sg and sg[n]['m'] < 0]
        t.append(('지가', f"시군별로는 {', '.join(f'{n}({ts(sg[n]['m'], 3)})' for n in up[:3])} 순으로 높았고, " + (f"하락한 시군은 {len(neg)}곳({', '.join(neg)})이다." if neg else '하락한 시군은 없다.'), 1))
    for key, lab, unit in (('land_tx', '토지 거래(전체)', '필지'), ('pure_tx', '순수토지 거래', '필지'), ('house_tx', '주택 매매 거래(아파트·단독·연립·다세대 등 모든 주택)', '호')):
        x = g(R, key)
        if not x: continue
        t.append((key, f"{lab}는 {n0(x['v'])}{unit}로 전월({n0(x['p'])}{unit}) 대비 {chg(x['m'])}, 전년 동월({n0(x['yago'])}{unit}) 대비 {chg(x['y'])}하였다.", 0))
        sg = R[key]['sg']; top = sorted(sg, key=lambda n: -sg[n]['v'])[:3]
        t.append((key, f"거래가 많은 시군은 {', '.join(f'{n}({n0(sg[n]['v'])}{unit})' for n in top)} 순이다.", 1))
    for key, *_ in (SPL if S else []):   # 토지 거래 나눠 보기 (경북 · 필지 · 비중)
        if key not in S: continue
        x = S[key]; v = x['v']['경북']; tot = v[x['tot']]
        cats = sorted(x['cats'], key=lambda q: -v.get(q[0], 0)) if key == 'land_jimok' else x['cats']
        part = ', '.join(f"{lab} {n0(v.get(c, 0))}필지({rnd(sh(S, key, '경북', c), 1):.1f}%)" for c, lab in cats)
        if key == 'buyer_home': t.append(('split', f"매입자 거주지별로 보면 경북 토지 거래 {n0(tot)}필지 중 {part}이다.", 0))
        elif key == 'land_jimok': t.append(('split', f"지목별로는 {part} 순이다.", 1))
        else: t.append(('split', f"토지 매매 {n0(tot)}필지의 매입자 연령대는 {part}이다.", 1))
    O = OUT
    if O and ym in O['ms'] and not short:
        i = O['ms'].index(ym); c, sv = O['out'][i], O['seoul'][i]
        if i: t.append(('out', f"경북 토지 거래 중 도 밖 매입자(서울·그 밖의 시도) 비중은 {rnd(c, 1):.1f}%로 전월({rnd(O['out'][i - 1], 1):.1f}%)보다 {chg(rnd(c, 1) - rnd(O['out'][i - 1], 1), 1, '%p', '높다', '낮다')}.", 0))
        else: t.append(('out', f"경북 토지 거래 중 도 밖 매입자(서울·그 밖의 시도) 비중은 {rnd(c, 1):.1f}%이다.", 0))
        t.append(('out', f"서울 매입자 비중은 {rnd(sv, 1):.1f}%" + (f"(전월 {rnd(O['seoul'][i - 1], 1):.1f}%)" if i else '') + f", 그 밖의 시도는 {rnd(O['etc'][i], 1):.1f}%" + (f"(전월 {rnd(O['etc'][i - 1], 1):.1f}%)" if i else '') + "이다.", 1))
        lo, hi = min(range(i + 1), key=lambda j: O['out'][j]), max(range(i + 1), key=lambda j: O['out'][j])
        if i >= 5: t.append(('out', f"최근 {i + 1}개월 중 가장 높은 달은 {ymk(O['ms'][hi])}({rnd(O['out'][hi], 1):.1f}%), 가장 낮은 달은 {ymk(O['ms'][lo])}({rnd(O['out'][lo], 1):.1f}%)이다.", 1))
    for key, lab in (('apt_idx', '아파트 매매가격지수'), ('apt_jidx', '아파트 전세가격지수')):
        x = g(R, key); k = g(R, key, '전국')
        if x: t.append(('price', f"{lab}는 경북 전월 대비 {ts(x['m'], 2)}, 올해 누계 {ts(x['c'], 2)}이다" + (f" (전국 전월 대비 {ts(k['m'], 2)}, 누계 {ts(k['c'], 2)})." if k else '.'), 0))
    if A:
        a = A['all']
        if a['now']['med']: t.append(('price', f"{ymk(ym)} 거래된 경북 아파트의 3.3㎡당 중위 가격은 {rnd(a['now']['med'], 0):,.0f}만 원이다" + (f" (전월 {a['prev']['med']:,.0f}만 원)." if a['prev']['med'] else '.'), 1))
    if W:
        a, b = W['all']['now'], W['all']['prev']
        t.append(('rent', f"{ymk(ym)} 경북 아파트 전월세 계약은 {a['n']:,}건(전세 {a['j']:,}건, 월세 {a['w']:,}건)으로 전월({b['n']:,}건) 대비 {chg(pct(a['n'], b['n']))}하였다. 전세 비중은 {a['jr']:.1f}%이다." if a['n'] else f"{ymk(ym)} 경북 아파트 전월세 계약 자료가 없다.", 0))
        if a['jp']: t.append(('rent', f"전세 계약의 3.3㎡당 보증금 중위값은 {rnd(a['jp'], 0):,.0f}만 원이다" + (f" (전월 {rnd(b['jp'], 0):,.0f}만 원)." if b['jp'] else '.'), 1))
        if a['rn'] is not None: t.append(('rent', f"갱신 계약은 전체의 {rnd(a['rn'], 1):.1f}%이며" + (f", 전세 갱신 때 보증금 변동률 중위값은 {ts(a['up'])}이다." if a['up'] is not None else '이다.'), 1))
    return t if not short else [x for x in t if not x[2]]

SRC = '자료 : 한국부동산원(전국지가변동률조사, 부동산거래현황(행정구역·매입자 거주지·지목·매입자 연령대별), 전국주택가격동향조사), 국토교통부(아파트 매매·전월세 실거래가 공개 자료)'
NOTE = ['지가 누계는 월 변동률을 이어 계산한 값', '가격지수 변동률은 지수에서 계산하며 부동산원 공표 지역(경북 11개 시군)만 있음',
        '실거래 가격은 해제 거래를 빼고, 3.3㎡당 중위값은 5건 이상일 때만 냄', '전월세는 아파트만', '토지 거래 나눠 보기의 매입자 거주지·지목은 토지 거래(전체), 매입자 연령대는 토지 매매 기준', '+는 상승·증가, -는 하락·감소']
# 실거래(매매·전월세)는 계약 후 30일 안에 신고 → 만든 날까지 신고된 자료임을 적음
TXD = ''
def txd(ym):   # 실거래 기준일 = 그 호를 내는 날 (다음 달 22일) · 그보다 일찍 만들면 만든 날
    y, m = int(ym[:4]), int(ym[4:]) + 1
    if m > 12: y, m = y + 1, 1
    pub = datetime.date(y, m, 22); today = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).date()
    return min(pub, today).strftime('%Y. %m. %d.')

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
        T['house'] = ('시군별 주택 매매 거래량 (단위 호 · 아파트·단독·다가구·연립·다세대 모두)', ['구분', ymk(ym), '전월', '전년 동월', '전월比', '전년동월比'], [hr('전국'), hr('경북')] + [hr(n) for n, _, _ in SG])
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
        T['top_sg'] = ('시군별 최고가 아파트 매매', ['시군', '읍면동', '단지', '전용', '층', '금액'], A['top_sg'])
        T['high'] = ('금액이 높은 아파트 매매', ['시군', '읍면동', '단지', '전용', '층', '금액'], [[h[0], h[1], h[2], f'{h[3]:.0f}㎡', h[4], eok(h[5])] for h in A['high']])
    if SPD.get('buyer_home') or SPD.get('land_jimok'):
        def pr(n):
            v = (SPD.get('buyer_home') or {}).get('v', {}).get(n) or {}
            def p_(k, *cs):
                x = [sh(SPD, k, n, c) for c in cs] if k in SPD else [None]
                return '-' if any(y is None for y in x) else f"{rnd(sum(x), 1):.1f}"
            return [n, n0(v.get('합계')), p_('buyer_home', '관할시군구내'), p_('buyer_home', '관할시도내'), p_('buyer_home', '관할시도외_서울'), p_('buyer_home', '관할시도외_기타'),
                    p_('land_jimok', '대지'), p_('land_jimok', '전', '답'), p_('land_jimok', '임야')]
        T['split'] = (f'시군별 토지 거래 나눠 보기 ({ymk(ym)} · 비중 %)', ['구분', '토지 거래(필지)', '매입자 같은 시군', '도내 다른 시군', '서울', '그 밖의 시도', '대지', '전·답', '임야'],
                      [pr('전국'), pr('경북')] + [pr(n) for n, _, _ in SG])
    if SPD.get('buyer_age'):
        ac = SPD['buyer_age']['cats']
        def ar(n):
            v = SPD['buyer_age']['v'].get(n) or {}
            return [n, n0(v.get('합계'))] + [('-' if sh(SPD, 'buyer_age', n, c) is None else f"{rnd(sh(SPD, 'buyer_age', n, c), 1):.1f}") for c, _ in ac]
        T['age'] = (f'시군별 토지 매매 매입자 연령대 ({ymk(ym)} · 비중 %)', ['구분', '토지 매매(필지)'] + [l for _, l in ac], [ar('전국'), ar('경북')] + [ar(n) for n, _, _ in SG])
    def wr(n, s): return [n, n0(s['now']['n']), n0(s['now']['j']), n0(s['now']['w']), f"{rnd(s['now']['jr'], 1):.1f}" if s['now']['jr'] is not None else '-', n0(s['now']['jp']), sgn(pct(s['now']['n'], s['prev']['n']))]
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
def sg_map(vals, od, name, unit='%', d=3, title='', small=False):
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.patches import Polygon
    from matplotlib.colors import TwoSlopeNorm
    G = json.load(open(D('sgg.geojson'), encoding='utf-8'))
    code2 = {c: n for n, _, cs in SG for c in cs}
    v = [x for x in vals.values() if x is not None]
    if not v: return None
    lim = max(abs(min(v)), abs(max(v))) or 1
    norm = TwoSlopeNorm(vmin=-lim, vcenter=0, vmax=lim); cmap = plt.get_cmap('RdBu_r')   # 빨강 = 상승·증가, 파랑 = 하락·감소
    fig = plt.figure(figsize=(6.4, 5.6)); ax = fig.add_axes([0, 0, .86, 1]); ins = fig.add_axes([.84, .78, .14, .16])
    cen = {}
    for f in G['features']:
        c = f['properties']['c']
        if c not in code2: continue
        nm = code2[c]; val = vals.get(nm); a = ins if nm == '울릉군' else ax
        polys = f['geometry']['coordinates'] if f['geometry']['type'] == 'MultiPolygon' else [f['geometry']['coordinates']]
        for P in polys:
            a.add_patch(Polygon(P[0], closed=True, fc=cmap(norm(val)) if val is not None else '#eeeeee', ec='white', lw=.8))
            cen.setdefault(nm, []).append((len(P[0]), P[0], a))
    for a in (ax, ins): a.autoscale_view(); a.set_aspect(1.2); a.axis('off')
    ins.set_xlim(130.76, 130.96); ins.set_ylim(37.42, 37.56)   # 울릉도만 크게
    ins.set_title('울릉군 (위치 옮김)', fontsize=9, color='#5b6580', pad=2)
    fig.canvas.draw(); rd = fig.canvas.get_renderer()
    import numpy as np
    from matplotlib.path import Path as MPath
    for nm, Ls in cen.items():
        _, ring, a = max(Ls, key=lambda t: t[0])   # 가장 큰 섬(본토)에 이름
        val = vals.get(nm)
        dark = val is not None and abs(norm(val) - .5) > .3   # 진한 칸은 흰 글씨
        t = a.text(0, 0, f"{nm[:-1]}\n{ts(val, d, unit) if val is not None else '-'}", ha='center', va='center', fontsize=(10.5 if small else 9.6) if a is ax else (9 if small else 8.5), color='white' if dark else '#1b2340', linespacing=1.05, fontweight='bold')
        # 글씨 상자 크기(지도 좌표) → 상자가 시군 안에 가장 넉넉히 들어가는 자리 찾기
        path = MPath(ring); R_ = np.array(ring); mnx, mny = R_.min(0); mxx, mxy = R_.max(0)
        gx, gy = np.meshgrid(np.linspace(mnx, mxx, 40), np.linspace(mny, mxy, 40)); C = np.c_[gx.ravel(), gy.ravel()]; C = C[path.contains_points(C)]
        if not len(C): C = R_.mean(0)[None]
        u = np.array([(i, j) for i in np.linspace(-1, 1, 7) for j in np.linspace(-1, 1, 5)])
        fs0 = t.get_fontsize()
        for sh in (1, .92, .85, .78):   # 좁은 시군은 글씨를 조금씩 줄여서라도 안에 넣기
            t.set_fontsize(fs0 * sh); bb = t.get_window_extent(rd); inv = a.transData.inverted()
            (x0, y0), (x1, y1) = inv.transform([[bb.x0, bb.y0], [bb.x1, bb.y1]]); bw, bh = (x1 - x0) / 2 * 1.04, (y1 - y0) / 2 * 1.04
            def frac(k): return np.array([path.contains_points(c + u * [bw * k, bh * k]).mean() for c in C])
            f1 = frac(1.0); sc = f1 * 2 + frac(1.35) + frac(1.8) * .5; i = int(sc.argmax())
            if f1[i] >= .99: break
        x, y = C[i]; t.set_position((x, y))
    p = os.path.join(od, name); fig.savefig(p, dpi=200, bbox_inches='tight', transparent=True); plt.close(fig); return p


# ───────── 문장 강조 (PDF만 · 글은 그대로) : 증감은 빨강·파랑 굵게, 첫 숫자 굵게, 시군 이름 굵게, 절 첫 문장은 형광펜 ─────────
SGN = '|'.join(n for n, _, _ in SG)
def hl(x, sub=False, mark=False):
    x = re.sub(r'(-?\d[\d,]*(?:\.\d+)?%p? (?:증가|높고|높다))', r'<span class="up">\1</span>', x)
    x = re.sub(r'(-?\d[\d,]*(?:\.\d+)?%p? (?:감소|낮고|낮다))', r'<span class="dn">\1</span>', x)
    if sub: x = re.sub(rf'({SGN})(?=\()', r'<b>\1</b>', x)
    else: x = re.sub(r'(?<![\d,.])(-?\d[\d,]*(?:\.\d+)?(?:%|필지|호|건|만 원))(?=로|이다|으로|,| \()', r'<b>\1</b>', x, count=1)
    return f'<span class="mk">{x}</span>' if mark else x

# ───────── 보고서 (PDF) : 경북 꼴 · 지도로 시작 · 땅 → 집 → 시군 순 ─────────
CSS = """table.tight{line-height:1.18;margin-bottom:0}table.tight td{padding:.9px 5px}@page{size:A4;margin:16mm 15mm 18mm}*{box-sizing:border-box}
body{font-family:"Malgun Gothic","Noto Sans CJK KR",sans-serif;color:#1d2a26;font-size:13pt;line-height:1.6;margin:0}
.blk{break-inside:avoid;page-break-inside:avoid}
table.wide{font-size:11pt;line-height:1.2}table.wide td{padding:1px 6px}
td.bc{position:relative;width:30%;padding:0;border-left:1px solid #e1e7e5}.bz{position:absolute;left:50%;top:0;bottom:0;border-left:1px solid #9aa6a2}
.bd{position:absolute;top:0;bottom:0;border-left:1px dashed #1d2a26}
.bb{position:absolute;top:24%;bottom:24%;background:#d7262b}.bb.n{background:#1b64be}tr.hl .bb{background:#1d2a26}
th.bh{text-align:center;font-weight:400;font-size:10pt;color:#5d6a66}
.pb{page-break-before:always}
table.sbig{font-size:12pt;line-height:1.3}table.sbig td{padding:2.5px 5px}
table.big{font-size:12pt;line-height:1.4}table.big td{padding:var(--bp,4px) 7px}
.cv{height:262mm;display:flex;flex-direction:column}
.cv .t1{font-size:13pt;color:#0d5c4a;font-weight:700;margin-top:6mm}
.cv h1{font-size:34pt;line-height:1.1;margin:2mm 0 1mm;letter-spacing:-.03em}.cv h1 em{font-style:normal;color:#0d5c4a}
.cv .t2{font-size:12pt;font-weight:700;color:#5d6a66;border-bottom:1px solid #cfd8d5;padding-bottom:4mm}
.cv .map{flex:1;display:flex;align-items:center;justify-content:center}.cv .map img{width:96%}
.cv .mc{font-size:11.5pt;font-weight:700;color:#3e4b47;text-align:center;margin-top:-4mm}
.strip{display:flex;border-top:3px solid #0d5c4a;border-bottom:1px solid #cfd8d5;margin-top:4mm}
.strip div{flex:1;padding:7px 9px;border-left:1px solid #cfd8d5}.strip div:first-child{border-left:0}
.strip span{display:block;font-size:11pt;font-weight:700;color:#3e4b47}.strip b{font-size:21pt;letter-spacing:-.03em}.strip small{display:block;font-size:10.5pt;font-weight:700;color:#3e4b47;line-height:1.4}.strip .na b{color:#aab4b1}
.toca .map img{width:auto;max-width:96%;max-height:138mm}
.cv .toc{display:flex;justify-content:space-between;margin-top:4mm;padding:3mm 0;border-bottom:1px solid #cfd8d5;font-size:12.5pt;font-weight:700}.cv .toc span{flex:1}.cv .toc i{font-style:normal;font-family:Georgia,serif;color:#0d5c4a;font-size:15pt;margin-right:5px}.cv .toc b{color:#3e4b47;margin-left:8px;font-size:11.5pt;font-weight:700}.cv .toc b:before{content:'… ';color:#9aa6a2}
.cv .org{display:flex;justify-content:space-between;font-size:11pt;font-weight:700;color:#3e4b47;margin-top:4mm}
.part{margin:0 0 8px;padding-bottom:5px;border-bottom:1px solid #0d5c4a;display:flex;align-items:flex-end;gap:10px;page-break-after:avoid}
.part i{font-style:normal;font-family:Georgia,serif;font-size:30pt;line-height:.9;color:#0d5c4a}.part h2{font-size:20pt;margin:0;line-height:1.1}.part span{margin-left:auto;font-size:11.5pt;color:#5d6a66}
h3{font-size:15pt;margin:10px 0 3px;color:#0d5c4a;page-break-after:avoid}
ul.t{margin:3px 0 6px;padding-left:17px;line-height:1.55}ul.t li{margin:3px 0}ul.t li.s{list-style:"· ";color:#3e4b47}
img{width:100%;margin:0 0 2px}table{width:100%;border-collapse:collapse;font-size:11pt;line-height:1.2;margin:2px 0 8px;page-break-inside:avoid}.eq table,.sgl{font-size:10.8pt;line-height:1.18}
th{text-align:right;border-top:2px solid #1d2a26;border-bottom:1px solid #1d2a26;padding:3px 4px;font-weight:700;background:#f2f6f5}td{border-bottom:1px solid #e1e7e5;padding:1px 6px;text-align:right}.eq td,.sgl td{padding:1px 5px}
td.l{text-align:left}tr.hl td{font-weight:700;background:#f7faf9}
.sgl td:first-child{font-weight:700;width:64px;white-space:nowrap}
.wait{font-size:12pt;color:#5d6a66;padding:6px 0 6px 10px;border-left:3px solid #c9a227;margin:6px 0}
.memo{color:#5d6a66;min-height:12mm;margin-top:4px}
.two{display:flex;gap:10px;align-items:flex-start}.mp{justify-content:center}.mp>div{flex:0 0 auto!important}.mp img{height:74mm;width:auto}.mt{font-size:12.5pt;font-weight:700;color:#0d5c4a;margin:0 0 2px}.mc2{font-size:11pt;color:#5d6a66;text-align:center;margin:0 0 4px}.two>div{flex:1;min-width:0}
ul.t b{font-weight:700;color:#14201c}ul.t .up{color:#c8102e;font-weight:700}ul.t .dn{color:#1b64be;font-weight:700}
ul.t .mk{background:#fff1b0;padding:1px 0;-webkit-box-decoration-break:clone;box-decoration-break:clone}
.fold{display:flex;gap:8px;align-items:flex-start}.fold table{flex:1}table.fd{font-size:10pt}table.fd th{font-size:9.4pt;white-space:nowrap;line-height:1.15;padding:2px 3px;text-align:center;vertical-align:bottom}table.fd th.gp{border-bottom:1px solid #9aa6a2;padding-bottom:1px;color:#0d5c4a}table.fd thead tr+tr th{border-top:0}table.fd td{padding:1.4px 3px}table.fd td:first-child{width:auto}
.note{font-size:9.5pt;line-height:1.45;color:#5d6a66;border-top:1px solid #e1e7e5;padding-top:4px;margin-top:8px}"""

def html_table(t, h3=True, cls='', bars=None):
    # bars : 줄마다 값 (None이면 빈칸) → 표 오른쪽에 막대 칸을 붙여 숫자와 막대가 한 줄에 맞음
    title, head, rows = t
    lefts = {i for i, h in enumerate(head) if h in ('시군', '읍면동', '단지', '구분')}
    if bars:
        # 전국은 막대 없음 (시군과 크기가 달라 눈금이 무너짐) · 경북 값은 세로 점선
        gb = next((v for r, v in zip(rows, bars) if r[0] == '경북'), None)
        lim = max(abs(v) for r, v in zip(rows, bars) if v is not None and r[0] != '전국') * 1.08 or 1
        def bar(v, nm):
            dl = f'<div class="bd" style="left:{50 + gb / lim * 50:.1f}%"></div>' if gb is not None else ''
            if v is None or nm == '전국': return f'<td class="bc"><div class="bz"></div></td>'
            w = abs(v) / lim * 50
            side = f'left:50%;width:{w:.1f}%' if v >= 0 else f'left:{50 - w:.1f}%;width:{w:.1f}%'
            return f'<td class="bc"><div class="bz"></div>{"" if nm == "경북" else dl}<div class="bb {"n" if v < 0 else ""}" style="{side}"></div></td>'
        head = head + [bars_t if (bars_t := '이번 달 막대 (점선 경북)') else '']
    tr = ''.join(f'<tr class="{"hl" if r[0] in ("경북", "전국") else ""}">' + ''.join(f'<td class="{"l" if i in lefts else ""}">{c}</td>' for i, c in enumerate(r)) + (bar(bars[j], r[0]) if bars else '') + '</tr>' for j, r in enumerate(rows))
    return (f'<h3>{title}</h3>' if h3 else '') + f'<table class="{cls}"><thead><tr>{"".join(f'<th class="{"bh" if bars and k == len(head) - 1 else ""}" style="{"text-align:left" if k in lefts else ""}">{h.replace(' (', '<br>(') if 'sgl' in cls else h}</th>' for k, h in enumerate(head))}</tr></thead><tbody>{tr}</tbody></table>'

def fold_split(t, cut=12):   # 「시군별 토지 거래 나눠 보기」를 좌우 두 단으로 접음 (전국·경북·포항~경산 | 의성~울릉)
    title, head, rows = t
    sub = ['필지', '같은<br>시군', '도내<br>타시군', '서울', '그 밖<br>시도', '대지', '전·답', '임야']
    def one(rs):
        th = '<tr><th rowspan="2" style="text-align:left">구분</th><th rowspan="2">토지 거래<br>(필지)</th><th colspan="4" class="gp">매입자 거주지 (%)</th><th colspan="3" class="gp">지목 (%)</th></tr><tr>' + ''.join(f'<th>{h}</th>' for h in sub[1:]) + '</tr>'
        tr = ''.join(f'<tr class="{"hl" if r[0] in ("경북", "전국") else ""}">' + ''.join(f'<td class="{"l" if i == 0 else ""}">{c}</td>' for i, c in enumerate(r)) + '</tr>' for r in rs)
        return f'<table class="sgl tight fd"><thead>{th}</thead><tbody>{tr}</tbody></table>'
    return f'<h3>{title}</h3><div class="fold">{one(rows[:cut])}{one(rows[cut:])}</div>'

def arw(v, d=1, unit='%'):   # 전월 대비 : +증가(빨강) · -감소(파랑) · 변동 없음
    if v is None: return '-'
    if round(v, d) == 0: return '<i style="font-style:normal;color:#5d6a66">변동 없음</i>'
    return f'<i style="font-style:normal;font-weight:700;color:{"#c8102e" if v > 0 else "#1b64be"}">{sgn(v, d, unit)}</i>'

def strip(ym, L, R, A, W, which):
    def k(t, v, s, na=False): return f'<div class="{"na" if na else ""}"><span>{t}</span><b>{v}</b><small>{s}</small></div>'
    K = {}
    if L: K['land'] = k('지가변동률', sgn(L['경북']['m'], 3), f"전월 대비 {arw(L['경북']['m'] - L['경북']['p'], 3, '%p')}<br>전국 {sgn(L['전국']['m'], 3)}")
    for key, t, u in (('land_tx', '토지 거래', '필지'), ('pure_tx', '순수토지 거래', '필지'), ('house_tx', '주택 매매(전체 유형)', '호')):
        x = g(R, key)
        if x: K[key] = k(t, f"{n0(x['v'])}{u}", f"전월 대비 {arw(x['m'])}")
    for key, t in (('apt_idx', '아파트 매매가격지수'), ('apt_jidx', '아파트 전세가격지수')):
        x = g(R, key)
        if x: K[key] = k(t, sgn(x['m'], 2), f"전월 대비 · 누계 {sgn(x['c'], 2)}")
    if W and W['all']['now']['n']:
        w = W['all']; K['rent'] = k('아파트 전월세', f"{w['now']['n']:,}건", f"전월 대비 {arw(pct(w['now']['n'], w['prev']['n']))}")
    return '<div class="strip">' + ''.join(K[x] for x in which if x in K) + '</div>'

def sg_lines(ym, L, R, W):
    rows = []
    for n, _, _ in SG:
        l = L['sg'].get(n, {}); a, b, h = (g(R, 'land_tx', n) or {}), (g(R, 'pure_tx', n) or {}), (g(R, 'house_tx', n) or {})
        w = W['sg'].get(n) if W else None
        rows.append([n, sgn(l.get('m'), 3), f"{n0(a.get('v'))} ({sgn(a.get('m'))})", f"{n0(b.get('v'))} ({sgn(b.get('m'))})", f"{n0(h.get('v'))} ({sgn(h.get('m'))})", n0(w['now']['n']) if w else '-'])
    return ('', ['시군', '지가변동률(%)', '토지 거래 필지 (전월 대비)', '순수토지 필지 (전월 대비)', '주택 매매 호 (전월 대비)', '아파트 전월세(건)'], rows)

# 양옆에 표와 그림을 둘 때 : 그림 높이 = 표 높이 (제목 줄 포함), 너비는 칸에 맞춤
EQJS = """document.querySelectorAll('.eq').forEach(e=>{const t=e.querySelector('table'),h3=e.querySelector('h3'),im=e.querySelector('img');if(!t||!im)return;
const H=t.offsetHeight+(h3?h3.offsetHeight+parseFloat(getComputedStyle(h3).marginTop)+parseFloat(getComputedStyle(h3).marginBottom):0);
im.style.height=H+'px';im.style.width='100%';im.style.objectFit='contain';im.style.objectPosition='center top'})"""

PAGES = {}   # 실제 쪽 번호 (알림 한글 파일에 「○쪽(알림)」으로 씀)
TOC = os.environ.get('BRIEF_TOC', 'a')   # 표지 목차 : a = 숫자 띠 아래 한 줄(쪽 번호) · b = 부제 줄 · 그 밖 = 없음
TOCKEY = {'Ⅰ': '지가 · 토지 거래', 'Ⅱ': '주택 매매 · 아파트 가격 · 전월세', 'Ⅲ': '22개 시군 · 직제순', 'Ⅳ': '담당자가 적는 칸'}
def pdf(ym, L, R, A, W, imgs, path, short, no='제1호 · 시험판'):
    def img(n): return f'<img src="data:image/png;base64,{base64.b64encode(open(imgs[n], "rb").read()).decode()}">' if n in imgs and imgs[n] else ''
    S = sentences(ym, L, R, A, W, short)
    def ps(*keys, only_main=False):
        out, first = [], True
        for k, x, sub in S:
            if k not in keys or (only_main and sub): continue
            out.append(f'<li class="{"s" if sub else ""}">{hl(x, sub, first and not sub)}</li>'); first = first and sub
        return '<ul class="t">' + ''.join(out) + '</ul>'
    def part(n, t, src=''): return f'<div class="part"><i>{n}</i><h2>{t}</h2><span>{src}</span></div>'
    T = tables(ym, L, R, A, W)
    ALL = ['land', 'land_tx', 'pure_tx', 'house_tx', 'apt_idx', 'apt_jidx', 'rent']
    if short:
        body = f"""<div class="part" style="border-bottom-width:3px"><h2 style="font-size:21pt">이달의 경북 부동산</h2><span>{ymk(ym)} · {no} · 한 장 보기</span></div>
<div class="two"><div>{img('지도_지가.png')}</div><div>{ps('지가', 'land_tx', 'pure_tx', 'house_tx', 'price', 'rent', only_main=True)}</div></div>
{strip(ym, L, R, A, W, ALL[:4])}{strip(ym, L, R, A, W, ALL[4:])}<div class="pb"></div>{html_table(sg_lines(ym, L, R, W), False, 'sgl sbig')}"""
    else:
        body = f"""<div class="cv{' toca' if TOC == 'a' else ''}"><div class="t1">경상북도 월간 부동산 통계</div><h1>이달의 <em>경북</em> 부동산</h1>
<div class="t2">{ymk(ym)} · {no} · {'Ⅰ 땅 · Ⅱ 집 · Ⅲ 우리 시군 · Ⅳ 알림' if TOC == 'b' else '땅값 · 거래 · 아파트 가격 · 전월세'}</div>
<div class="map">{img('지도_지가.png')}</div><div class="mc">시군별 지가변동률({ymk(ym)}, %) · 빨강 상승 · 파랑 하락 · 자료 한국부동산원</div>
{strip(ym, L, R, A, W, ['land', 'land_tx', 'house_tx', 'rent'])}{'<div class="toc">' + ' '.join(f'<span><i>{n}</i>{t}<b>{{{{P{n}}}}}쪽</b></span>' for n, t in (('Ⅰ', '땅'), ('Ⅱ', '집'), ('Ⅲ', '우리 시군'), ('Ⅳ', '알림'))) + '</div>' if TOC == 'a' else ''}<div class="org"><span>경상북도 건설도시국 토지정보과</span><span>매월 발행</span></div></div>"""
        def blk(*x): return '<div class="blk">' + ''.join(x) + '</div>'
        body += '<div class="pb"></div>' + part('Ⅰ', '땅', '지가 · 토지 거래') + blk('<h3>지가</h3>', ps('지가'), img('그림_1_지가변동률_추이.png'))
        body += html_table(T['land'], True, 'wide', [L['전국']['m'], L['경북']['m']] + [L['sg'][n]['m'] for n, _, _ in SG if n in L['sg']])
        if 'tx' in T: body += blk('<h3>토지 거래</h3>', ps('land_tx', 'pure_tx'), img('그림_3_토지거래량.png')) + html_table(T['tx'])
        if 'split' in T: body += '<div class="pb"></div>' + blk(f'<h3>토지 거래 나눠 보기 <span style="font-size:11pt;font-weight:400;color:#5d6a66">· {ymk(ym)} · 필지 기준</span></h3>', ps('split'), img('그림_7_토지거래_나눠보기.png')) + fold_split(T['split'])
        if OUT or 'age' in T:
            body += '<div class="pb"></div>'
            if imgs.get('그림_8_도밖_매입자_비중.png'): body += blk(f'<h3>도 밖 매입자 비중 <span style="font-size:11pt;font-weight:400;color:#5d6a66">· 경북 토지 거래 · 필지 기준</span></h3>', ps('out'), img('그림_8_도밖_매입자_비중.png'))
            if 'age' in T: body += html_table(T['age'], True, 'sgl')
        body += '<div class="pb"></div>' + part('Ⅱ', '집', '주택 매매 · 아파트 가격 · 전월세')
        if 'house' in T: body += blk('<h3>주택 매매</h3>', ps('house_tx'), img('그림_4_주택매매거래량.png')) + html_table(T['house'])
        if 'idx' in T: body += blk('<h3>아파트 가격</h3>', ps('price'), img('그림_5_아파트가격지수_변동률.png')) + html_table(T['idx'], True, 'big')
        if 'med' in T: body += html_table(T['med'])
        body += blk(f'<div style="height:9mm"></div><h3>아파트 전월세 <span style="font-size:11pt;font-weight:400;color:#5d6a66">· {TXD} 신고분까지</span></h3>', (ps('rent') + img('그림_6_아파트_전월세.png')) if W else '<div class="wait">국토교통부 아파트 전월세 실거래를 받는 중입니다.</div>') + '<div class="pb"></div>' + html_table(T['rent'])
        if 'med' in T: body += html_table(T['busy']) + '<div class="pb"></div>' + html_table(T['high']) + html_table(T['top_sg'])
        body += '<div class="pb"></div>' + part('Ⅲ', '우리 시군', '22개 시군 · 직제순') + '<div class="two mp">' + (f'<div><p class="mt">토지 거래량 전월 대비 ({ymk(ym)}, %)</p>' + img('지도_토지거래.png') + '</div>' if imgs.get('지도_토지거래.png') else '') + (f'<div><p class="mt">아파트 전월세 계약 전월 대비 ({ymk(ym)}, %)</p>' + img('지도_전월세.png') + '</div>' if imgs.get('지도_전월세.png') else '') + '</div><p class="mc2">빨강 증가 · 파랑 감소</p>' + html_table(sg_lines(ym, L, R, W), False, 'sgl')
        body += '<div class="pb"></div>' + part('Ⅳ', '알림')
        body += '<div class="memo">이달의 정책·제도 소식과 도·시군 알림을 담당자가 적는 칸입니다.</div>'
    body += f'<p class="note">{SRC}<br>유의 : {" · ".join(NOTE)}</p>'
    pages = {'Ⅰ': 2, 'Ⅱ': 5, 'Ⅲ': 10, 'Ⅳ': 11}
    for rnd_ in range(2):   # 1번째로 만든 PDF에서 각 부의 쪽을 찾아 표지 목차 쪽 번호를 맞춤
        bd = body
        for k, v in pages.items(): bd = bd.replace('{{P' + k + '}}', str(v))
        _render(bd, path, ym)
        if short or TOC != 'a': break
        try:
            from pypdf import PdfReader
            txt = [pg_.extract_text() or '' for pg_ in PdfReader(path).pages]
            found = {k: next((i + 1 for i, t in enumerate(txt) if key in t), pages[k]) for k, key in TOCKEY.items()}
        except Exception as e: print('목차 쪽 번호 확인 못 함 :', e); break
        if found == pages: break
        pages = found
    if not short: PAGES.update(pages)

def _render(body, path, ym):
    hp = path[:-4] + '.html'; open(hp, 'w', encoding='utf-8').write(f'<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><style>{CSS}</style></head><body>{body}<script>{EQJS}</script></body></html>')
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            b = p.chromium.launch(); pg = b.new_page(); pg.goto('file://' + os.path.abspath(hp))
            pg.pdf(path=path, format='A4', print_background=True, display_header_footer=True, header_template='<span></span>',
                   footer_template=f'<div style="width:100%;font-size:9pt;color:#5d6a66;padding:0 15mm;display:flex;justify-content:space-between;font-family:sans-serif"><span>이달의 경북 부동산 · {ymk(ym)}</span><span class="pageNumber"></span></div>')
            b.close()
        os.remove(hp) if not os.environ.get('KEEP_HTML') else None
    except Exception as e: print('PDF는 못 만들었어요 (HTML로 남김) :', e)

# ───────── 검증표 (엑셀) : 보고서 숫자를 원자료와 엑셀 수식으로 다시 계산해 맞는지 보여 줌 ─────────
#   · 부동산원 숫자는 원자료 값을 그대로 적고, 증감률·누계는 엑셀 수식으로 다시 계산
#   · 실거래는 원자료 줄을 통째로 넣고 COUNTIFS·MEDIAN 수식으로 다시 셈 → 보고서 값과 나란히 '일치/확인'
def verify(ym, L, R, A, W, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.utils import get_column_letter as CL
    wb = Workbook(); B = Font(bold=True); HF = PatternFill('solid', fgColor='E3EEEA'); GF = PatternFill('solid', fgColor='EAF5EA'); RF = PatternFill('solid', fgColor='FBE3E3')
    pm, ya = prev(ym), prev(ym, 12)
    def sheet(name, title, src, head):
        ws = wb.create_sheet(name); ws['A1'] = title; ws['A1'].font = Font(bold=True, size=13)
        ws['A2'] = src; ws['A2'].font = Font(color='555555'); ws.append([]); ws.append(head)
        for c in ws[4]: c.font = B; c.fill = HF; c.alignment = Alignment(horizontal='center', wrap_text=True)
        ws.freeze_panes = 'B5'; ws.column_dimensions['A'].width = 12
        for i in range(2, len(head) + 1): ws.column_dimensions[CL(i)].width = 12
        return ws
    def ok(ws, col):   # 일치 칸 색
        rng = f'{col}5:{col}{ws.max_row}'
        ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=['"일치"'], fill=GF))
        ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=['"확인"'], fill=RF))
    def same(a, b, d): return f'=IF(OR({b}="",{b}="-"),"-",IF(ABS(ROUND({a},{d})-ROUND({b},{d}))<=10^-{d}*0.5+1E-9,"일치","확인"))'
    def r3(v, d): return rnd(v, d)

    # 0. 읽는 법
    ws = wb.active; ws.title = '읽는 법'; ws.column_dimensions['A'].width = 110
    for t in [f'「이달의 경북 부동산」 {ymk(ym)} 검증표', '',
              '이 파일은 보고서의 숫자가 원자료와 같은지 누구나 확인할 수 있게 만든 것입니다.',
              '· 원자료 값은 받은 그대로 적었고, 증감률·누계·건수·중위값은 엑셀 수식으로 다시 계산합니다 (칸을 눌러 수식 확인 가능).',
              '· 「보고서」 열은 PDF에 실린 값이고, 마지막 열이 「일치」(초록) 또는 「확인」(빨강)입니다.', '',
              '■ 부동산원 사이트와 비교하는 법',
              '  한국부동산원 부동산통계정보시스템 R-ONE (www.reb.or.kr/r-one) → 통계표 검색에 아래 통계표 이름을 넣고 → 지역 경북·시군, 기간 선택 → 값 비교',
              '  · 지가변동률 : 전국지가변동률조사 「지역별 지가변동률」(월)',
              f"  · 토지 거래 : 「{(R.get('_names') or {}).get('land_tx', '(월) 행정구역별 토지거래현황')}」 · 순수토지 : 「(월) 행정구역별 순수토지거래현황」",
              '  · 주택 매매 거래 : 「(월) 행정구역별 주택매매거래현황」 (항목 동(호)수)',
              '  · 아파트 가격지수 : 「(월) 매매가격지수_아파트」 「(월) 전세가격지수_아파트」',
              '  · 토지 거래 나눠 보기 : 「(월) 매입자거주지별 토지거래현황」 「(월) 지목별 토지거래현황」 「(월) 매입자연령대별 토지매매거래현황」 (지역은 표의 묶음 칸)', '',
              '■ 국토교통부 실거래와 비교하는 법',
              '  국토교통부 실거래가 공개시스템 (rt.molit.go.kr) → 조건별 자료제공 → 아파트(매매) 또는 아파트(전월세) → 경상북도, 계약일 기간 선택 → 엑셀 내려받기',
              '  · 「매매_원자료」 「전월세_원자료」 시트와 줄 단위로 비교할 수 있습니다.',
              f'  · 실거래는 신고 기한(계약 후 30일) 때문에 내려받는 날에 따라 건수가 조금 다를 수 있습니다 (보고서 기준 {TXD} 신고분).',
              '  · 매매는 해제된 거래를 뺐습니다. 3.3㎡당 가격 = 금액 ÷ 전용면적 × 3.3058', '',
              '■ 계산식', '  · 전월 대비 증감률 = (이번 달 − 전월) ÷ 전월 × 100', '  · 지가 누계 = (1+1월/100) × (1+2월/100) × … × (1+이번 달/100) − 1  (× 100)',
              '  · 가격지수 변동률 = (이번 달 지수 − 비교 시점 지수) ÷ 비교 시점 지수 × 100 · 누계는 지난해 12월 지수와 비교']:
        ws.append([t])
    ws['A1'].font = Font(bold=True, size=14)

    # 1. 지가
    if L:
        ms = L['ms']; i = len(ms) - 1; yr = [j for j, m in enumerate(ms) if m[:4] == ym[:4]]
        head = ['지역', f'전월({pm[2:4]}.{pm[4:]})'] + [f'{ms[j][:4]}.{ms[j][4:]}' for j in yr] + ['누계(엑셀 계산)', '보고서 당월', '보고서 전월', '보고서 누계', '당월', '전월', '누계']
        ws = sheet('1 지가', '지가변동률 (%)', '자료 : 한국부동산원 전국지가변동률조사 · 원자료 월 변동률을 그대로 적음', head)
        n = len(yr); c0 = 3; cl = c0 + n - 1; cc = cl + 1
        for nm, v in [('전국', L['전국']), ('경북', L['경북'])] + [(k, L['sg'][k]) for k, _, _ in SG if k in L['sg']]:
            r = ws.max_row + 1; s = v['s']; off = len(s) - len(ms)
            ws.append([nm, v['p']] + [s[j + off] for j in yr])
            a, b = CL(c0), CL(cl)
            ws.cell(r, cc, f'=ROUND((EXP(SUMPRODUCT(LN(1+{a}{r}:{b}{r}/100)))-1)*100,3)')
            ws.cell(r, cc + 1, r3(v['m'], 3)); ws.cell(r, cc + 2, r3(v['p'], 3)); ws.cell(r, cc + 3, r3(v['c'], 3))
            ws.cell(r, cc + 4, same(f'{b}{r}', f'{CL(cc + 1)}{r}', 3)); ws.cell(r, cc + 5, same(f'B{r}', f'{CL(cc + 2)}{r}', 3)); ws.cell(r, cc + 6, same(f'{CL(cc)}{r}', f'{CL(cc + 3)}{r}', 3))
            if nm in ('전국', '경북'):
                for c in ws[r]: c.font = B
        for c in range(cc + 4, cc + 7): ok(ws, CL(c))

    # 2. 거래량 (부동산원)
    for key, nm_s, unit in (('land_tx', '2 토지거래', '필지'), ('pure_tx', '3 순수토지', '필지'), ('house_tx', '4 주택매매', '호')):
        if key not in R: continue
        f = json.load(open(D('brief', f'{key}.json'), encoding='utf-8'))
        ws = sheet(nm_s, f"{f['name']} ({unit})", f"자료 : 한국부동산원 R-ONE 통계표 {f['id']} 「{f['name']}」 · 원자료 그대로",
                   ['지역', f'이번 달({ym[:4]}.{ym[4:]})', f'전월({pm[:4]}.{pm[4:]})', f'전년 동월({ya[:4]}.{ya[4:]})', '전월비 %(엑셀)', '전년비 %(엑셀)', '보고서 이번 달', '보고서 전월비', '보고서 전년비', '건수', '전월비', '전년비'])
        X = R[key]
        for nm, v in [('전국', X['전국']), ('경북', X['경북'])] + [(k, X['sg'][k]) for k, _, _ in SG if k in X['sg']]:
            if not v: continue
            r = ws.max_row + 1
            ws.append([nm, v['v'], v['p'], v['yago'], f'=IF(C{r}=0,"-",ROUND((B{r}-C{r})/C{r}*100,1))', f'=IF(D{r}=0,"-",ROUND((B{r}-D{r})/D{r}*100,1))', v['v'], r3(v['m'], 1), r3(v['y'], 1),
                       same(f'B{r}', f'G{r}', 0), same(f'E{r}', f'H{r}', 1), same(f'F{r}', f'I{r}', 1)])
            if nm in ('전국', '경북'):
                for c in ws[r]: c.font = B
        for c in 'JKL': ok(ws, c)

    # 3. 가격지수
    for key, nm_s in (('apt_idx', '5 매매가격지수'), ('apt_jidx', '6 전세가격지수')):
        if key not in R: continue
        f = json.load(open(D('brief', f'{key}.json'), encoding='utf-8')); V = {}
        for x in f['rows']:
            if x['i'] != '지수' or x['v'] in (None, ''): continue
            nm = x['r'].split('>')[-1] if x['r'].count('>') == 1 else x['r'] if '>' not in x['r'] else None
            if nm: V.setdefault(nm, {})[x['m']] = float(x['v'])
        d0 = prev(ym, int(ym[4:]))
        ws = sheet(nm_s, f"{f['name']} (지수)", f"자료 : 한국부동산원 R-ONE 통계표 {f['id']} 「{f['name']}」 · 지수 원자료 그대로, 변동률은 엑셀 계산",
                   ['지역', f'이번 달 지수', '전월 지수', '전년 동월 지수', f'지난해 12월 지수', '전월비 %(엑셀)', '누계 %(엑셀)', '전년비 %(엑셀)', '보고서 전월비', '보고서 누계', '보고서 전년비', '전월비', '누계', '전년비'])
        X = R[key]
        for nm, v in [('전국', X['전국']), ('경북', X['경북'])] + [(k, X['sg'][k]) for k, _, _ in SG if k in X['sg']]:
            if not v or nm not in V: continue
            r = ws.max_row + 1; w = V[nm]
            ws.append([nm, w.get(ym), w.get(pm), w.get(ya), w.get(d0), f'=ROUND((B{r}-C{r})/C{r}*100,2)', f'=ROUND((B{r}-E{r})/E{r}*100,2)', f'=ROUND((B{r}-D{r})/D{r}*100,2)',
                       r3(v['m'], 2), r3(v['c'], 2), r3(v['y'], 2), same(f'F{r}', f'I{r}', 2), same(f'G{r}', f'J{r}', 2), same(f'H{r}', f'K{r}', 2)])
            if nm in ('전국', '경북'):
                for c in ws[r]: c.font = B
        for c in 'LMN': ok(ws, c)

    # 4. 아파트 매매 실거래 : 원자료 줄 + 집계 수식
    if A:
        ws = sheet('7 매매_원자료', '아파트 매매 실거래 원자료 (해제 거래 제외)', f'자료 : 국토교통부 아파트 매매 실거래 공개 자료 · {ymk(ym)}·전월·전년 동월 계약분 · {TXD} 신고분까지',
                   ['시군', '읍면동', '단지', '계약일', '계약월', '전용㎡', '층', '금액(만원)', '3.3㎡당(만원)'])
        for nm, _, codes in SG:
            for c in codes:
                for fn in sorted(glob.glob(D('apt', c, '*.json'))):
                    for x in json.load(open(fn, encoding='utf-8')).get('rows', []):
                        if x.get('c') or not x.get('p') or x['d'][:6] not in (ym, pm, ya): continue
                        r = ws.max_row + 1; a_ = float(x.get('a') or 0)
                        ws.append([nm, x.get('umd', ''), x.get('n', ''), x['d'], x['d'][:6], a_, x.get('f', ''), x['p'], f'=IF(F{r}>0,H{r}/F{r}*3.3058,"")'])
        N = ws.max_row; ws.column_dimensions['C'].width = 26; ws.auto_filter.ref = f'A4:I{N}'
        ws2 = sheet('8 매매_집계', '아파트 매매 실거래 집계 (엑셀 수식으로 다시 셈)', '「7 매매_원자료」 시트를 COUNTIFS·MEDIAN 으로 계산 · 3.3㎡당 중위값은 5건 이상일 때만',
                    ['시군', '이번 달 건수', '전월 건수', '전년 동월 건수', '3.3㎡당 중위(만원)', '보고서 이번 달 건수', '보고서 3.3㎡당 중위', '건수', '중위'])
        rng = lambda col: f"'7 매매_원자료'!${col}$5:${col}${N}"
        for nm, s in [('경북', A['all'])] + [(k, A['sg'][k]) for k, _, _ in SG]:
            r = ws2.max_row + 1; cond = '' if nm == '경북' else f'{rng("A")},A{r},'
            ws2.append([nm, f'=COUNTIFS({cond}{rng("E")},"{ym}")', f'=COUNTIFS({cond}{rng("E")},"{pm}")', f'=COUNTIFS({cond}{rng("E")},"{ya}")', None,
                        s['now']['n'], None if s['now']['med'] is None else rnd(s['now']['med'], 0), same(f'B{r}', f'F{r}', 0), same(f'E{r}', f'G{r}', 0)])
            m = f'({rng("E")}="{ym}")' + ('' if nm == '경북' else f'*({rng("A")}=A{r})')
            ws2[f'E{r}'] = ArrayFormula(f'E{r}', f'=IF(B{r}>=5,ROUND(MEDIAN(IF({m},{rng("I")})),0),"-")')
            if s['now']['med'] is None: ws2[f'G{r}'] = '-'
            if nm == '경북':
                for c in ws2[r]: c.font = B
        for c in 'HI': ok(ws2, c)

    # 5. 아파트 전월세 실거래
    if W:
        ws = sheet('9 전월세_원자료', '아파트 전월세 실거래 원자료', f'자료 : 국토교통부 아파트 전월세 실거래 공개 자료 · {ymk(ym)}·전월 계약분 · 월세 0 = 전세 · {TXD} 신고분까지',
                   ['시군', '단지', '계약일', '계약월', '전용㎡', '층', '보증금(만원)', '월세(만원)', '구분', '종전 보증금', '종전 월세', '3.3㎡당 보증금(만원)'])
        for nm, _, codes in SG:
            for c in codes:
                for fn in sorted(glob.glob(os.path.join(RENT_DIR, c, '*.json'))):
                    for k, v in json.load(open(fn, encoding='utf-8')).get('cx', {}).items():
                        for x in v:
                            if x[0][:6] not in (ym, pm): continue
                            r = ws.max_row + 1
                            ws.append([nm, k.split('|', 1)[-1], x[0], x[0][:6], float(x[1]), x[2], x[3], x[4], {1: '신규', 2: '갱신'}.get(x[5], '') if len(x) > 5 else '',
                                       x[6] if len(x) > 6 else None, x[7] if len(x) > 7 else None, f'=IF(AND(H{r}=0,E{r}>0),G{r}/E{r}*3.3058,"")'])
        N = ws.max_row; ws.column_dimensions['B'].width = 26; ws.auto_filter.ref = f'A4:L{N}'
        ws2 = sheet('10 전월세_집계', '아파트 전월세 집계 (엑셀 수식으로 다시 셈)', '「9 전월세_원자료」 시트를 COUNTIFS·MEDIAN 으로 계산 · 전세 = 월세 0 · 3.3㎡당 전세 중위는 전세 5건 이상일 때만',
                    ['시군', '계약', '전세', '월세', '전세 비중 %', '전월 계약', '전월비 %', '3.3㎡당 전세(만원)', '보고서 계약', '보고서 전세', '보고서 월세', '보고서 전월비', '보고서 3.3㎡당', '계약', '전세', '월세', '전월비', '3.3㎡당'])
        rng = lambda col: f"'9 전월세_원자료'!${col}$5:${col}${N}"
        for nm, s in [('경북', W['all'])] + [(k, W['sg'][k]) for k, _, _ in SG if k in W['sg']]:
            r = ws2.max_row + 1; cond = '' if nm == '경북' else f'{rng("A")},A{r},'
            nw, pv = s['now'], s['prev']
            ws2.append([nm, f'=COUNTIFS({cond}{rng("D")},"{ym}")', f'=COUNTIFS({cond}{rng("D")},"{ym}",{rng("H")},0)', f'=B{r}-C{r}', f'=IF(B{r}=0,"-",ROUND(C{r}/B{r}*100,1))',
                        f'=COUNTIFS({cond}{rng("D")},"{pm}")', f'=IF(F{r}=0,"-",ROUND((B{r}-F{r})/F{r}*100,1))', None,
                        nw['n'], nw['j'], nw['w'], r3(pct(nw['n'], pv['n']), 1) if pv['n'] else '-', rnd(nw['jp'], 0) if nw['jp'] is not None else '-',
                        same(f'B{r}', f'I{r}', 0), same(f'C{r}', f'J{r}', 0), same(f'D{r}', f'K{r}', 0), same(f'G{r}', f'L{r}', 1), same(f'H{r}', f'M{r}', 0)])
            m = f'({rng("D")}="{ym}")*({rng("H")}=0)' + ('' if nm == '경북' else f'*({rng("A")}=A{r})')
            ws2[f'H{r}'] = ArrayFormula(f'H{r}', f'=IF(C{r}>=5,ROUND(MEDIAN(IF({m},{rng("L")})),0),"-")')
            if nm == '경북':
                for c in ws2[r]: c.font = B
        for c in 'NOPQR': ok(ws2, c)

    # 6. 토지 거래 나눠 보기 (매입자 거주지 · 지목 · 매입자 연령대)
    if SPD:
        ws = sheet('11 나눠보기_원자료', '토지 거래 나눠 보기 원자료 (필지수)', f'자료 : 한국부동산원 R-ONE · {ymk(ym)} · 받은 값 그대로',
                   ['표', '통계표', '지역', '나눔', '필지수'])
        for key, lab, tot, cats in SPL:
            if key not in SPD: continue
            nm_ = (R.get('_names') or {}).get(key) or {'buyer_home': '(월) 매입자거주지별 토지거래현황', 'land_jimok': '(월) 지목별 토지거래현황', 'buyer_age': '(월) 매입자연령대별 토지매매거래현황'}[key]
            for rg in ['전국', '경북'] + [n for n, _, _ in SG]:
                v = SPD[key]['v'].get(rg) or {}
                for c in [tot] + [c for c, _ in cats]: ws.append([lab, nm_, rg, c, v.get(c)])
        N = ws.max_row; ws.column_dimensions['B'].width = 34; ws.column_dimensions['D'].width = 16; ws.auto_filter.ref = f'A4:E{N}'
        rg_ = lambda col: f"'11 나눠보기_원자료'!${col}$5:${col}${N}"
        def sf(lab, rg, *cs): return '+'.join(f'SUMIFS({rg_("E")},{rg_("A")},"{lab}",{rg_("C")},{rg},{rg_("D")},"{c}")' for c in cs)
        cols = [('매입자 거주지', '관할시군구내'), ('매입자 거주지', '관할시도내'), ('매입자 거주지', '관할시도외_서울'), ('매입자 거주지', '관할시도외_기타'),
                ('지목', '대지'), ('지목', '전', '답'), ('지목', '임야')]
        hd = ['같은 시군', '도내 다른 시군', '서울', '그 밖의 시도', '대지', '전·답', '임야']
        ws2 = sheet('12 나눠보기_집계', '토지 거래 나눠 보기 비중 (엑셀 수식으로 다시 셈)', '「11 나눠보기_원자료」를 SUMIFS 로 더해 비중(%) 계산 · 나눔 합 = 합계 인지도 확인',
                    ['구분', '토지 거래(필지)', '거주지 나눔 합'] + hd + ['보고서 필지'] + ['보고서 ' + h for h in hd] + ['필지', '나눔 합'] + hd)
        T = tables(ym, L, R, A, W).get('split')
        for row in (T[2] if T else []):
            rg = row[0]; r = ws2.max_row + 1; a = f'A{r}'
            f = [rg, f'={sf("매입자 거주지", a, "합계")}', f'={sf("매입자 거주지", a, "관할시군구내", "관할시도내", "관할시도외_서울", "관할시도외_기타")}']
            for c in cols:
                den = f'B{r}' if c[0] == '매입자 거주지' else f'({sf("지목", a, "지목별합계")})'
                f.append(f'=IF({den}=0,"-",ROUND(({sf(c[0], a, *c[1:])})/{den}*100,1))')
            rep = [float(row[1].replace(',', '')) if row[1] != '-' else '-'] + [float(x) if x != '-' else '-' for x in row[2:]]
            ws2.append(f + rep)
            k0 = 3 + len(hd)   # 보고서 첫 칸 (0부터)
            chk = [same(f'B{r}', f'{CL(k0 + 1)}{r}', 0), f'=IF(B{r}=C{r},"일치","확인")'] + [same(f'{CL(4 + j)}{r}', f'{CL(k0 + 2 + j)}{r}', 1) for j in range(len(hd))]
            for j, v in enumerate(chk): ws2.cell(row=r, column=k0 + len(hd) + 2 + j, value=v)
            if rg in ('경북', '전국'):
                for c in ws2[r]: c.font = B
        for j in range(len(hd) + 2): ok(ws2, CL(3 + len(hd) + len(hd) + 2 + j))
        TA = tables(ym, L, R, A, W).get('age')
        if TA:   # 매입자 연령대 비중 (토지 매매)
            ac = SPD['buyer_age']['cats']; ha = [l for _, l in ac]
            ws3 = sheet('13 연령대_집계', '토지 매매 매입자 연령대 비중 (엑셀 수식으로 다시 셈)', '「11 나눠보기_원자료」의 매입자 연령대 줄을 SUMIFS 로 더해 비중(%) 계산',
                        ['구분', '토지 매매(필지)'] + ha + ['보고서 필지'] + ['보고서 ' + h for h in ha] + ['필지'] + ha)
            for row in TA[2]:
                r = ws3.max_row + 1; a_ = f'A{r}'
                f = [row[0], f'={sf("매입자 연령대", a_, "합계")}'] + [f'=IF(B{r}=0,"-",ROUND(({sf("매입자 연령대", a_, c)})/B{r}*100,1))' for c, _ in ac]
                rep_ = [float(row[1].replace(',', '')) if row[1] != '-' else '-'] + [float(x) if x != '-' else '-' for x in row[2:]]
                ws3.append(f + rep_)
                k0 = 2 + len(ha)
                chk = [same(f'B{r}', f'{CL(k0 + 1)}{r}', 0)] + [same(f'{CL(3 + j)}{r}', f'{CL(k0 + 2 + j)}{r}', 1) for j in range(len(ha))]
                for j, v in enumerate(chk): ws3.cell(row=r, column=k0 + len(ha) + 2 + j, value=v)
                if row[0] in ('경북', '전국'):
                    for c in ws3[r]: c.font = B
            for j in range(len(ha) + 1): ok(ws3, CL(k0 + len(ha) + 2 + j))
    wb.save(path)

# ───────── Ⅳ 알림 한글 양식 : 매달 알림_{ym}.hwpx 를 같이 만들어 담당자가 한글에서 고친 뒤 PDF 알림 쪽(지금 11쪽)과 바꿔 끼움 ─────────
def fest_lines(ym):
    """다음 달 경북 축제 : 발행일(다음 달 22일)부터 그다음 달 말일까지 걸치는 축제 (data/tour/fest.json · scripts/fest_fetch.py)"""
    y, m = int(ym[:4]), int(ym[4:]) + 1
    if m > 12: y, m = y + 1, 1
    st = min(datetime.date(y, m, 22), datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).date())
    y2, m2 = (y, m + 1) if m < 12 else (y + 1, 1)
    en = (datetime.date(y2, m2, 28) + datetime.timedelta(days=4)).replace(day=1) - datetime.timedelta(days=1)   # 그다음 달 말일
    rng = f"{st.month}. {st.day}. ~ {en.month}. {en.day}."
    f = D('tour', 'fest.json')
    if not os.path.exists(f): return rng, ['(축제 자료가 아직 없어요)']
    a, b = st.strftime('%Y%m%d'), en.strftime('%Y%m%d')
    order = {n: i for i, (n, _, _) in enumerate(SG)}
    rows = [r for r in json.load(open(f, encoding='utf-8')).get('rows', []) if r[9].startswith(('경상북도', '경북')) and r[4] <= b and r[5] >= a]
    def sg(r): return next((n for n in order if r[10].startswith(n[:2])), r[10])
    rows.sort(key=lambda r: (order.get(sg(r), 99), r[4]))
    def d(v): return f"{int(v[4:6])}. {int(v[6:8])}."
    out = [f"({sg(r)}) {r[1]} · {d(r[4])}{'' if r[4] == r[5] else ' ~ ' + d(r[5])}" for r in rows]
    return rng, out or ['(이 기간에 등록된 경북 축제가 없어요)']

def alarm_hwpx(ym, path):
    import zipfile
    from xml.sax.saxutils import escape
    tpl = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'brief_alarm_tpl.hwpx')
    if not os.path.exists(tpl): return
    z = zipfile.ZipFile(tpl)
    with zipfile.ZipFile(path, 'w') as o:
        for i in z.infolist():
            data = z.read(i.filename)
            if i.filename == 'Contents/section0.xml':
                x = data.decode('utf-8')
                rng, lines = fest_lines(ym)
                m = re.search(r'<hp:p [^>]*>(?:(?!<hp:p ).)*?\{\{FESTLINE\}\}.*?</hp:p>', x, re.S)
                if m: x = x[:m.start()] + ''.join(m.group(0).replace('{{FESTLINE}}', escape(l)) for l in lines) + x[m.end():]
                x = x.replace('10쪽(알림)', f"{PAGES.get('Ⅳ', 11)}쪽(알림)")
                for k, v in (('{{YM}}', ymk(ym)), ('{{SRC}}', SRC), ('{{NOTE}}', ' · '.join(NOTE)), ('{{FESTRANGE}}', rng)): x = x.replace(k, escape(v))
                data = x.encode('utf-8')
            o.writestr(i, data, compress_type=zipfile.ZIP_STORED if i.filename == 'mimetype' else zipfile.ZIP_DEFLATED)

# ───────── 통계 화면 (html 한 파일) : 보고서와 같은 숫자 꾸러미(L·A·R·W)를 그대로 넣음 ─────────
def dash(ym, L, A, R, W, path):
    tp, mp = os.path.join(os.path.dirname(__file__), 'brief_dash.html'), D('brief', 'sgg_map.json')
    if not (os.path.exists(tp) and os.path.exists(mp) and L and R): return
    r_ = lambda v, d=1: None if v is None else rnd(v, d)
    def rs(k):
        x = R.get(k) or {}
        o = {w: {'v': x[w]['v'], 'm': r_(x[w]['m']), 'y': r_(x[w].get('y')), 's': x[w]['s']} for w in ('경북', '전국') if w in x}
        o['sg'] = {n: {'v': v['v'], 'm': r_(v['m']), 'y': r_(v.get('y')), 's': v['s']} for n, v in (x.get('sg') or {}).items()}
        return o
    X = {'ym': ym, 'yms': R['yms'], 'sg': [n for n, _, _ in SG],
         'land': {'ms': L['ms'], **{w: {'m': L[w]['m'], 'c': r_(L[w]['c'], 3), 's': L[w]['s']} for w in ('경북', '전국')},
                  'sg': {n: {'m': v['m'], 'c': r_(v['c'], 3), 's': v['s']} for n, v in L['sg'].items()}},
         'tx': rs('land_tx'), 'pure': rs('pure_tx'), 'house': rs('house_tx'),
         'idx': {w: {'v': r_(R['apt_idx'][w]['v'], 2), 'm': r_(R['apt_idx'][w]['m'], 2), 'c': r_(R['apt_idx'][w]['c'], 2)} for w in ('경북', '전국') if w in (R.get('apt_idx') or {})}}
    if A: X['apt'] = {'yms': A['yms'], 'n': A['all']['series'], 'med': [r_(v, 0) for v in A['all']['medser']], 'now': A['all']['now'], 'prev': A['all']['prev'],
                      'sg': {n: {'n': v['now']['n'], 'p': v['prev']['n'], 'med': r_(v['now']['med'], 0), 's': v['series']} for n, v in A['sg'].items()},
                      'high': [[h[0], h[1], h[2], round(h[3]), h[4], h[5]] for h in A['high'][:5]]}
    if W: X['rent'] = {'yms': W['yms'], 's': [{k: r_(v, 1) for k, v in x.items() if k in ('n', 'j', 'w', 'jr')} for x in W['all']['series']],
                       'now': {k: r_(v, 1) for k, v in W['all']['now'].items()}, 'prev': {k: r_(v, 1) for k, v in W['all']['prev'].items()},
                       'sg': {n: {'n': v['now']['n'], 'p': v['prev']['n'], 'jr': r_(v['now']['jr']), 's': [{k: r_(q, 1) for k, q in x.items() if k in ('j', 'w', 'jr')} for x in v.get('series', [])]} for n, v in W['sg'].items()}}
    h = open(tp, encoding='utf-8').read().replace('%DATA%', json.dumps(X, ensure_ascii=False, separators=(',', ':'))).replace('%MAP%', open(mp, encoding='utf-8').read())
    open(path, 'w', encoding='utf-8').write(h)

def main():
    gb = json.load(open(D('reb', 'land', '경북.json'), encoding='utf-8'))
    ym = sys.argv[1] if len(sys.argv) > 1 else gb['months'][-1]
    global TXD; TXD = txd(ym)
    NOTE.append(f'실거래(아파트 매매·전월세)는 {TXD}까지 신고된 자료 (신고 기한 30일, 늦게 신고된 건은 다음 호의 전월 수치에 반영)')
    L, A, R, W = land(ym), apt(ym), rone(ym), rent(ym)
    SPD.clear(); SPD.update(split(ym)); OUT.clear(); OUT.update(out_series() or {})
    od = D('brief', 'out', ym); os.makedirs(od, exist_ok=True)
    for f in glob.glob(os.path.join(od, '*')): os.remove(f)
    imgs = charts(ym, L, R, od); rent_chart(W, od, imgs); split_chart(SPD, od, imgs); out_chart(OUT, ym, od, imgs)
    if L: imgs['지도_지가.png'] = sg_map({n: L['sg'][n]['m'] for n in L['sg']}, od, '지도_지가.png')
    if W: imgs['지도_전월세.png'] = sg_map({n: pct(v['now']['n'], v['prev']['n']) for n, v in W['sg'].items()}, od, '지도_전월세.png', '%', 1, small=True)
    if 'land_tx' in R: imgs['지도_토지거래.png'] = sg_map({n: v['m'] for n, v in R['land_tx']['sg'].items()}, od, '지도_토지거래.png', '%', 1, small=True)
    for short, tag in ((False, '자세히'), (True, '요약')):
        open(os.path.join(od, f'본문_{tag}_{ym}.txt'), 'w', encoding='utf-8').write(text(ym, L, R, A, W, short))
        pdf(ym, L, R, A, W, imgs, os.path.join(od, f'이달의경북부동산_{tag}_{ym}.pdf'), short)
    T = tables(ym, L, R, A, W)
    excel(os.path.join(od, f'표_{ym}.xlsx'), [summary_table(ym, L, R, W)] + list(T.values()))
    try: dash(ym, L, A, R, W, os.path.join(od, f'통계_{ym}.html'))
    except Exception as e: print('통계 화면 못 만듦 :', e)
    try: alarm_hwpx(ym, os.path.join(od, f'알림_{ym}.hwpx'))
    except Exception as e: print('알림 한글 파일은 못 만들었어요 :', e)
    try: verify(ym, L, R, A, W, os.path.join(od, f'검증_{ym}.xlsx'))
    except Exception as e: print('검증표는 못 만들었어요 :', e)
    print('만들었어요 :', od, sorted(os.listdir(od)))

if __name__ == '__main__': main()
