# 상가(상권)정보 파일(CSV) → 생활 시설만 골라 작은 파일 하나로 (내 PC에서 한 번 돌림)
#
# 사용법
#   1. 공공데이터포털 '소상공인시장진흥공단_상가(상권)정보' 파일을 내려받아 압축을 풂 (시도별 CSV 여러 개)
#   2. 이 파일을 그 폴더에 두고 :  python make_stores.py
#   3. 생긴 stores_src.json.gz (10MB 안팎)를 GitHub의 data/life 폴더에 올림
import os, sys, csv, glob, gzip, json, re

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

def open_csv(p):
    for enc in ('utf-8-sig', 'cp949'):
        try:
            f = open(p, encoding=enc, newline=''); f.read(4096); f.seek(0); return f
        except UnicodeDecodeError: continue
    raise SystemExit(f'글자 모양을 못 읽었어요: {p}')

folder = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
files = sorted(glob.glob(os.path.join(folder, '**', '*.csv'), recursive=True))
if not files: raise SystemExit('이 폴더에 CSV 파일이 없어요: ' + folder)
rows, seen, total = [], set(), 0
for p in files:
    with open_csv(p) as f:
        rd = csv.DictReader(f)
        col = lambda *names: next((c for c in rd.fieldnames if any(n == c.strip() for n in names)), None)
        cN, cS, cM, cX, cY = col('상호명'), col('상권업종소분류명'), col('상권업종중분류명'), col('경도'), col('위도')
        if not (cN and cS and cX and cY): print('건너뜀(열 이름이 달라요):', os.path.basename(p)); continue
        n0 = len(rows)
        for r in rd:
            total += 1
            name = f"{r.get(cS) or ''} {r.get(cM) or ''}"
            k = next((k for k, rx in KINDS if rx.search(name)), None)
            if not k: continue
            try: x, y = round(float(r[cX]), 6), round(float(r[cY]), 6)
            except (TypeError, ValueError): continue
            if not (124 < x < 132 and 33 < y < 39): continue
            key = (r[cN], x, y)
            if key in seen: continue
            seen.add(key); rows.append([(r[cN] or '').strip(), k, x, y])
        print(os.path.basename(p), '→', len(rows) - n0, '곳')
out = os.path.join(folder, 'stores_src.json.gz')
with gzip.open(out, 'wt', encoding='utf-8') as g: json.dump(rows, g, ensure_ascii=False, separators=(',', ':'))
print(f'전체 {total:,}곳 중 생활 시설 {len(rows):,}곳 → {out} ({os.path.getsize(out)/1e6:.1f}MB)')
