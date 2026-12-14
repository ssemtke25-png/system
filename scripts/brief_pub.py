# 「이달의 경북 부동산」을 사이트에 비밀번호로 잠가 올림
#   python scripts/brief_pub.py [YYYYMM]     (BRIEF_PW 환경변수 = GitHub Secrets)
#   · data/brief/out/{ym}/ 의 PDF(자세히·요약)·검증 엑셀·표 엑셀·알림 한글·통계 화면을 AES-256-GCM 으로 잠가 data/brief/pub/{ym}/1.bin … 로 저장
#   · 열쇠 = PBKDF2-SHA256(비밀번호, 달마다 다른 소금, 25만 번) → 비밀번호는 어디에도 안 적힘, 사이트(sig.js)가 브라우저 안에서 풂
#   · data/brief/pub/index.json : 달 목록 · 파일 이름 · 크기 · 비밀번호 확인용 조각 (내용은 비밀번호 없이는 못 엶)
import base64, datetime, glob, json, os, sys
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
OUT, PUB = os.path.join(ROOT, 'data', 'brief', 'out'), os.path.join(ROOT, 'data', 'brief', 'pub')
IT = 250000
KINDS = [('이달의경북부동산_자세히_', '자세히 PDF'), ('이달의경북부동산_요약_', '요약 PDF'), ('검증_', '검증 엑셀'), ('표_', '표 엑셀'), ('알림_', '알림 한글'), ('통계_', '통계 화면')]
CHK = b'naeddang-brief-ok'

def b64(b): return base64.b64encode(b).decode()
def key(pw, salt): return PBKDF2HMAC(hashes.SHA256(), 32, salt, IT).derive(pw.encode('utf-8'))
def seal(k, data): n = os.urandom(12); return n + AESGCM(k).encrypt(n, data, None)

def main():
    pw = os.environ.get('BRIEF_PW', '').strip()
    if not pw: print('BRIEF_PW 가 없어 사이트에 올리지 않아요'); return
    yms = sorted(d for d in os.listdir(OUT) if d.isdigit()) if os.path.isdir(OUT) else []
    ym = sys.argv[1] if len(sys.argv) > 1 and sys.argv[1] else (yms[-1] if yms else '')
    src = os.path.join(OUT, ym)
    if not ym or not os.path.isdir(src): print('만든 보고서가 없어요 :', ym); return
    salt = os.urandom(16); k = key(pw, salt)
    od = os.path.join(PUB, ym); os.makedirs(od, exist_ok=True)
    for f in glob.glob(os.path.join(od, '*.bin')): os.remove(f)
    files = []
    for pre, lab in KINDS:
        for fp in sorted(glob.glob(os.path.join(src, pre + '*'))):
            if fp.endswith('.html') and pre != '통계_': continue   # 보고서 html(확인용)은 빼고, 통계 화면만
            i = len(files) + 1; data = open(fp, 'rb').read()
            open(os.path.join(od, f'{i}.bin'), 'wb').write(seal(k, data))
            files.append({'f': f'{ym}/{i}.bin', 't': lab, 'n': os.path.basename(fp), 's': len(data)})
    ix_p = os.path.join(PUB, 'index.json')
    ix = json.load(open(ix_p, encoding='utf-8')) if os.path.exists(ix_p) else {'v': 1, 'it': IT, 'months': []}
    kst = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9)))
    m = {'ym': ym, 'made': kst.strftime('%Y-%m-%d'), 'salt': b64(salt), 'chk': b64(seal(k, CHK)), 'files': files}
    ix['months'] = sorted([x for x in ix['months'] if x['ym'] != ym] + [m], key=lambda x: x['ym'], reverse=True)
    json.dump(ix, open(ix_p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'{ym} 사이트에 잠가 올림 :', ', '.join(f"{x['t']}({x['s'] // 1024:,}KB)" for x in files))

if __name__ == '__main__': main()
