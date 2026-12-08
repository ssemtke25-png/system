# 받은 자료를 GitHub에 올리는 마무리 단계 (윈도·리눅스 어디서나 똑같이 돌아가요)
#   python scripts/git_save.py apt | store | market | kapt | parking | childcare | atch
import datetime, os, subprocess, sys

JOBS = {
    'apt':    ('아파트 실거래가 갱신', ['data/apt']),
    'store':  ('생활 시설 갱신',       ['data/life']),
    'market': ('전통시장',             ['data/market.json']),
    'kapt':   ('아파트 단지 정보 갱신', ['data/apt/kapt']),
    'parking': ('공영주차장 갱신',     ['data/life/p', 'data/life/p_index.json']),
    'childcare': ('어린이집 갱신',     ['data/life/k', 'data/life/k_index.json']),
    'atch':   ('아파트 단지 필지 갱신', ['data/apt/atch']),
    'subway': ('지방 도시철도 시간표',  ['data/life/stt']),
}

def git(*a, ok=False):
    r = subprocess.run(['git', *a])
    if r.returncode and not ok: sys.exit(r.returncode)
    return r.returncode

msg, paths = JOBS[sys.argv[1]]
paths = [p for p in paths if os.path.exists(p)]
if not paths: print('올릴 파일이 없어요'); sys.exit(0)
git('config', 'user.name', 'github-actions')
git('config', 'user.email', 'github-actions@users.noreply.github.com')
git('add', '-A', *paths)
if git('diff', '--cached', '--quiet', ok=True) == 0:
    print('바뀐 게 없어요'); sys.exit(0)
kst = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9)))
git('commit', '-q', '-m', f'{msg} {kst:%Y-%m-%d}')
git('pull', '--rebase', '-q')
git('push', '-q')
print('올렸어요')
