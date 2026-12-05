# 활동 시트들(/mnt/project-files/activities/*.xlsx)을 읽어 프로토타입 index.html 을 다시 만듭니다.
# 사용: python3 -I build.py   (template.html 과 같은 폴더에서)
import openpyxl, json, glob, datetime, os, re
HERE = os.path.dirname(os.path.abspath(__file__))
# 저장소 안에서 돌리면 ./activities, ./characters 를 쓰고, 없으면 공유 폴더를 씀
ACT_DIR = os.path.join(HERE, 'activities') if os.path.isdir(os.path.join(HERE, 'activities')) else '/mnt/project-files/activities'
CHAR_DIR = os.path.join(HERE, 'characters') if os.path.isdir(os.path.join(HERE, 'characters')) else '/mnt/project-files/characters'
KN = {'장인':'jang','농부':'nong','탐험가':'tam','주장':'ju','학생':'hak','예술가':'ye','반장':'ban','현역':'hyun'}
def d(v):
    if isinstance(v, (datetime.date, datetime.datetime)): return v.strftime('%Y-%m-%d')
    s = str(v or '').strip()
    return s[:10] if re.match(r'\d{4}-\d{2}-\d{2}', s) else None
out = []
for f in sorted(glob.glob(os.path.join(ACT_DIR, '*.xlsx'))):
    ws = openpyxl.load_workbook(f, read_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True)); h = [str(x or '') for x in rows[0]]
    col = lambda name: next((i for i, x in enumerate(h) if x.startswith(name)), None)
    C = {k: col(v) for k, v in dict(rg='지역', org='기관명', nm='활동명', cat='분류', cost='비용', when='일정', rec='모집 시기', how='접수 방법',
          url='링크', tel='연락처', lv='강도', won='월 비용', tm='요일·시간대', kw='키워드', rs='모집 시작일', re='모집 마감일', cyc='모집 주기',
          addr='주소', dong='동', ty='맞는 유형').items()}
    g = lambda r, k: r[C[k]] if C[k] is not None and C[k] < len(r) else None
    for r in rows[1:]:
        if not g(r, 'rg') or not g(r, 'nm') or g(r, 'nm') == '미확인': continue
        ty = [KN[x.strip()] for x in re.split(r'[,/ ]+', str(g(r, 'ty') or '')) if x.strip() in KN]
        if not ty: continue
        won = g(r, 'won'); won = won if isinstance(won, (int, float)) else None
        rec = str(g(r, 'rec') or '')
        out.append(dict(rg=str(g(r, 'rg')).strip(), org=g(r, 'org'), nm=g(r, 'nm'), cat=g(r, 'cat'), cost=g(r, 'cost'), when=g(r, 'when'),
            how=g(r, 'how'), url=g(r, 'url'), tel=g(r, 'tel'), lv=g(r, 'lv'), won=won, tm=g(r, 'tm'), kw=g(r, 'kw'),
            rs=d(g(r, 'rs')), re=d(g(r, 're')), cyc=g(r, 'cyc'), nx=(rec[:60] if rec and rec != '미확인' else None),
            addr=g(r, 'addr'), dong=g(r, 'dong'), ty=ty))
json.dump(out, open(os.path.join(HERE, 'activities-tagged.json'), 'w'), ensure_ascii=False)
t = open(os.path.join(HERE, 'template.html')).read()
cfg = os.path.join(HERE, 'config.json')
save_url = json.load(open(cfg)).get('save_url', '') if os.path.exists(cfg) else ''
if save_url: t = t.replace('__SAVE_URL__', save_url)
chars = {}
for k in [x + s for x in KN.values() for s in ('', '_f')]:
    fp = os.path.join(CHAR_DIR, f'{k}.svg')
    if os.path.exists(fp):
        svg = open(fp).read()
        if '<script' not in svg.lower(): chars[k] = svg[svg.find('<svg'):]
t = t.replace('__CHARS__', json.dumps(chars, ensure_ascii=False).replace('</', '<\\/'))
open(os.path.join(HERE, 'index.html'), 'w').write(t.replace('__ACTS__', json.dumps(out, ensure_ascii=False).replace('</', '<\\/')))
print('characters', sorted(chars))
from collections import Counter
print(len(out), 'activities', dict(Counter(a['rg'] for a in out)))
