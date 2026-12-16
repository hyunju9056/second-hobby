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
# 지역마다 시·도와 이름(예: 강남구, 용인시 수지구)을 주소 열에서 알아냄
PV = {'서울특별시':'서울','서울시':'서울','인천광역시':'인천','인천시':'인천','경기도':'경기','전라남도':'전남','부산광역시':'부산','대구광역시':'대구',
      '광주광역시':'광주','대전광역시':'대전','울산광역시':'울산','세종특별자치시':'세종','강원도':'강원','강원특별자치도':'강원','충청북도':'충북',
      '충청남도':'충남','전라북도':'전북','전북특별자치도':'전북','경상북도':'경북','경상남도':'경남','제주특별자치도':'제주'}
SHORT = set(PV.values())
SEOUL_GU = set('종로구 중구 용산구 성동구 광진구 동대문구 중랑구 성북구 강북구 도봉구 노원구 은평구 서대문구 마포구 양천구 강서구 구로구 금천구 영등포구 동작구 관악구 서초구 강남구 송파구 강동구'.split())
from collections import Counter, defaultdict
votes = defaultdict(Counter)
for a in out:
    w = str(a.get('addr') or '').split()
    if not w: continue
    pv = PV.get(w[0], w[0] if w[0] in SHORT else None)
    if not pv: continue
    lab = []
    for x in w[1:3]:
        if re.search(r'(시|군|구)$', x): lab.append(x)
        else: break
        if x.endswith('구') or x.endswith('군'): break
    if lab: votes[a['rg']][(pv, ' '.join(lab))] += 1
regs = []
for rg, n in Counter(a['rg'] for a in out).items():
    if votes[rg]:
        (pv, lab), _ = votes[rg].most_common(1)[0]
    elif rg + '구' in SEOUL_GU or rg in SEOUL_GU:
        pv, lab = '서울', rg if rg.endswith('구') else rg + '구'
    elif rg.split()[0] in SHORT and len(rg.split()) > 1:
        pv, lab = rg.split()[0], ' '.join(rg.split()[1:])
    else:
        pv, lab = '기타', rg
    # '지역' 열이 이미 구·시 이름이면(예: 서해구, 영종구) 그걸 이름으로 씀 (주소는 옛 구 이름일 수 있음)
    w = rg.split()
    if w and w[0] in SHORT: pv, w = w[0], w[1:]
    if w and re.search(r'(구|군|시)$', w[-1]): lab = ' '.join(w)
    regs.append(dict(rg=rg, pv=pv, lab=lab, n=n))
print('regions', [(r['pv'], r['lab']) for r in regs])
t = open(os.path.join(HERE, 'template.html')).read()
t = t.replace('__UPDATED__', datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).strftime('%Y.%m.%d'))
t = t.replace('__REGS__', json.dumps(regs, ensure_ascii=False).replace('</', '<\\/'))
cfg = os.path.join(HERE, 'config.json')
save_url = json.load(open(cfg)).get('save_url', '') if os.path.exists(cfg) else ''
if save_url: t = t.replace('__SAVE_URL__', save_url)
kakao = json.load(open(cfg)).get('kakao_js_key', '') if os.path.exists(cfg) else ''
if kakao and re.fullmatch(r'[0-9a-f]{32}', kakao): t = t.replace('__KAKAO__', kakao)
support = json.load(open(cfg)).get('support_url', '') if os.path.exists(cfg) else ''
# Supabase: 테스트 결과 저장용 공개 키(publishable)만. 비밀 키(sb_secret_, service_role)는 절대 넣지 않음
sb_url = json.load(open(cfg)).get('supabase_url', '') if os.path.exists(cfg) else ''
sb_key = json.load(open(cfg)).get('supabase_publishable_key', '') if os.path.exists(cfg) else ''
if re.fullmatch(r'https://[a-z0-9]{20}\.supabase\.co', sb_url or '') and re.fullmatch(r'sb_publishable_[A-Za-z0-9_-]+', sb_key or ''):
    t = t.replace('__SB_URL__', sb_url).replace('__SB_KEY__', sb_key)
if re.match(r'https://(toss\.me|qr\.kakaopay\.com|link\.kakaopay\.com)/', support or ''): t = t.replace('__SUPPORT__', support)

# 유형별 공유 주소 /t/<유형>/, /t/<유형>-f/ : 카톡 미리보기에 유형 그림이 뜨고, 열면 첫 화면으로 보냄
SITE = 'https://2ndlife-liard.vercel.app/'
import html as _h
for k in KN.values():
    m = re.search(k + r":\{n:'([^']*)',c:'([^']*)',l:'([^']*)'", t)
    if not m: continue
    for suf, img, who in (('', k, '아빠'), ('-f', k + '_f', '엄마')):
        d_ = os.path.join(HERE, 't', k + suf); os.makedirs(d_, exist_ok=True)
        title = _h.escape(f'{m[1]} · 우리 {who}는 무슨 유형?'); desc = _h.escape(m[3] + ' · 3분 테스트로 우리 부모님 유형 알아보기')
        open(os.path.join(d_, 'index.html'), 'w').write(f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<title>{title}</title><meta name="viewport" content="width=device-width, initial-scale=1">
<meta property="og:type" content="website"><meta property="og:site_name" content="인생 2교시">
<meta property="og:title" content="{title}"><meta property="og:description" content="{desc}">
<meta property="og:url" content="{SITE}t/{k}{suf}/"><meta property="og:image" content="{SITE}og/{img}.png">
<meta property="og:image:width" content="1200"><meta property="og:image:height" content="630"><meta name="twitter:card" content="summary_large_image">
<meta http-equiv="refresh" content="0;url=../../?ref=s-{k}{suf}"></head>
<body><p><a href="../../?ref=s-{k}{suf}">테스트 하러 가기</a></p><script>location.replace('../../?ref=s-{k}{suf}')</script></body></html>""")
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
