# 공공데이터포털에서 평생학습 강좌와 1365 봉사 모집을 받아
# 조사된 지역(activities/*.xlsx 의 '지역')에 해당하는 것만 골라
# activities/auto-lifelong.xlsx, activities/auto-volunteer.xlsx 로 저장합니다.
# 사람이 조사한 줄과 겹치는 것은 뺍니다. build.py 가 이 파일들도 함께 읽습니다.
#
# 사용: DATA_GO_KR_KEY=인증키 python3 scripts/collect_public.py
# GitHub Actions(.github/workflows/public-data.yml)에서 매주 금요일 자동 실행됩니다.
import os, re, sys, glob, json, time, datetime, urllib.parse
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
import requests, openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ACT = os.path.join(ROOT, 'activities')
CACHE = os.path.join(ROOT, 'scripts', 'cache-1365-gugun.json')
KST = datetime.timezone(datetime.timedelta(hours=9))
TODAY = datetime.datetime.now(KST).date()
TODAY_S = TODAY.isoformat()

KEY = os.environ.get('DATA_GO_KR_KEY', '').strip()
if '%' in KEY: KEY = urllib.parse.unquote(KEY)  # Encoding 키를 넣어도 동작하게
ONLY = os.environ.get('ONLY', '')  # 'lifelong' 또는 'volunteer' 만 돌릴 때

HEAD = ['지역', '기관명', '기관유형', '활동명', '분류(취미/생활체육/배움/봉사/작은 일)', '대상(연령 등)', '비용', '일정(요일·시간·기간)',
        '모집 시기', '접수 방법', '링크', '연락처', '확인일', '출처', '메모', '강도(상/중/하)', '월 비용(원, 무료=0)',
        '요일·시간대(평일 오전/오후/저녁/주말)', '키워드', '모집 시작일', '모집 마감일', '모집 주기(매달/분기/반기/연 1회/상시)',
        '주소', '동', '맞는 유형(장인/농부/탐험가/주장/학생/예술가/반장/현역, 첫째가 가장 잘 맞음)']

PER_REGION_COURSES = int(os.environ.get('PER_REGION_COURSES', '20'))
PER_REGION_VOLUNTEER = int(os.environ.get('PER_REGION_VOLUNTEER', '8'))

def log(*a): print(*a, flush=True)

# ---------------------------------------------------------------- 지역
PV = {'서울특별시': '서울', '서울시': '서울', '인천광역시': '인천', '인천시': '인천', '경기도': '경기', '전라남도': '전남', '전남도': '전남',
      '부산광역시': '부산', '대구광역시': '대구', '광주광역시': '광주', '대전광역시': '대전', '울산광역시': '울산', '세종특별자치시': '세종',
      '강원도': '강원', '강원특별자치도': '강원', '충청북도': '충북', '충청남도': '충남', '전라북도': '전북', '전북특별자치도': '전북',
      '경상북도': '경북', '경상남도': '경남', '제주특별자치도': '제주'}
SHORT = set(PV.values())
SEOUL_GU = set('종로구 중구 용산구 성동구 광진구 동대문구 중랑구 성북구 강북구 도봉구 노원구 은평구 서대문구 마포구 양천구 강서구 구로구 금천구 영등포구 동작구 관악구 서초구 강남구 송파구 강동구'.split())
SPECIAL = {'수지': ('경기', '용인시 수지구'), '여수': ('전남', '여수시')}
# 1365 시·도 코드 (행정표준기관코드)
SIDO_1365 = {'서울': '6110000', '부산': '6260000', '대구': '6270000', '인천': '6280000', '광주': '6290000', '대전': '6300000',
             '울산': '6310000', '세종': '5690000', '경기': '6410000', '충북': '6430000', '충남': '6440000', '전남': '6460000',
             '경북': '6470000', '경남': '6480000', '제주': '6500000', '강원': '6530000', '전북': '6540000'}

def rg_key(rg):
    """'송파' -> ('서울', ['송파구']), '경기 용인시 기흥구' -> ('경기', ['용인시','기흥구'])"""
    rg = rg.strip()
    if rg in SPECIAL: pv, lab = SPECIAL[rg]; return pv, lab.split()
    w = rg.split()
    if w[0] in SHORT and len(w) > 1: return w[0], w[1:]
    if rg + '구' in SEOUL_GU: return '서울', [rg + '구']
    if rg in SEOUL_GU: return '서울', [rg]
    return None

def norm_addr(s):
    """주소 앞부분을 ('서울', ['송파구', ...]) 꼴로"""
    w = str(s or '').replace(',', ' ').split()
    if not w: return None
    pv = PV.get(w[0], w[0] if w[0] in SHORT else None)
    if not pv:
        # '송파구 올림픽로' 처럼 시·도 없이 시작하면 서울 구만 인정
        return ('서울', w[:2]) if w[0] in SEOUL_GU else None
    return pv, w[1:4]

# 인천 행정구역 개편(2026.7): 옛 이름 주소를 새 구로
INCHEON_OLD = [
    ('서구', r'검단|불로|대곡|원당|당하|오류|왕길|마전|아라|금곡|백석|독정', '검단구', '서해구'),
    ('중구', r'영종|운서|운남|운북|중산|용유|을왕|무의|덕교|남북동|영종대로|공항', '영종구', '제물포구'),
    ('동구', r'', '제물포구', '제물포구'),
]

class Regions:
    def __init__(self, rgs):
        self.keys = {}
        for rg in rgs:
            k = rg_key(rg)
            if k: self.keys[rg] = k
            else: log('  지역 이름을 해석 못함(건너뜀):', rg)
    def find(self, *texts):
        """주소·기관명 등 후보 글에서 조사된 지역(rg)을 찾음"""
        for t in texts:
            a = norm_addr(t)
            if not a: continue
            pv, w = a
            if pv == '인천' and w:
                for old, pat, yes, no in INCHEON_OLD:
                    if w[0] == old:
                        new = yes if (pat and re.search(pat, ' '.join(str(x) for x in texts))) else no
                        w = [new] + w[1:]
                        break
            best, bl = None, 0
            for rg, (kp, kl) in self.keys.items():
                if kp == pv and w[:len(kl)] == kl and len(kl) > bl: best, bl = rg, len(kl)
            if best: return best
        return None

# ---------------------------------------------------------------- 기존 줄 (중복 제거용)
def nkey(s):
    s = re.sub(r'[\(\[\{（【<].*?[\)\]\}）】>]', ' ', str(s or ''))
    return re.sub(r'[^0-9A-Za-z가-힣]', '', s).lower()

def load_human():
    rgs, seen = set(), defaultdict(set)
    for f in sorted(glob.glob(os.path.join(ACT, '*.xlsx'))):
        if os.path.basename(f).startswith('auto-'): continue
        ws = openpyxl.load_workbook(f, read_only=True).worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        for r in rows[1:]:
            if not r or not r[0] or not r[3]: continue
            rg = str(r[0]).strip(); rgs.add(rg)
            seen[rg].add(nkey(r[3]))
    return sorted(rgs), seen

def is_dup(seen_rg, name):
    k = nkey(name)
    if len(k) < 2: return True
    for h in seen_rg:
        if not h: continue
        if k == h or (len(k) >= 4 and k in h) or (len(h) >= 4 and h in k): return True
    return False

# ---------------------------------------------------------------- API 호출
class ApiError(Exception): pass
CALLS = Counter()

def call(url, params, tag):
    p = dict(params); p['serviceKey'] = KEY
    last = None
    for i in range(4):
        try:
            CALLS[tag] += 1
            r = requests.get(url, params=p, timeout=60)
            txt = r.text
            if r.status_code >= 500: raise ApiError(f'HTTP {r.status_code}: {txt[:200]}')
            return parse(txt, r.status_code)
        except (requests.RequestException, ApiError) as e:
            last = e
            if isinstance(e, ApiError) and 'KEY' in str(e).upper(): raise
            time.sleep(3 * (i + 1))
    raise ApiError(str(last))

def parse(txt, status):
    t = txt.strip()
    if t.startswith('{'):
        j = json.loads(t)
        resp = j.get('response', j)
        h = resp.get('header', {}) or {}
        code = str(h.get('resultCode', '00'))
        if code not in ('00', '0', '000', 'INFO-000'):
            raise ApiError(f"결과코드 {code}: {h.get('resultMsg')}")
        b = resp.get('body', {}) or {}
        items = b.get('items') or []
        if isinstance(items, dict): items = items.get('item') or []
        if isinstance(items, dict): items = [items]
        return items, int(b.get('totalCount') or 0)
    t = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', t)
    try:
        root = ET.fromstring(t)
    except ET.ParseError:
        # 글 속 & 같은 문자 때문에 XML이 깨진 경우: 고쳐서 다시, 그래도 안 되면 항목만 골라 읽음
        try:
            root = ET.fromstring(re.sub(r'&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)', '&amp;', t))
        except ET.ParseError:
            if '<item>' not in t and '<response>' not in t:
                raise ApiError(f'HTTP {status}, 알 수 없는 응답: {t[:300]}')
            items = [dict(re.findall(r'<(\w+)>(.*?)</\1>', x, flags=re.S)) for x in re.findall(r'<item>(.*?)</item>', t, flags=re.S)]
            tc = re.search(r'<totalCount>(\d+)</totalCount>', t)
            return items, int(tc.group(1)) if tc else 0
    # 게이트웨이 오류 (키 미등록 등)
    auth = root.findtext('.//returnAuthMsg') or ''
    if auth and auth != 'NORMAL SERVICE.' and root.findtext('.//returnReasonCode') not in (None, '00'):
        raise ApiError(f"{auth} (코드 {root.findtext('.//returnReasonCode')})")
    code = root.findtext('.//resultCode')
    if code and code.strip() not in ('00', '0', '000'):
        raise ApiError(f"결과코드 {code}: {root.findtext('.//resultMsg')}")
    items = [{c.tag: (c.text or '').strip() for c in it} for it in root.iter('item')]
    return items, int(root.findtext('.//totalCount') or 0)

def ymd(s):
    s = re.sub(r'[^0-9]', '', str(s or ''))
    if len(s) >= 8:
        try: return datetime.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
        except ValueError: return None
    return None

# ---------------------------------------------------------------- 유형·분류 추정
TYPE_WORDS = [
    ('jang', r'목공|공예|도예|도자기|가죽|뜨개|퀼트|바느질|재봉|수선|리폼|라탄|한지|매듭|목각|DIY|만들기|가구|자수|비누|캔들|제빵|베이킹|요리|반찬|한식|양식|중식|일식|조리'),
    ('nong', r'텃밭|농업|농사|도시농부|원예|가드닝|정원|화훼|꽃꽂이|플라워|반려식물|숲|귀농|귀촌|양봉|버섯|허브|식물'),
    ('tam', r'여행|탐방|답사|걷기|트레킹|등산|산행|둘레길|역사기행|문화유산|해설|드론|캠핑|자전거|지리'),
    ('ju', r'요가|필라테스|댄스|라인댄스|스포츠|체조|탁구|배드민턴|파크골프|골프|게이트볼|수영|아쿠아|헬스|근력|스트레칭|태극권|기공|줌바|에어로빅|건강체조|볼링|당구|축구|테니스|걷기운동|체력'),
    ('hak', r'인문|역사|철학|문학|독서|글쓰기|영어|일본어|중국어|외국어|회화|한자|컴퓨터|스마트폰|디지털|AI|인공지능|엑셀|키오스크|코딩|자격|인문학|강좌|아카데미|교양|심리|과학|경제|법률|자서전'),
    ('ye', r'노래|합창|성악|가요|트로트|악기|기타|우쿨렐레|오카리나|하모니카|색소폰|피아노|드럼|장구|난타|국악|민요|판소리|그림|미술|수채화|유화|드로잉|서예|캘리|민화|한국화|연극|뮤지컬|영상|사진|시낭송|웃음치료|무용|한국무용'),
    ('ban', r'봉사|공동체|마을|주민자치|이웃|돌봄|나눔|활동가|리더|강사양성|협동|모임'),
    ('hyun', r'창업|재취업|취업|일자리|자격증|바리스타|부동산|재테크|금융|세무|투자|마케팅|유튜브|크리에이터|SNS|직업|강사|전문가|컨설턴트|공인|요양보호사|경력'),
]
CAT_OF = {'jang': '취미', 'nong': '취미', 'tam': '취미', 'ju': '생활체육', 'hak': '배움', 'ye': '취미', 'ban': '봉사', 'hyun': '배움'}
KO = {'jang': '장인', 'nong': '농부', 'tam': '탐험가', 'ju': '주장', 'hak': '학생', 'ye': '예술가', 'ban': '반장', 'hyun': '현역'}

def guess_types(text, default=('hak',)):
    sc = Counter()
    for k, pat in TYPE_WORDS:
        for m in re.findall(pat, text, flags=re.I): sc[k] += 1
    ks = [k for k, _ in sc.most_common(2)]
    return ks or list(default)

def time_band(hhmm_list, days):
    bands = []
    weekend = bool(days & {'토', '일'}); weekday = bool(days - {'토', '일'}) or not days
    for t in hhmm_list:
        m = re.match(r'(\d{1,2})', str(t or ''))
        if not m: continue
        h = int(m.group(1))
        b = '오전' if h < 12 else ('오후' if h < 18 else '저녁')
        if weekday and f'평일 {b}' not in bands: bands.append(f'평일 {b}')
    if weekend: bands.append('주말')
    return ', '.join(bands) or None

def won_number(s):
    s = str(s or '').replace(',', '')
    if re.search(r'무료|없음', s) or s.strip() in ('0', ''): return 0 if s.strip() in ('0',) or re.search(r'무료|없음', s) else None
    m = re.search(r'\d+', s)
    return int(m.group()) if m else None

def cycle_of(start, end):
    if not start or not end: return None
    d = (end - start).days
    return '매달' if d <= 45 else '분기' if d <= 120 else '반기' if d <= 200 else '연 1회'

YOUTH = r'아동|어린이|유아|초등|중학|고등|청소년|학생|키즈|영유아|자녀'
ADULT = r'성인|누구나|노인|어르신|시니어|일반|주민|중장년|신중년|전체|제한없음|50|60|65'

# ---------------------------------------------------------------- 평생학습 강좌
LIFELONG_URL = 'https://api.data.go.kr/openapi/tn_pubr_public_lftm_lrn_lctre_api'

def collect_lifelong(regions, seen):
    rows, total, page, got = [], None, 1, 0
    while True:
        items, tc = call(LIFELONG_URL, {'pageNo': page, 'numOfRows': 1000, 'type': 'json'}, 'lifelong')
        if total is None: total = tc; log(f'  평생학습 강좌 전체 {total}개')
        got += len(items)
        rows += items
        if not items or got >= total or len(items) < 1000 or page >= 400: break
        page += 1
    log(f'  받은 줄 {len(rows)} (호출 {CALLS["lifelong"]}회)')
    by_rg = defaultdict(list); why = Counter()
    for it in rows:
        g = lambda k: str(it.get(k) or '').strip()
        nm = g('lctreNm')
        if not nm: why['이름 없음'] += 1; continue
        end = ymd(g('edcEndDay')); rend = ymd(g('rceptEndDate'))
        if end and end < TODAY: why['교육 끝남'] += 1; continue
        if rend and rend < TODAY and (not end or end < TODAY + datetime.timedelta(days=30)): why['접수 끝남'] += 1; continue
        tg = g('edcTrgetType')
        if re.search(YOUTH, tg) and not re.search(ADULT, tg): why['아동·청소년 대상'] += 1; continue
        rg = regions.find(g('edcRdnmadr'), g('insttNm'), g('operInstitutionNm'))
        if not rg: why['조사 지역 아님'] += 1; continue
        if is_dup(seen[rg], nm): why['사람이 조사한 줄과 겹침'] += 1; continue
        by_rg[rg].append(it)
    log('  거른 이유:', dict(why))
    out = []
    for rg, its in by_rg.items():
        # 같은 강좌(이름+기관) 하나만, 어르신 대상·접수 중/예정 먼저
        uniq = {}
        for it in its:
            k = (nkey(it.get('lctreNm')), nkey(it.get('operInstitutionNm')))
            if k not in uniq: uniq[k] = it
        def score(it):
            tg = str(it.get('edcTrgetType') or '') + str(it.get('lctreNm') or '')
            rs, re_ = ymd(it.get('rceptStartDate')), ymd(it.get('rceptEndDate'))
            s = 0
            if re.search(r'노인|어르신|시니어|중장년|신중년|50|60', tg): s -= 3
            if re_ and re_ >= TODAY: s -= 2
            if rs and rs > TODAY: s -= 1
            return (s, str(it.get('edcStartDay') or ''))
        pick = sorted(uniq.values(), key=score)
        # 분류가 한쪽으로 쏠리지 않게 유형별로 돌아가며 고름
        buckets = defaultdict(list)
        for it in pick: buckets[guess_types(lifelong_text(it))[0]].append(it)
        chosen = []
        while len(chosen) < PER_REGION_COURSES and any(buckets.values()):
            for k in list(buckets):
                if buckets[k] and len(chosen) < PER_REGION_COURSES: chosen.append(buckets[k].pop(0))
        out += [lifelong_row(rg, it) for it in chosen]
    log(f'  강좌 {len(out)}줄, 지역 {len(by_rg)}곳')
    return out

def lifelong_text(it):
    return ' '.join(str(it.get(k) or '') for k in ('lctreNm', 'lctreCo'))

def lifelong_row(rg, it):
    g = lambda k: str(it.get(k) or '').strip()
    ty = guess_types(lifelong_text(it))
    cat = CAT_OF[ty[0]] if ty[0] != 'ban' else '배움'
    s, e = ymd(g('edcStartDay')), ymd(g('edcEndDay'))
    days = set(re.findall(r'[월화수목금토일]', g('operDay')))
    cost_raw = g('lctreCost')
    won = won_number(cost_raw)
    months = max(1, round(((e - s).days + 1) / 30)) if s and e else 1
    won_m = round(won / months) if isinstance(won, int) else None
    cost = '무료' if won == 0 else (f'{won:,}원' if isinstance(won, int) else (cost_raw or '미확인'))
    when = ' '.join(x for x in [g('operDay'), f"{g('edcStartTime')}~{g('edcColseTime')}" if g('edcStartTime') else '',
                                 f"({s.isoformat()}~{e.isoformat()})" if s and e else ''] if x)
    rs, re_ = ymd(g('rceptStartDate')), ymd(g('rceptEndDate'))
    rec = f"접수 {rs.isoformat() if rs else '?'}~{re_.isoformat() if re_ else '?'}" if (rs or re_) else '미확인'
    how = ' / '.join(x for x in [g('rceptMthType'), g('slctnMthType') and '선정: ' + g('slctnMthType')] if x) or None
    url = g('homepageUrl')
    if url and not url.startswith('http'): url = 'http://' + url
    org = g('operInstitutionNm') or g('insttNm')
    kw = ', '.join(dict.fromkeys(re.findall(r'[가-힣A-Za-z]{2,}', g('lctreNm')))) or None
    return [rg, org, '평생학습기관', g('lctreNm'), cat, g('edcTrgetType') or None, cost, when or None, rec, how,
            url or None, g('operPhoneNumber') or None, TODAY_S, '자동 수집: 공공데이터포털 전국평생학습강좌표준데이터',
            ('장소: ' + g('edcPlace')) if g('edcPlace') else None, '중' if cat == '생활체육' else '하', won_m,
            time_band([g('edcStartTime')], days), kw, rs.isoformat() if rs else None, re_.isoformat() if re_ else None,
            cycle_of(s, e), g('edcRdnmadr') or None, None, ', '.join(KO[k] for k in ty)]

# ---------------------------------------------------------------- 1365 자원봉사
VOL_URL = 'https://apis.data.go.kr/1741000/volunteerPartcptnService'
DETAIL_BUDGET = int(os.environ.get('DETAIL_BUDGET', '200'))
MAX_PAGES_PER_SIDO = int(os.environ.get('MAX_PAGES_PER_SIDO', '40'))

def collect_volunteer(regions, seen):
    cache = json.load(open(CACHE)) if os.path.exists(CACHE) else {}
    sidos = sorted({regions.keys[rg][0] for rg in regions.keys})
    items = []
    for pv in sidos:
        code = SIDO_1365.get(pv)
        if not code: continue
        page, got = 1, 0
        while page <= MAX_PAGES_PER_SIDO:
            try:
                its, tc = call(f'{VOL_URL}/getVltrAreaList', {'schSido': code, 'pageNo': page, 'numOfRows': 100}, 'volunteer')
            except ApiError as e:
                if 'KEY' in str(e).upper() or page == 1: raise
                log(f'   {pv} {page}쪽 건너뜀: {str(e)[:120]}'); page += 1; got += 100; continue
            if page == 1: log(f'  1365 {pv}: 전체 {tc}개')
            items += its; got += len(its)
            if not its or got >= tc: break
            page += 1
    log(f'  1365 받은 줄 {len(items)} (호출 {CALLS["volunteer"]}회)')
    # 시·군·구 코드 -> 지역: 처음 보는 코드는 상세 1건으로 주소·등록기관을 보고 기억 (지역이 늘면 다시 맞춰 봄)
    detail_used = 0
    by_gugun = defaultdict(list)
    for it in items: by_gugun[(it.get('sidoCd'), it.get('gugunCd'))].append(it)
    for (sd, gg), its in by_gugun.items():
        ck = f'{sd}-{gg}'
        if ck in cache: continue
        if detail_used >= DETAIL_BUDGET: break
        for it in its[:2]:
            try:
                d, _ = call(f'{VOL_URL}/getVltrPartcptnItem', {'progrmRegistNo': it.get('progrmRegistNo')}, 'volunteer-detail')
            except ApiError as e:
                log('   상세 실패', e); d = []
            detail_used += 1
            if not d: continue
            texts = [str(d[0].get(k) or '')[:60] for k in ('postAdres', 'mnnstNm', 'nanmmbyNm', 'actPlace')]
            if any(texts): cache[ck] = texts; break
    os.makedirs(os.path.dirname(CACHE), exist_ok=True)
    json.dump(cache, open(CACHE, 'w'), ensure_ascii=False, indent=1, sort_keys=True)
    log(f'  지역 코드 확인용 상세 호출 {detail_used}회, 기억한 코드 {len(cache)}개')
    code_rg = {ck: regions.find(*texts) for ck, texts in cache.items()}
    by_rg = defaultdict(dict); why = Counter()
    for it in items:
        g = lambda k: str(it.get(k) or '').strip()
        rg = code_rg.get(f"{g('sidoCd')}-{g('gugunCd')}")
        if not rg: why['조사 지역 아님/미확인'] += 1; continue
        if g('adultPosblAt') == 'N': why['성인 불가'] += 1; continue
        if g('progrmSttusSe') and g('progrmSttusSe') == '3': why['모집 마감'] += 1; continue
        ne, pe = ymd(g('noticeEndde')), ymd(g('progrmEndde'))
        if (ne and ne < TODAY) or (pe and pe < TODAY): why['기간 지남'] += 1; continue
        if is_dup(seen[rg], g('progrmSj')): why['사람이 조사한 줄과 겹침'] += 1; continue
        k = (nkey(g('progrmSj')), nkey(g('nanmmbyNm')))
        if k in by_rg[rg]: why['같은 봉사 반복'] += 1; continue
        by_rg[rg][k] = it
    log('  거른 이유:', dict(why))
    out = []
    for rg, d in by_rg.items():
        def score(it):
            s, e = ymd(it.get('progrmBgnde')), ymd(it.get('progrmEndde'))
            span = (e - s).days if s and e else 0
            return (-min(span, 365), str(it.get('noticeEndde') or ''))  # 길게 이어지는(정기) 봉사 먼저
        out += [volunteer_row(rg, it) for it in sorted(d.values(), key=score)[:PER_REGION_VOLUNTEER]]
    log(f'  봉사 {len(out)}줄, 지역 {len(by_rg)}곳')
    return out

def volunteer_row(rg, it):
    g = lambda k: str(it.get(k) or '').strip()
    text = g('progrmSj') + ' ' + g('srvcClCode')
    extra = [k for k in guess_types(text, default=()) if k != 'ban']
    ty = ['ban'] + extra[:1]
    s, e = ymd(g('progrmBgnde')), ymd(g('progrmEndde'))
    ns, ne = ymd(g('noticeBgnde')), ymd(g('noticeEndde'))
    wk = g('actWkdy')
    days = {d for d, b in zip('월화수목금토일', wk) if b == '1'} if re.fullmatch(r'[01]{7}', wk) else set()
    t1, t2 = g('actBeginTm'), g('actEndTm')
    when = ' '.join(x for x in [''.join(d for d in '월화수목금토일' if d in days),
                                 f'{t1}시~{t2}시' if t1 else '', f'({s.isoformat()}~{e.isoformat()})' if s and e else ''] if x)
    no = g('progrmRegistNo')
    url = g('url') or (f'https://www.1365.go.kr/vols/1572247904127/partcptn/timeCptn.do?type=show&progrmRegistNo={no}' if no else None)
    span = (e - s).days if s and e else 0
    return [rg, g('nanmmbyNm') or None, '자원봉사', g('progrmSj'), '봉사', '성인' if g('adultPosblAt') == 'Y' else None, '무료',
            when or None, f"모집 {ns.isoformat() if ns else '?'}~{ne.isoformat() if ne else '?'}", '1365 자원봉사포털에서 신청(회원가입 필요)',
            url, g('telno') or None, TODAY_S, '자동 수집: 1365 자원봉사 (공공데이터포털)', ('장소: ' + g('actPlace')) if g('actPlace') else None,
            '중', 0, time_band([t1], days), g('srvcClCode') or '봉사', ns.isoformat() if ns else None, ne.isoformat() if ne else None,
            '상시' if span > 120 else '매달', None, None, ', '.join(KO[k] for k in ty)]

# ---------------------------------------------------------------- 저장
def save(name, rows):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '활동'
    ws.append(HEAD)
    for r in rows: ws.append(r)
    wb.save(os.path.join(ACT, name))
    log(f'  저장: activities/{name} ({len(rows)}줄)')

def main():
    if not KEY:
        log('DATA_GO_KR_KEY 가 없습니다. GitHub 저장소 Settings > Secrets 에 넣어 주세요.'); sys.exit(1)
    rgs, seen = load_human()
    regions = Regions(rgs)
    log(f'조사된 지역 {len(regions.keys)}곳')
    ok = True
    for name, fn, fname in (('lifelong', collect_lifelong, 'auto-lifelong.xlsx'), ('volunteer', collect_volunteer, 'auto-volunteer.xlsx')):
        if ONLY and ONLY != name: continue
        log(f'[{name}]')
        try:
            save(fname, fn(regions, seen))
        except ApiError as e:
            ok = False
            log(f'  !! {name} 실패: {e}  (기존 파일은 그대로 둠)')
    log('호출 수:', dict(CALLS))
    if not ok: sys.exit(2)

if __name__ == '__main__':
    main()
