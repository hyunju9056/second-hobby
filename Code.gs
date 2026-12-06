// 제2의 인생 유형 테스트: 페이지를 띄우고 응답을 이 스프레드시트에 쌓는 코드
// 이 파일 내용을 앱스 스크립트의 Code.gs 에 통째로 붙여 넣으세요.
// 화면은 GitHub Pages에 있고, 이 코드는 응답을 받아 시트에 적기만 합니다 (doPost).
// index HTML 파일을 만들 필요는 없습니다.

const TABS = {
  response: ['시각', '응답ID', '설문버전', '유입경로', '누가', '자녀가 예측한 부모', '자녀 이름', '자녀 예측 유형', '자녀 맞힌 답(3개 중)',
             '결과 유형', '기질(2등 유형)', '유형별 점수', '사는 곳', '이동 거리', '월 예산', '가능한 때', '몸 상태', '1~10번 답', '추천 활동', '아빠/엄마'],
  feedback: ['시각', '응답ID', '설문버전', '유입경로', '결과가 맞나요'],
  share:    ['시각', '응답ID', '설문버전', '유입경로', '공유 문구 복사'],
  opinion:  ['시각', '응답ID', '설문버전', '유입경로', '의견 종류', '의견', '결과 유형', '사는 곳', '아빠/엄마'],
  alert:    ['시각', '응답ID', '설문버전', '유입경로', '휴대폰 번호', '누구 번호', '활동', '기관', '지역', '신청 당시 모집 상태', '알림 보냄(직접 체크)']
};
const TAB_NAMES = { response: '응답', feedback: '결과 반응', share: '공유', alert: '알림 신청', opinion: '의견' };

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    saveRow(d);
  } catch (err) {}
  return ContentService.createTextOutput('ok');
}

function doGet() {
  return ContentService.createTextOutput('응답 저장용 주소입니다. 설문 화면은 GitHub Pages 주소로 여세요.');
}

function sheetFor_(type) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = TAB_NAMES[type];
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(TABS[type]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TABS[type].length).setFontWeight('bold');
  } else if (sh.getLastColumn() < TABS[type].length) {
    // 열이 새로 생기면 제목 줄만 이어서 채움
    sh.getRange(1, 1, 1, TABS[type].length).setValues([TABS[type]]).setFontWeight('bold');
  }
  return sh;
}

function clean_(v) {
  // 수식으로 해석되지 않게 막고, 길이를 제한
  let s = String(v == null ? '' : v).slice(0, 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function saveRow(d) {
  if (!d || !TABS[d.type]) return false;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const base = [new Date(), d.rid, d.ver, d.ref];
    let rest = [];
    if (d.type === 'response') {
      rest = [d.mode, d.kidPar, d.kidName, d.kidType, d.kidHits, d.result, d.second, d.scores,
              d.region, d.dist, d.budget, d.times, d.body, d.answers, d.recs, d.gender];
    } else if (d.type === 'feedback') {
      rest = [d.fb];
    } else if (d.type === 'opinion') {
      rest = [d.kind, d.text, d.result, d.region, d.gender];
    } else if (d.type === 'share') {
      rest = ['예'];
    } else if (d.type === 'alert') {
      const phone = String(d.phone || '').replace(/\D/g, '').slice(0, 11);
      rest = ["'" + phone, d.who, d.activity, d.org, d.region, d.status, ''];
    }
    const row = base.map((v, i) => i === 0 ? v : clean_(v)).concat(rest.map(v => (typeof v === 'string' && v.startsWith("'")) ? v : clean_(v)));
    sheetFor_(d.type).appendRow(row);
    return true;
  } finally {
    lock.releaseLock();
  }
}

// 처음 한 번 실행하면 탭 4개를 미리 만들어 둡니다 (안 해도 첫 응답 때 자동으로 생겨요)
function setup() {
  Object.keys(TABS).forEach(sheetFor_);
}
