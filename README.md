# 인생 2교시 · 나도 몰랐던 내 취미 (시험판)

주소: https://2ndlife-liard.vercel.app/ (GitHub에 push하면 Vercel이 자동으로 다시 올림)

은퇴한 부모님이 15개 질문에 답하면 8가지 유형 중 하나와 동네에서 해 볼 만한 활동(취미·생활체육·배움·봉사·작은 일)을 추천해 주는 페이지입니다.

## 파일
- `index.html`: 실제로 보이는 화면 (build.py가 만든 결과물, 직접 고치지 않기)
- `template.html`: 화면 원본
- `activities/*.xlsx`: 지역별 활동 데이터 (여수·송파·강남·서초·수지)
- `characters/*.svg`: 유형 그림 (`{유형}.svg` 아빠, `{유형}_f.svg` 엄마)
- `config.json`: 응답을 받는 구글 Apps Script 주소
- `Code.gs`: 구글 시트에 붙이는 Apps Script (응답 저장만 담당)
- 테스트 결과는 Supabase(이자세이버 프로젝트)의 `second_life_responses` 표에도 한 벌 저장됩니다. 이름·연락처는 넣지 않고, 사이트에는 공개 키(publishable)만 들어갑니다(`config.json`). 익명 방문자는 쓰기만 되고 읽기는 안 됩니다.

## 데이터를 고친 뒤
```
python3 build.py
```
를 돌리면 `index.html`이 새로 만들어지고, 커밋·푸시하면 GitHub Pages에 반영됩니다.

## 공공데이터 자동 수집 (매주 금요일 15:00)
- `.github/workflows/public-data.yml` 이 `scripts/collect_public.py` 를 돌립니다.
- 공공데이터포털의 **전국평생학습강좌표준데이터**와 **1365 자원봉사 봉사참여정보**를 받아, 조사된 지역(`activities/*.xlsx`의 '지역')에 해당하는 것만 `activities/auto-lifelong.xlsx`, `activities/auto-volunteer.xlsx` 로 저장합니다. 사람이 조사한 줄과 이름이 겹치는 것은 뺍니다. 지역당 강좌 20개·봉사 8개까지.
- `auto-*.xlsx` 는 매주 새로 덮어쓰므로 손으로 고치지 않습니다. 고칠 내용은 지역 xlsx에 직접 넣으면 자동 줄에서 빠집니다.
- 인증키: 저장소 Settings > Secrets and variables > Actions > `DATA_GO_KR_KEY`.
- `scripts/cache-1365-gugun.json`: 1365 시·군·구 코드가 어느 지역인지 기억해 두는 파일.
