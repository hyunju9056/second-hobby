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

## 데이터를 고친 뒤
```
python3 build.py
```
를 돌리면 `index.html`이 새로 만들어지고, 커밋·푸시하면 GitHub Pages에 반영됩니다.
