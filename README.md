# Google-AppsScript

GS 인증 업무용 Google Apps Script 모음. 현재 쓰는 프로젝트는 **[Flow](Flow/README.md)** 하나다.

- **Flow**: GS 인증 메일(Gmail)을 읽어 시험일정 구글 시트(마스터·확인 큐·할 일·처리로그)를 갱신한다. 시트 형식 계약은 [Flow/SHEET_CONTRACT.md](Flow/SHEET_CONTRACT.md).
- 같은 시트를 업무 허브 **ATDT**(데스크톱 앱)가 읽고 확인 큐 결정을 써 넣는다. 시험 수행 웹 **autoTest** 와는 직접 연결하지 않는다.

## 회사에서 사용하기 (2026-11-09)

Flow 는 **회사 구글 계정의 Apps Script 프로젝트 안에서** 시간 트리거로 돈다(착수 메일 매일 07시, 진행 메일 매시간). PC 에 설치하는 것이 없으므로 집·회사 어디서든 따로 할 일이 없다.

**실제 시트로 전환했다**(2026-12-22 확인: 대상은 원본 시험일정요약, 코드는 v2.1). 항목별 결과는 [Flow/README.md](Flow/README.md) 의 D 목록에 있다. 함께 확인할 것:

1. ATDT 설정 → 시트 목록에서 사본을 빼고 원본을 고름
2. 회사 메일함에 시험용 예시 메일(라벨 `GS`)이 남아 있으면 지우거나 라벨을 뗀다(원본 처리로그에 없으면 다시 처리됨)

`GEMINI_API_KEY` 는 그대로 둔다. 모델은 기본 `gemini-3.5-flash-lite`(실패 시 `gemini-flash-lite-latest`), `GEMINI_MODEL` 속성으로 바꿀 수 있고 편집기에서 `checkGemini` 로 진단한다.

## 회사 PC 에서 코드를 고칠 때

1. 저장소를 clone 하고 `dev-integration` 브랜치에서 작업한다.
2. `Flow/.clasp.json`(스크립트 ID)은 git 에 없다. 로컬에 만든다 — 형식은 [Flow/README.md](Flow/README.md) 'clasp 로 올리기'.
3. `npx @google/clasp@3.4.1 login` 을 **Apps Script 프로젝트 주인 계정(회사 계정)**으로 한 번 하고, `show-file-status` 로 올릴 파일을 확인한 뒤 `push` 한다.
4. 테스트: `node Flow/tests/run.test.js`
