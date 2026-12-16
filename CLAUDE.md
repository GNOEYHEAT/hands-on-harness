# 강의 자료 자동 생성 하네스

## 하네스: 강의 자료 생성

**목표:** 강의 주제와 요구사항을 받아 README.md, DESIGN.md를 따르는 강의용 PPTX, 실행 가능한 Hands-on 코드를 만들고 서로 검증한 뒤 Git 저장소로 제공한다.

**호출 조건:** 강의·교육·워크숍 자료의 생성, 수정, 재검증, 일부 재실행(슬라이드만, 실습만, README만)을 요청받으면 `lecture-orchestrator` 스킬을 사용한다. 슬라이드 디자인은 프로젝트 최상위의 `DESIGN.md`를 따른다. 하네스 자체에 대한 단순 질문에는 직접 답해도 된다.

**저장소 이름 규칙:** 모든 강의 자료 저장소의 이름(slug)은 `hands-on-`으로 시작한다(예: `hands-on-ai-agent-platform`). 저장소 폴더 `lectures/{slug}/`, 작업 폴더 `_workspace/{slug}/`, PPTX 파일 이름이 모두 이 slug를 쓴다.

**README 문체 규칙:** 강의 자료의 README.md(최상위와 실습 폴더 안)는 존댓말로 쓴다. Hands-on 자료이므로 초보자도 쉽게 읽고 따라 할 수 있게, 쉬우면서도 정확한 용어를 쓴다. 자세한 기준은 `lecture-readme` 스킬의 "문체" 절에 있다.

**변경 이력:**
| 날짜 | 변경 내용 | 대상 | 사유 |
| --- | --- | --- | --- |
| 2026-11-15 | Harness v2로 처음 구성(에이전트 5명, 스킬 6개, 혼합 실행 모드) | 전체 | - |
| 2026-11-15 | 가이드의 제목·본문 폰트가 설치되어 있지 않으면 Pretendard로 대체하는 규칙 추가 | `lecture-pptx`, `lecture-verification`, `slide-designer`, `lecture-orchestrator` | 사용자 요청. 미설치 폰트는 PC마다 다르게 그려져 검사 결과와 발표 화면이 어긋남 |
| 2026-11-15 | 계약에 `decks` 배열이 있으면 덱마다 원본·PPTX·모듈·실습을 따로 대조하도록 `check_contract.py` 확장(`decks`가 없으면 기존과 동일) | `lecture-verification` | basic·advanced 두 트랙을 덱 두 개로 나눈 강의를 대조할 수 없었음 |
| 2026-11-15 | 강의 저장소 이름(slug)이 `hands-on-`으로 시작하도록 규칙 추가, `check_contract.py`가 이를 검사. 기존 강의 `ai-agent-platform-handson`을 `hands-on-ai-agent-platform`으로 변경 | `lecture-orchestrator`, `curriculum-design`, `lecture-verification`, CLAUDE.md | 사용자 요청. 저장소 이름을 한 가지 형식으로 통일 |
| 2026-11-16 | README.md를 존댓말로, 초보자가 따라 할 수 있는 쉬우면서 정확한 용어로 쓰는 문체 규칙 추가. 검증 대조표에 문체 항목 추가, `check_contract.py`의 학습 목표 대조가 문장 끝의 존댓말 차이를 허용 | `lecture-readme`, `lab-code`, `lecture-verification`, `guide-writer`, CLAUDE.md | 사용자 요청. Hands-on 자료는 초보자가 혼자 읽고 따라 하는 글임 |
| 2026-11-16 | 하네스 사용법과 DESIGN.md 준비 방법(getdesign.md 화면 포함)을 적은 `README.md`와 `docs/images/` 추가 | 하네스 최상위 | 사용자 요청. 하네스 사용법과 DESIGN.md를 구하는 방법을 안내할 문서가 없었음 |
| 2026-11-16 | `image` 레이아웃에 눌러야 할 곳을 표시하는 강조 상자 옵션 추가 | `lecture-pptx` | 사용자 요청. 화면 스크린샷을 슬라이드에 넣을 때 초보자가 누를 곳을 바로 찾게 함 |
| 2026-11-21 | `cycle`·`timeline` 레이아웃에 선택 필드 `caption` 추가(없으면 기존과 동일, 기존 덱 빌드 결과 바이트 동일 확인) | `lecture-pptx` | advanced 덱 시간 재배분·에이전트 도입 슬라이드 작업 중 요약식·합계를 그림 아래에 적을 곳이 필요했음 |
