# 강의 계약(contract.json) 형식

계약은 README·슬라이드·실습 코드가 공유하는 단일 기준이다. `check_contract.py`와 `verify_labs.py`가 이 파일을 코드로 읽으므로 키 이름과 자료형을 그대로 지킨다.

```json
{
  "slug": "hands-on-fastapi-basics",
  "title": "FastAPI로 만드는 첫 REST API",
  "language": "ko",
  "audience": "파이썬 문법을 아는 백엔드 입문자",
  "prerequisites": ["파이썬 함수·클래스 기초", "터미널 기본 사용"],
  "duration_min": 120,
  "objectives": [
    "FastAPI로 CRUD 엔드포인트를 구현한다",
    "Pydantic 모델로 요청을 검증한다"
  ],
  "environment": {
    "runtime": "python",
    "version": ">=3.10",
    "os": ["windows", "macos", "linux"],
    "setup": [
      "python -m venv .venv",
      "pip install -r requirements.txt"
    ],
    "requires": []
  },
  "modules": [
    {
      "id": "M1",
      "title": "첫 엔드포인트 만들기",
      "minutes": 35,
      "objectives": ["FastAPI로 CRUD 엔드포인트를 구현한다"],
      "key_points": ["경로 함수와 데코레이터", "자동 문서화"],
      "visuals": [{ "type": "flow", "about": "요청이 경로 함수에 도달하는 과정" }],
      "labs": ["L1"]
    }
  ],
  "labs": [
    {
      "id": "L1",
      "title": "Hello API",
      "module": "M1",
      "dir": "labs/01-hello-api",
      "minutes": 15,
      "goal": "GET / 가 JSON을 돌려주는 서버를 만든다",
      "run": ["python labs/01-hello-api/main.py"],
      "verify": ["python labs/01-hello-api/check.py"],
      "expected": "{\"message\": \"hello\"}",
      "expected_contains": ["hello"],
      "requires": []
    }
  ],
  "glossary": [{ "term": "경로 함수", "definition": "URL 경로에 연결된 처리 함수" }],
  "assumptions": ["전체 시간을 요청에서 찾지 못해 120분으로 가정했다"]
}
```

## 필드 규칙

| 필드 | 규칙 |
| --- | --- |
| `slug` | `hands-on-`으로 시작하고 그 뒤는 영문 소문자·숫자·하이픈(예: `hands-on-fastapi-basics`). 저장소 폴더 이름과 PPTX 파일 이름이 된다. 리더가 정해 준 값을 그대로 쓴다 |
| `objectives` | README에 같은 문장으로 들어간다 |
| `environment.setup` | 저장소 최상위에서 순서대로 실행하는 준비 명령. README에 글자 그대로 들어간다. 가상환경 생성 줄(`python -m venv …`)은 넣되, OS마다 다른 활성화 줄은 넣지 않고 README에서 OS별로 안내한다 |
| `environment.requires` | 준비 단계에 꼭 필요한 실행 파일 이름(예: `docker`, `node`) |
| `modules[].id` / `labs[].id` | `M1`, `M2` … / `L1`, `L2` …. 한 번 정하면 바꾸지 않는다 |
| `modules[].title` | 슬라이드의 섹션 제목·목차, README의 모듈 제목과 **글자 그대로** 같아야 한다 |
| `modules[].minutes` | 합계가 `duration_min` 이하 |
| `labs[].dir` | 저장소 기준 상대 경로. `labs/NN-이름` 형태 |
| `labs[].run` | 수강생이 치는 명령. 저장소 최상위 기준. README와 슬라이드에 글자 그대로 들어간다 |
| `labs[].verify` | 자동 검증 명령. 입력 없이 끝나고 성공하면 종료 코드 0 |
| `labs[].expected` | 사람이 읽는 기대 결과. README와 슬라이드에 쓴다 |
| `labs[].expected_contains` | 선택. `verify` 출력에 꼭 들어 있어야 하는 문자열 목록 |
| `labs[].requires` | 대문자·밑줄 이름은 환경 변수(`OPENAI_API_KEY`), 그 밖은 실행 파일(`docker`)로 본다. 없으면 검증이 그 실습을 건너뛴다 |
| `assumptions` | 요청에 없어서 추정한 내용 |

## 누가 무엇을 고치는가

- 설계자: 전체를 처음 만든다. 모듈·실습 구성과 제목을 바꾸는 것은 설계자만 한다.
- 실습 개발자: 구현하고 실제로 돌려 본 뒤 `labs[].run`, `verify`, `expected`, `expected_contains`, `requires`와 `environment`를 실제 값으로 갱신한다. 그 밖의 필드는 고치지 않고, 바꿔야 하면 리더에게 알린다.
- README 작성자, 슬라이드 디자이너, 검증자: 읽기만 한다. 계약이 틀렸다고 판단하면 고치지 말고 보고한다.
