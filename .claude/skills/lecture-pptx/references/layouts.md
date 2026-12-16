# slides.json 레이아웃 명세

```json
{ "meta": { "title": "강의 제목", "author": "", "date": "" }, "slides": [ { "layout": "…", … } ] }
```

`meta.title`은 푸터에 들어간다(theme의 `footer.text`가 있으면 그쪽이 우선).

## 공통 필드

| 필드 | 설명 |
| --- | --- |
| `layout` | 아래 레이아웃 이름 |
| `title` | 슬라이드 제목(`statement` 제외) |
| `lead` | 제목 아래 한 줄 요약(선택, 제목·푸터가 있는 레이아웃에서만) |
| `module` | 계약의 모듈 id. 모듈에 속한 슬라이드에 모두 붙인다 |
| `notes` | 발표자 노트 |

색을 고르는 필드(`color`, `kind`)에는 theme의 **토큰 이름**만 쓴다. hex 값을 직접 쓰면 빌드가 실패한다.

## 틀 레이아웃

| layout | 필드 |
| --- | --- |
| `title` | `title`, `subtitle`, `author`, `date` |
| `agenda` | `items`: 문자열 또는 `{title, minutes}` 목록(8개 이하) |
| `section` | `number`, `title`, `subtitle`, `module` |
| `statement` | `text`(크게 보일 한 문장), `caption` |
| `closing` | `title`, `subtitle` |

## 글 레이아웃

| layout | 필드 |
| --- | --- |
| `bullets` | `bullets`: 문자열 또는 `{text, bold, sub: [...]}` 목록. `callout`: 아래 강조 상자 한 문장(선택) |
| `two_column` | `left`, `right`: 각각 `{heading, bullets, color}`. 비교·전후 대비에 쓴다 |
| `cards` | `cards`: `{title, body, badge}` 목록(2~6개). `per_row`(선택) |
| `table` | `columns`, `rows`(행마다 열 수 일치), `widths`(열 너비 비율, 선택). 7행 이하 권장 |

## 다이어그램 레이아웃

### `flow` — 순서가 있는 단계

```json
{ "layout": "flow", "title": "…", "steps": [ { "label": "입력", "desc": "설명", "emphasis": false } ], "caption": "아래 강조 문장(선택)" }
```
단계 2~6개. `emphasis: true`인 단계는 primary 색으로 칠한다. 라벨은 짧게(한글 8자 안팎).

### `graph` — 구성도·관계도(범용)

```json
{
  "layout": "graph", "title": "…",
  "nodes": [ { "id": "api", "label": "API 서버", "col": 1, "row": 0.5, "kind": "primary", "shape": "box", "w": 1 } ],
  "edges": [ { "from": "client", "to": "api", "label": "HTTP", "dashed": false, "both": false } ],
  "groups": [ { "label": "백엔드", "col0": 1, "row0": 0, "col1": 2, "row1": 1 } ],
  "caption": "선택"
}
```
- 노드는 격자 좌표(`col`, `row`)에 놓는다. 0부터 시작하고 0.5 같은 소수도 된다. 열 5개, 행 3개 이하가 읽기 좋다.
- `kind`: `default`, `primary`, `secondary`, `accent`, `muted`. 한 그림에서 강조(`primary`·`accent`)는 한두 개만 쓴다.
- `shape`: `box`, `pill`, `db`(원통), `hex`, `oval`, `diamond`, `doc`.
- `w`: 노드 너비 배율(선택).
- 간선은 두 노드를 직선으로 잇는다. 선이 다른 노드를 가로지르지 않게 좌표를 잡는다. 렌더링해서 확인한다.
- `groups`: 격자 범위를 점선 테두리로 묶는다.

### `layers` — 계층 구조

```json
{ "layout": "layers", "title": "…", "layers": [ { "label": "서비스", "items": ["인증", "주문"], "color": "primary" } ] }
```
위에서 아래로 쌓인다. 2~5층, 층마다 항목 5개 이하.

### `cycle` — 반복 주기

```json
{ "layout": "cycle", "title": "…", "steps": ["계획", "실행", "관찰", "개선"], "center": "가운데 글(선택)", "caption": "아래 강조 문장(선택)" }
```
단계 3~6개. 첫 단계가 12시 방향에 놓이고 시계 방향으로 돈다.

### `timeline` — 시간 순서

```json
{ "layout": "timeline", "title": "…", "events": [ { "label": "1주", "desc": "기초" } ], "caption": "아래 강조 문장(선택)" }
```
항목 2~6개.

## 코드·실습 레이아웃

### `code`

```json
{ "layout": "code", "title": "…", "source": { "path": "labs/01-x/main.py", "start": 10, "end": 28 },
  "highlight": [3, 4], "explain": ["3–4행: 설명"] }
```
- `source`: 저장소 파일의 줄 범위(1부터, 양 끝 포함). 빌드할 때 `--repo-root`가 필요하다. 공통 들여쓰기는 자동으로 제거한다.
- `highlight`: **잘라낸 범위 안에서의** 줄 번호(1부터).
- `explain`: 오른쪽에 붙는 설명 글머리표(선택). 넣으면 코드 폭이 62%로 줄어든다.
- 저장소에 없는 코드: `"code": "…", "file": "표시할 이름", "illustrative": true`.
- 20줄, 한 줄 80칸을 넘으면 글자가 작아진다. 범위를 좁히거나 두 장으로 나눈다.

### `handson`

```json
{ "layout": "handson", "module": "M1", "lab_id": "L1", "title": "실습 1: …", "minutes": 15,
  "path": "labs/01-x", "goal": "확인할 것", "steps": ["단계 1", "단계 2"],
  "command": ["python labs/01-x/main.py"], "expected": "기대 출력" }
```
`lab_id`, `path`, `command`, `expected`, `minutes`는 계약의 값과 같아야 한다. 단계는 3~5개.

### `image`

```json
{ "layout": "image", "title": "…", "path": "slides/assets/shot.png", "caption": "선택" }
```
경로는 저장소 기준이다. 실제로 있는 이미지(스크린샷, 직접 만든 그림)만 쓴다.

선택 필드(없으면 이미지 전체를 그대로 그린다):

| 필드 | 설명 |
| --- | --- |
| `crop` | `[x0, y0, x1, y1]` 원본 이미지 픽셀. 이 범위만 보여 준다. 전체 화면 스크린샷은 글자가 6pt 안팎으로 작아지므로 필요한 부분만 잘라 크게 보여 준다 |
| `highlights` | `[{"box": [x0, y0, x1, y1], "label": "짧은 글(선택)"}]`. 원본 이미지 픽셀 좌표(crop 범위 안). 눌러야 할 곳을 채움 없는 테두리 상자로 표시한다. 색은 `style.highlight_color`(기본 `primary`), 굵기는 `style.line_width_pt`의 3배. 범위를 벗어나면 빌드가 실패한다 |

```json
{ "layout": "image", "title": "열쇠 아이콘으로 API 키 화면을 연다", "path": "slides/assets/aistudio-1-home.png",
  "crop": [0, 300, 880, 868], "highlights": [ { "box": [208, 746, 264, 786] } ], "caption": "선택" }
```

`style.image_border`(기본 `false`)를 켜면 그림 둘레에 `border` 색 hairline을 그린다. 흰 바탕 스크린샷이 흰 슬라이드에 묻힐 때 쓴다.
