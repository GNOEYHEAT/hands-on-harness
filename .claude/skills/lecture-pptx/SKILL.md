---
name: lecture-pptx
description: "DESIGN.md의 디자인 가이드(레이아웃·컬러·폰트·시각 스타일)를 theme.json 토큰으로 옮기고, slides.json 명세로 다이어그램·코드·실습 슬라이드를 포함한 강의용 PPTX를 빌드·검사·렌더링한다. 강의 슬라이드(PPT, PPTX, 발표 자료)를 새로 만들거나, DESIGN.md가 바뀌어 다시 입히거나, 슬라이드 내용·디자인을 고칠 때 반드시 사용한다. 기존 PPTX 파일을 직접 편집·분석하는 일반 작업에는 쓰지 않는다."
---

# 강의 슬라이드 제작

슬라이드는 세 파일로 만든다.

| 파일 | 내용 | 만드는 방법 |
| --- | --- | --- |
| `theme.json` | DESIGN.md에서 뽑은 디자인 토큰(색·폰트·크기·스타일) | DESIGN.md를 읽고 직접 작성 |
| `slides.json` | 슬라이드별 레이아웃과 내용 | 설계서·계약·실습 코드를 읽고 직접 작성 |
| `{slug}.pptx` | 최종 덱 | `scripts/build_deck.py`가 생성 |

디자인을 토큰 파일로, 내용을 명세 파일로 나누는 이유: 빌더가 색과 폰트를 **theme.json에서만** 읽으므로 모든 슬라이드가 DESIGN.md를 똑같이 따르고, `check_deck.py`가 테마에 없는 색·폰트를 기계적으로 잡아낼 수 있다. python-pptx 코드를 슬라이드마다 손으로 쓰면 이 보장이 사라진다.

## 1단계: DESIGN.md → theme.json

1. DESIGN.md 전체를 읽는다. 형식은 정해져 있지 않다(산문, 표, YAML 토큰 등). 색·폰트·크기·여백·모서리·선·로고·금지 사항을 찾는다.
2. `assets/theme.example.json`의 구조에 맞춰 theme.json을 쓴다. 필수 토큰:
   - `colors`: `background`, `surface`(카드·패널 바탕), `text`, `muted`(보조 글), `primary`, `secondary`, `accent`, `border`, `on_primary`(primary 위의 글자색), `code_bg`, `code_text`
   - `fonts`: `heading`, `body`, `mono`
3. DESIGN.md가 주는 값은 그대로 옮긴다. 색 이름이 다르면 역할로 대응시킨다(예: "Brand Blue" → `primary`).
4. DESIGN.md에 없는 토큰은 있는 값에서 유도한다(예: `surface`는 배경을 살짝 어둡게, `code_bg`는 가장 어두운 중립색). 유도한 토큰 이름은 `sources._assumed`에 모두 적는다. 검증자가 DESIGN.md와 대조할 때 "가이드에 있던 값"과 "추정한 값"을 구분해야 하기 때문이다.
5. `sources`에는 주요 토큰마다 DESIGN.md의 어느 대목에서 왔는지 적는다.
6. DESIGN.md의 규칙 중 토큰으로 표현할 수 없는 것(예: "한 슬라이드에 강조색은 한 번만", "제목은 명사형", "사진 금지")은 `rules` 배열에 문장으로 옮기고, slides.json을 쓸 때 직접 지킨다.
7. 토큰 외에 조절할 수 있는 것:

   | 위치 | 키 | 뜻 |
   | --- | --- | --- |
   | `style` | `corner_radius_in` | 상자 모서리 반지름(인치). 0이면 직각 |
   | `style` | `line_width_pt` | 테두리·화살표 굵기 |
   | `style` | `title_accent` | 제목 장식: `bar-left`, `underline`, `none` |
   | `style` | `title_align` | 제목·표지·섹션 정렬: `left`, `center` |
   | `style` | `section_background`, `section_text` | 섹션 슬라이드의 배경·글자색(색 토큰 이름) |
   | `style` | `title_background`, `title_text` | 표지의 배경·글자색(색 토큰 이름) |
   | `style` | `callout_bar` | 강조 상자 왼쪽 색 막대를 그릴지(`true`/`false`) |
   | `style` | `word_wrap_korean` | 한글을 낱말(띄어쓰기) 단위로 줄바꿈한다(기본 `false`) |
   | `style` | `manual_wrap` | 넘치는 줄을 빌더가 띄어쓰기에서만 미리 나눈다(기본 `false`). `gemini-3.5-flash-lite`, `--mock` 같은 하이픈 식별자와 `DOC_AGENT_MODEL과`, `PART 3`, `TODO 3곳`이 줄 끝에서 갈라지지 않고, 마지막 줄에 낱말 하나만 남지 않는다. 글자 자체는 바꾸지 않으므로 복사해도 같은 글자다. 코드·명령 상자(고정폭)에는 적용하지 않는다 |
   | `style` | `image_border`, `highlight_color` | `image` 그림 둘레 hairline을 그릴지(기본 `false`), 강조 상자(`highlights`) 색 토큰(기본 `primary`) |
   | `style` | `column_bar` | 두 열(`two_column`) 상자 위쪽 색 막대를 그릴지(`true`/`false`, 기본 `true`). 가이드가 장식 테두리를 금지하면 끈다 |
   | `style` | `line_spacing`, `heading_line_spacing` | 본문·제목 줄 간격 배수 |
   | `style` | `heading_tracking_pt` | 제목 자간(pt). 음수면 좁힌다 |
   | `fonts` | `heading_ea`, `body_ea`, `mono_ea` | 한글 등 동아시아 글자에 쓸 폰트. 가이드의 폰트가 라틴 전용일 때 지정한다 |
   | `colors` | `code_highlight` | 코드 강조 줄 색(선택). 없으면 `accent` |
   | `palette` | 임의 이름 | 필수 토큰 밖의 추가 색. `section_background`나 슬라이드의 `color` 필드에서 이름으로 쓴다 |
   | `slide` | `width_in`, `height_in`, `margin_in` | 화면 비율과 여백 |
   | 최상위 | `logo` | 푸터에 넣을 이미지 경로 |

   가이드가 웹·앱용이면 값을 슬라이드에 맞게 환산한다. px 크기는 비율을 유지해 pt로 옮기고(본문 17px·제목 40px이면 본문 17~18pt·제목 40pt 안팎), 반지름·여백은 화면 폭 대비 비율로 인치로 바꾼다. 가이드가 색 수를 제한하면(예: "강조색은 하나만") 여러 토큰에 같은 값을 넣어 지킨다. 가이드의 폰트가 설치되어 있지만 한글을 지원하지 않으면 `heading_ea`·`body_ea`에 `Pretendard`를 넣고 `sources._assumed`에 적는다.
8. **폰트 설치 확인과 Pretendard 대체.** `fonts`의 `heading`과 `body`가 이 컴퓨터에 설치되어 있는지 실제로 확인한다. 파일 이름이 아니라 폰트 패밀리 이름으로 확인한다.
   - Windows: `powershell -NoProfile -Command "Add-Type -AssemblyName System.Drawing; (New-Object System.Drawing.Text.InstalledFontCollection).Families.Name"`
   - macOS·Linux: `fc-list : family`

   설치되어 있으면 DESIGN.md의 이름을 그대로 쓴다. **없으면 `Pretendard`로 바꾼다.** DESIGN.md가 대체 폰트를 따로 적어 두었더라도(예: Inter) 그것 역시 설치되어 있지 않으면 Pretendard를 쓴다. 설치되지 않은 폰트 이름을 남겨 두면 PowerPoint가 PC마다 다른 폰트로 바꿔 그려서 줄바꿈과 글 넘침이 달라지고, 검사와 렌더링으로 확인한 결과가 발표 화면과 어긋나기 때문이다. 이 프로젝트의 사용자가 정한 규칙이다.
   - Pretendard는 한글과 라틴을 모두 지원하므로 `heading_ea`·`body_ea`도 `Pretendard`로 맞춘다.
   - `mono`는 대상이 아니다. Pretendard는 고정폭이 아니라서 코드 정렬이 깨진다. 가이드의 고정폭 폰트가 없으면 설치된 고정폭 폰트(Consolas, Menlo, DejaVu Sans Mono 순)를 쓴다.
   - 바꾼 내용은 `sources._substituted`에 `{"fonts.heading": "SF Pro Display → Pretendard(미설치)"}`처럼 원래 값과 함께 적는다. 검증자가 "가이드와 다른 폰트"를 오류가 아닌 규칙에 따른 대체로 판단하는 근거다.
   - Pretendard마저 없으면 임의로 고르지 말고 리더에게 알린다.
   - 보고서에 대체 사실과 "발표 PC에도 Pretendard가 설치되어 있어야 한다"를 적는다.

**DESIGN.md가 없으면** 임의로 디자인하지 말고 리더에게 알린다. 리더가 기본 테마 사용을 지시한 경우에만 `assets/theme.example.json`의 값을 쓰고, 보고서에 기본 테마를 썼다고 적는다.

DESIGN.md의 요구를 빌더가 표현하지 못하면(예: 그라데이션 배경, 특정 마스터 템플릿) 가장 가까운 표현을 쓰고 차이를 보고서에 적는다. 빌더(`deckkit.py`)에 레이아웃이나 스타일 옵션을 추가해도 된다. 이때도 색과 폰트는 theme에서만 읽게 한다.

## 2단계: slides.json 작성

레이아웃별 필드는 `references/layouts.md`에, 전체 예시는 `assets/slides.example.json`에 있다. 쓰기 전에 둘 다 읽는다.

### 덱 구성

```
title → agenda → [모듈마다: section → 개념 슬라이드들 → code → handson] → 정리 → closing
```

- 모듈 순서와 `section`·`agenda`의 제목은 계약의 `modules[].title`과 글자 그대로 같게 한다. 모듈에 속한 모든 슬라이드에 `"module": "M1"`처럼 id를 붙인다.
- 계약의 실습마다 `handson` 슬라이드를 하나씩 만든다. `lab_id`, `path`(= `labs[].dir`), `command`(= `labs[].run`), `expected`, `minutes`는 계약에서 그대로 옮긴다.
- 분량은 대략 2~3분에 한 장. 실습 시간에는 `handson` 한 장만 띄워 둔다.

### 내용 원칙

- **한 장에 한 메시지.** 제목은 주제어가 아니라 그 장의 결론을 담는다("캐시" → "캐시는 읽기 지연을 줄인다").
- **그림으로 바꿀 수 있으면 바꾼다.** 순서는 `flow`, 구성·관계는 `graph`, 계층은 `layers`, 반복은 `cycle`, 비교는 `two_column`·`table`. 본문 슬라이드의 40% 이상이 시각 자료가 되게 하고, 글머리표 슬라이드를 4장 연속으로 두지 않는다. 계약의 `visuals` 계획을 출발점으로 삼는다.
- **글은 적게.** 글머리표는 한 장에 3~5개, 한 줄에 한 문장. 강사가 말할 내용은 `notes`(발표자 노트)에 쓴다. 모든 내용 슬라이드에 `notes`를 넣는다.
- **코드는 저장소에서 읽는다.** `code` 슬라이드는 `"source": {"path": "...", "start": n, "end": m}`으로 실습 파일의 줄 범위를 가리킨다. 빌더가 파일에서 직접 읽으므로 슬라이드와 실제 코드가 어긋날 수 없다. 한 장에 20줄 안팎, 강조할 줄은 `highlight`로 표시한다. 저장소에 없는 설명용 코드만 `code`에 직접 쓰고 `"illustrative": true`를 붙인다.
- 실습 개발 보고서의 "인용하기 좋은 코드 위치"를 먼저 활용한다.
- 용어는 설계서의 용어 표를 따른다. DESIGN.md의 `rules`를 지킨다.

## 3단계: 빌드 → 검사 → 렌더링 → 고치기

저장소 최상위가 아니라 **하네스 프로젝트 최상위**에서 실행한다.

```bash
python .claude/skills/lecture-pptx/scripts/build_deck.py --theme {theme.json} --slides {slides.json} --out {저장소}/slides/{slug}.pptx --repo-root {저장소}
python .claude/skills/lecture-pptx/scripts/check_deck.py --pptx {저장소}/slides/{slug}.pptx --theme {theme.json} --slides {slides.json} --out {작업 폴더}/03_slides_check.json
python .claude/skills/lecture-pptx/scripts/render_deck.py --pptx {저장소}/slides/{slug}.pptx --out-dir {작업 폴더}/render
```

1. **빌드**: 종료 코드 1은 명세 오류다. 메시지가 가리키는 슬라이드를 고친다. 종료 코드 3은 경고(글 넘침 등)가 있다는 뜻이다.
2. **검사**: `errors`는 반드시 0건으로 만든다. `warnings`는 하나씩 판단한다. 글 넘침 경고는 글자를 줄이는 대신 **내용을 줄이거나 슬라이드를 나눠** 해결한다.
3. **렌더링**: PNG가 나오면 모든 슬라이드를 Read로 직접 열어 본다. 숫자 검사는 겹침, 어색한 줄바꿈, 빈 공간이 너무 큰 슬라이드, 읽기 어려운 대비를 잡지 못한다. 종료 코드 2(렌더링 도구 없음)면 눈으로 확인하지 못했다고 보고서에 적는다.
4. 문제를 slides.json(내용 문제)이나 theme.json(디자인 문제)에서 고치고 1번부터 다시 한다. PPTX를 직접 손보지 않는다. 다음 빌드에서 사라지기 때문이다.

끝나면 원본을 저장소에 넣는다: `{저장소}/slides/src/theme.json`, `{저장소}/slides/src/slides.json`. 작업 폴더의 것과 같은 내용이어야 한다. PPTX는 원본을 복사한 **뒤에** 마지막으로 한 번 더 빌드한다. 대조 스크립트가 slides.json이 PPTX보다 새로우면 "다시 빌드하지 않았다"고 판단하기 때문이다.

## 보고서

`{작업 폴더}/03_slides_report.md`:

```markdown
# 슬라이드 제작 보고
## 테마(DESIGN.md에서 가져온 토큰 / 추정한 토큰 / 표현하지 못한 요구)
## 구성(총 장수, 모듈별 장수, 시각 자료 비율)
## 검사 결과(check_deck 오류·경고와 처리, 렌더링 확인 여부)
## 알려 둘 점(설치가 필요한 폰트, 계약·코드에서 발견한 문제)
```
