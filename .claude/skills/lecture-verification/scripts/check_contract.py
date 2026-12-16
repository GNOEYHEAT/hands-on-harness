"""강의 계약(contract.json)과 저장소(README, 실습 디렉터리, slides.json, PPTX)가 서로 맞는지 대조한다.

사용법:
    python check_contract.py --contract _workspace/slug/01_designer_contract.json --repo lectures/slug [--out report.json]

"파일이 있는가"만 보지 않고 양쪽 내용을 대조한다. 예: 계약의 실행 명령이 README에 글자 그대로 있는가,
슬라이드의 실습 명령이 계약의 명령과 같은가.

종료 코드: 0 오류 없음, 1 오류 있음.
"""
import argparse
import json
import re
import sys
from pathlib import Path

SKIP_DIRS = {".git", ".venv", "venv", "node_modules", ".next", "__pycache__", ".pytest_cache", "dist", "build",
             "target", ".idea", ".vscode"}
SECRET_PATTERNS = [
    (r"sk-[A-Za-z0-9_\-]{20,}", "API 키로 보이는 문자열(sk-…)"),
    (r"AKIA[0-9A-Z]{16}", "AWS 액세스 키"),
    (r"-----BEGIN [A-Z ]*PRIVATE KEY-----", "개인 키"),
    (r"ghp_[A-Za-z0-9]{30,}", "GitHub 토큰"),
    (r"xox[baprs]-[A-Za-z0-9\-]{10,}", "Slack 토큰"),
]
TEXT_EXT = {".md", ".py", ".js", ".ts", ".json", ".yaml", ".yml", ".toml", ".txt", ".sh", ".env",
            ".cfg", ".ini", ".java", ".go", ".rs", ".html", ".css", ".sql", ".ipynb", ".tf", ".ps1"}


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--contract", required=True)
    ap.add_argument("--repo", required=True)
    ap.add_argument("--out")
    args = ap.parse_args()
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")

    repo = Path(args.repo)
    errors, warnings = [], []
    E, Wn = errors.append, warnings.append
    c = json.loads(Path(args.contract).read_text(encoding="utf-8"))

    # ---- 1. 계약 자체의 정합성
    for key in ("slug", "title", "audience", "duration_min", "objectives", "environment", "modules", "labs"):
        if key not in c:
            E(f"계약: 필수 항목 '{key}'가 없다")
    if not re.fullmatch(r"hands-on-[a-z0-9]+(?:-[a-z0-9]+)*", str(c.get("slug", ""))):
        E(f"계약: slug '{c.get('slug')}'가 규칙에 맞지 않는다. 'hands-on-'으로 시작하고 "
          "그 뒤는 영문 소문자·숫자·하이픈이어야 한다(예: hands-on-fastapi-basics)")
    elif repo.resolve().name != c["slug"]:
        Wn(f"저장소 폴더 이름 '{repo.resolve().name}'이 계약의 slug '{c['slug']}'와 다르다")
    modules = {m["id"]: m for m in c.get("modules", [])}
    labs = {l["id"]: l for l in c.get("labs", [])}
    total = sum(int(m.get("minutes", 0)) for m in modules.values())
    if c.get("duration_min") and total > int(c["duration_min"]):
        E(f"계약: 모듈 시간 합계 {total}분이 전체 {c['duration_min']}분을 넘는다")
    for lab in labs.values():
        if lab.get("module") not in modules:
            E(f"계약: 실습 {lab['id']}의 module '{lab.get('module')}'이 모듈 목록에 없다")
        elif lab["id"] not in modules[lab["module"]].get("labs", []):
            E(f"계약: 모듈 {lab['module']}의 labs에 {lab['id']}가 없다")
        for key in ("dir", "run", "verify", "expected"):
            if not lab.get(key):
                E(f"계약: 실습 {lab['id']}에 '{key}'가 비어 있다")
    for m in modules.values():
        for lid in m.get("labs", []):
            if lid not in labs:
                E(f"계약: 모듈 {m['id']}가 가리키는 실습 {lid}가 없다")

    # ---- 2. 실습 디렉터리
    for lab in labs.values():
        d = repo / lab.get("dir", "")
        if not d.is_dir() or not any(d.iterdir()):
            E(f"실습 {lab['id']}: 디렉터리 '{lab.get('dir')}'가 없거나 비어 있다")

    # ---- 3. README
    readme_path = repo / "README.md"
    readme = readme_path.read_text(encoding="utf-8") if readme_path.is_file() else ""
    if not readme:
        E("README.md가 없다")
    else:
        rn = norm(readme)
        for m in modules.values():
            if norm(m["title"]) not in rn:
                E(f"README: 모듈 {m['id']} 제목 '{m['title']}'이 없다")
        for lab in labs.values():
            if norm(lab["title"]) not in rn:
                E(f"README: 실습 {lab['id']} 제목 '{lab['title']}'이 없다")
            if lab.get("dir") and lab["dir"] not in readme:
                E(f"README: 실습 {lab['id']} 경로 '{lab['dir']}'가 없다")
            for cmd in lab.get("run", []):
                if norm(cmd) not in rn:
                    E(f"README: 실습 {lab['id']} 실행 명령이 글자 그대로 없다: {cmd}")
        for cmd in c.get("environment", {}).get("setup", []):
            if norm(cmd) not in rn:
                E(f"README: 환경 준비 명령이 글자 그대로 없다: {cmd}")
        for obj in c.get("objectives", []):
            # README는 존댓말로 쓰므로 문장 끝(~한다 → ~합니다)은 달라도 된다. 끝 4글자를 뺀 나머지를 대조한다.
            if norm(obj) not in rn and norm(obj)[:-4] not in rn:
                Wn(f"README: 학습 목표 문장이 계약과 다르다: '{obj}'")
        # 상대 링크와 경로 표기가 실제 파일을 가리키는가
        for target in re.findall(r"\]\(([^)\s]+)\)", readme):
            if re.match(r"^(https?:|mailto:|#)", target):
                continue
            path = target.split("#")[0]
            if path and not (repo / path).exists():
                E(f"README: 링크가 없는 파일을 가리킨다: {target}")
        tops = {p.name for p in repo.iterdir() if p.name not in SKIP_DIRS}
        for token in set(re.findall(r"`([^`\n]+)`", readme)):
            token = token.strip()
            m = re.match(r"^([\w.\-]+(?:/[\w.\-]+)+)/?(?::\d+(?:-\d+)?)?$", token)
            if m and m.group(1).split("/")[0] in tops and not (repo / m.group(1)).exists():
                E(f"README: 본문의 경로 `{token}`가 저장소에 없다")

    # ---- 4. 슬라이드
    # 계약에 decks가 있으면 덱마다 자기 원본·PPTX·모듈·실습만 대조한다. 없으면 덱 하나(slides/src/slides.json).
    def check_deck(src, pptx_files, modules, labs, tag=""):
        if not pptx_files:
            E(f"{tag}slides/ 아래에 PPTX가 없다")
        if not src.is_file():
            E(f"{tag}{src.relative_to(repo).as_posix()}이 없다(PPTX를 다시 만들 원본)")
            return
        slides = json.loads(src.read_text(encoding="utf-8")).get("slides", [])
        if pptx_files and src.stat().st_mtime > pptx_files[0].stat().st_mtime + 2:
            E(f"{tag}slides.json이 PPTX보다 나중에 바뀌었다. 다시 빌드한다")
        seen_modules = {s.get("module") for s in slides}
        sections = {s.get("module"): s for s in slides if s.get("layout") == "section"}
        for m in modules.values():
            if m["id"] not in seen_modules:
                E(f"{tag}슬라이드: 모듈 {m['id']}({m['title']})를 다루는 슬라이드가 없다")
            elif m["id"] not in sections:
                Wn(f"{tag}슬라이드: 모듈 {m['id']}의 section 슬라이드가 없다")
            elif norm(sections[m["id"]].get("title", "")) != norm(m["title"]):
                E(f"{tag}슬라이드: 모듈 {m['id']} 섹션 제목 '{sections[m['id']].get('title')}'이 "
                  f"계약의 '{m['title']}'과 다르다")
        handson = {s.get("lab_id"): (i, s) for i, s in enumerate(slides, 1) if s.get("layout") == "handson"}
        for lab in labs.values():
            if lab["id"] not in handson:
                E(f"{tag}슬라이드: 실습 {lab['id']}({lab['title']})의 handson 슬라이드가 없다")
                continue
            i, s = handson[lab["id"]]
            if s.get("path") != lab.get("dir"):
                E(f"{tag}슬라이드 {i}: 실습 경로 '{s.get('path')}'가 계약의 '{lab.get('dir')}'와 다르다")
            cmds = s.get("command") or []
            cmds = [cmds] if isinstance(cmds, str) else cmds
            allowed = {norm(x) for x in lab.get("run", []) + lab.get("verify", [])}
            for cmd in cmds:
                if norm(cmd) not in allowed:
                    E(f"{tag}슬라이드 {i}: 실습 명령이 계약에 없다: {cmd}")
            if s.get("minutes") and int(s["minutes"]) != int(lab.get("minutes", s["minutes"])):
                Wn(f"{tag}슬라이드 {i}: 실습 시간 {s['minutes']}분이 계약의 {lab.get('minutes')}분과 다르다")
        for i, s in enumerate(slides, 1):
            if s.get("layout") == "handson" and s.get("lab_id") not in labs:
                E(f"{tag}슬라이드 {i}: 계약에 없는 실습 '{s.get('lab_id')}'")
            if s.get("layout") == "code":
                if s.get("source"):
                    if not (repo / s["source"].get("path", "")).is_file():
                        E(f"{tag}슬라이드 {i}: 코드 원본 파일이 없다: {s['source'].get('path')}")
                elif not s.get("illustrative"):
                    Wn(f"{tag}슬라이드 {i}: 코드를 직접 적었다. 저장소 파일이면 source로 바꾸고, "
                       "설명용이면 illustrative: true를 붙인다")
        agenda = next((s for s in slides if s.get("layout") == "agenda"), None)
        if agenda:
            titles = [norm(x if isinstance(x, str) else x.get("title", "")) for x in agenda.get("items", [])]
            for m in modules.values():
                if norm(m["title"]) not in titles:
                    Wn(f"{tag}슬라이드: 목차에 모듈 '{m['title']}'이 계약과 같은 제목으로 없다")

    decks = c.get("decks") or []
    if decks:
        for d in decks:
            tag = f"[덱 {d.get('track') or d.get('file')}] "
            pptx = repo / d.get("file", "")
            check_deck(repo / d.get("src", ""), [pptx] if pptx.is_file() else [],
                       {k: v for k, v in modules.items() if k in d.get("modules", [])},
                       {k: v for k, v in labs.items() if k in d.get("labs", [])}, tag)
        covered_m = {x for d in decks for x in d.get("modules", [])}
        covered_l = {x for d in decks for x in d.get("labs", [])}
        for mid in modules.keys() - covered_m:
            E(f"계약: 모듈 {mid}가 어느 덱(decks)에도 속하지 않는다")
        for lid in labs.keys() - covered_l:
            E(f"계약: 실습 {lid}가 어느 덱(decks)에도 속하지 않는다")
    else:
        check_deck(repo / "slides" / "src" / "slides.json",
                   list((repo / "slides").glob("*.pptx")) if (repo / "slides").is_dir() else [],
                   modules, labs)

    # ---- 5. 저장소 위생
    if not (repo / ".gitignore").is_file():
        E(".gitignore가 없다")
    for bad in (".env",):
        if (repo / bad).exists():
            E(f"'{bad}' 파일이 저장소에 있다. 예시는 .env.example로 두고 실제 값은 넣지 않는다")
    for path in repo.rglob("*"):
        if path.is_dir() or any(part in SKIP_DIRS for part in path.relative_to(repo).parts):
            continue
        if path.suffix.lower() not in TEXT_EXT or path.stat().st_size > 1_000_000:
            continue
        try:
            body = path.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        for pat, label in SECRET_PATTERNS:
            if re.search(pat, body):
                E(f"비밀 값 의심: {path.relative_to(repo).as_posix()} — {label}")

    report = {"ok": not errors, "errors": errors, "warnings": warnings,
              "counts": {"modules": len(modules), "labs": len(labs)}}
    out = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(out, encoding="utf-8")
    print(out)
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
