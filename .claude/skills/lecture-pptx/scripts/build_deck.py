"""slides.json + theme.json → PPTX.

사용법:
    python build_deck.py --theme theme.json --slides slides.json --out deck.pptx [--repo-root 강의저장소]

--repo-root를 주면 code 슬라이드의 source(path, start, end)를 저장소 파일에서 직접 읽는다.
슬라이드의 코드가 실제 파일과 달라질 수 없게 하려는 장치다.

종료 코드: 0 성공, 1 명세 오류, 3 성공했지만 경고 있음(글 넘침 등).
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deckkit import Deck, SpecError, load_theme  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--theme", required=True)
    ap.add_argument("--slides", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--repo-root")
    args = ap.parse_args()
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    try:
        theme = load_theme(args.theme)
        spec = json.loads(Path(args.slides).read_text(encoding="utf-8"))
        deck = Deck(theme, repo_root=args.repo_root).build(spec)
        deck.save(args.out)
    except (SpecError, json.JSONDecodeError, KeyError) as exc:
        print(f"[오류] {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    print(f"[완료] {args.out} — 슬라이드 {len(spec['slides'])}장")
    for w in deck.warnings:
        print(f"[경고] {w}")
    return 3 if deck.warnings else 0


if __name__ == "__main__":
    sys.exit(main())
