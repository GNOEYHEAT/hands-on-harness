"""만들어진 PPTX가 theme.json(DESIGN.md 토큰)을 지키는지 검사한다.

사용법:
    python check_deck.py --pptx deck.pptx --theme theme.json [--slides slides.json] [--out report.json]

검사 항목
  - 슬라이드 크기가 theme과 같은가
  - 모든 폰트·색이 theme에 있는 값인가(임의 색·폰트가 섞이지 않았는가)
  - 도형이 슬라이드 밖으로 나가지 않았는가
  - 글이 상자 높이를 넘치지 않는가(어림 계산), 최소 글자 크기를 지키는가
  - (slides.json을 주면) 시각 자료 비율, 글머리표 슬라이드 연속 수, 발표자 노트 누락

종료 코드: 0 통과(경고는 있을 수 있음), 1 오류 있음.
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deckkit import VISUAL_LAYOUTS, estimate_height_in, load_theme  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Emu  # noqa: E402

EMU_IN = 914400.0


def iter_text_frames(shape):
    if shape.has_text_frame:
        yield shape, shape.text_frame
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                yield None, cell.text_frame


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--theme", required=True)
    ap.add_argument("--slides")
    ap.add_argument("--out")
    args = ap.parse_args()
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")

    theme = load_theme(args.theme)
    prs = Presentation(args.pptx)
    errors, warnings = [], []

    allowed_colors = set(theme["colors"].values()) | {
        v.lstrip("#").upper() for v in theme.get("palette", {}).values()}
    allowed_fonts = set(theme["fonts"].values())
    mono_font = theme["fonts"]["mono"]
    min_size = float(theme["sizes"]["min"]) - 1.0  # 코드 상자는 최소 크기보다 1pt 작게 허용한다
    W, H = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN

    if abs(W - theme["slide"]["width_in"]) > 0.01 or abs(H - theme["slide"]["height_in"]) > 0.01:
        errors.append(f"슬라이드 크기 {W:.2f}x{H:.2f}in가 theme({theme['slide']['width_in']}x"
                      f"{theme['slide']['height_in']}in)과 다르다")

    for idx, slide in enumerate(prs.slides, 1):
        tag = f"슬라이드 {idx}"
        for el in slide._element.iter(qn("a:srgbClr")):
            val = el.get("val", "").upper()
            if val not in allowed_colors:
                errors.append(f"{tag}: theme에 없는 색 #{val}")
        for shape in slide.shapes:
            if shape.left is not None:
                l, t = shape.left / EMU_IN, shape.top / EMU_IN
                r, b = l + shape.width / EMU_IN, t + shape.height / EMU_IN
                if l < -0.02 or t < -0.02 or r > W + 0.02 or b > H + 0.02:
                    errors.append(f"{tag}: 도형 '{shape.name}'이 슬라이드 밖으로 나간다 "
                                  f"({l:.2f},{t:.2f})–({r:.2f},{b:.2f})")
            for owner, tf in iter_text_frames(shape):
                rows, is_mono, sizes = [], False, []
                for para in tf.paragraphs:
                    # 줄바꿈(<a:br/>)은 줄을 나누는 것으로 센다
                    text = "".join(("\n" if el.tag == qn("a:br") else
                                    "".join(t.text or "" for t in el.iter(qn("a:t"))))
                                   for el in para._p if el.tag in (qn("a:r"), qn("a:br")))
                    size = None
                    for run in para.runs:
                        if run.font.name and run.font.name not in allowed_fonts:
                            errors.append(f"{tag}: theme에 없는 폰트 '{run.font.name}' — '{run.text[:20]}'")
                        if run.font.name == mono_font:
                            is_mono = True
                        if run.font.size:
                            size = run.font.size.pt
                            sizes.append(size)
                    if text.strip() and size:
                        mar = para._p.pPr.get("marL") if para._p.pPr is not None else None
                        rows.append((text.replace("\t", " "), (int(mar) / EMU_IN) if mar else 0.0, size))
                if sizes and min(sizes) < min_size:
                    warnings.append(f"{tag}: 글자 크기 {min(sizes):g}pt가 최소 {min_size:g}pt보다 작다 "
                                    f"— '{tf.text[:20]}'")
                if owner is None or not rows:
                    continue
                inner_w = (owner.width - (tf.margin_left or 0) - (tf.margin_right or 0)) / EMU_IN
                inner_h = (owner.height - (tf.margin_top or 0) - (tf.margin_bottom or 0)) / EMU_IN
                spacing = tf.paragraphs[0].line_spacing or 1.2
                # 한국어 낱말 단위 줄바꿈(lang=ko-KR, eaLnBrk=0)이면 낱말 단위로 어림한다
                pp = tf.paragraphs[0]._p.pPr
                ww = pp is not None and pp.get("eaLnBrk") == "0"
                # 빌더가 미리 줄을 나눈 글(<a:br/>, style.manual_wrap)은 빌더와 같은 줄 나누기 어림으로 센다
                has_br = any(el.tag == qn("a:br") for p_ in tf.paragraphs for el in p_._p)
                need = estimate_height_in(rows, inner_w, rows[0][2], float(spacing), is_mono,
                                          word_wrap=ww and not is_mono, manual=has_br and not is_mono)
                if need > inner_h * 1.08 + 0.05:
                    warnings.append(f"{tag}: 글이 상자를 넘칠 수 있다(필요 {need:.2f}in > 상자 {inner_h:.2f}in) "
                                    f"— '{tf.text[:24]}'")

    stats = {"slides": len(prs.slides)}
    if args.slides:
        spec = json.loads(Path(args.slides).read_text(encoding="utf-8"))
        slides = spec.get("slides", [])
        if len(slides) != len(prs.slides):
            errors.append(f"slides.json은 {len(slides)}장인데 PPTX는 {len(prs.slides)}장이다. 다시 빌드한다")
        body = [s for s in slides if s.get("layout") not in ("title", "section", "closing", "agenda")]
        visual = [s for s in body if s.get("layout") in VISUAL_LAYOUTS]
        ratio = len(visual) / len(body) if body else 0.0
        stats.update(body=len(body), visual=len(visual), visual_ratio=round(ratio, 2))
        if body and ratio < 0.4:
            warnings.append(f"본문 {len(body)}장 중 시각 자료(다이어그램·코드·표 등)가 {len(visual)}장뿐이다"
                            f"(비율 {ratio:.0%}). 글머리표 슬라이드를 다이어그램으로 바꿀 수 있는지 검토한다")
        streak = 0
        for i, s in enumerate(slides, 1):
            streak = streak + 1 if s.get("layout") == "bullets" else 0
            if streak == 4:
                warnings.append(f"슬라이드 {i}: 글머리표 슬라이드가 4장 연속이다")
        # image 슬라이드: 그림이 실제로 들어갔는지, 화면 글자가 읽히는 배율인지(원본 14px 글자 ≥ 약 7pt)
        for i, s in enumerate(slides, 1):
            if s.get("layout") != "image" or i > len(prs.slides):
                continue
            pics = [sh for sh in prs.slides[i - 1].shapes if sh.shape_type == 13]
            if not pics:
                errors.append(f"슬라이드 {i}: image 레이아웃인데 그림이 없다")
                continue
            pic = pics[0]
            px_w, _ = pic.image.size
            vis_px = px_w * (1 - pic.crop_left - pic.crop_right)
            in_per_px = (pic.width / EMU_IN) / vis_px if vis_px else 0
            if in_per_px * 14 * 72 < 7:
                warnings.append(f"슬라이드 {i}: 스크린샷 글자가 너무 작다(원본 14px → {in_per_px * 14 * 72:.1f}pt). "
                                "crop으로 필요한 부분만 잘라 키운다")
        missing = [i for i, s in enumerate(slides, 1)
                   if not s.get("notes") and s.get("layout") not in ("section", "closing")]
        if missing:
            warnings.append(f"발표자 노트가 없는 슬라이드: {missing}")

    report = {"ok": not errors, "stats": stats, "errors": errors, "warnings": warnings}
    out = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(out, encoding="utf-8")
    print(out)
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
