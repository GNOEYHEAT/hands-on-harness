"""deckkit — theme.json(DESIGN.md에서 뽑은 디자인 토큰)과 slides.json(슬라이드 명세)으로 PPTX를 만든다.

색·폰트·크기는 모두 theme에서만 읽는다. 레이아웃 함수 안에 색상 값이나 폰트 이름을 직접 쓰지 않는다.
그래야 DESIGN.md가 바뀌어도 theme.json만 다시 만들면 덱 전체가 따라온다.

좌표 단위는 모두 인치(float)다.
"""
from __future__ import annotations

import copy
import json
import math
import re
import textwrap
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

REQUIRED_COLORS = [
    "background", "surface", "text", "muted", "primary", "secondary",
    "accent", "border", "on_primary", "code_bg", "code_text",
]
REQUIRED_FONTS = ["heading", "body", "mono"]
DEFAULT_SIZES = {
    "title": 40, "section": 44, "heading": 28, "subheading": 20,
    "body": 18, "small": 14, "caption": 12, "code": 14, "min": 11,
}
DEFAULT_STYLE = {
    "corner_radius_in": 0.08,   # 모서리 반지름(인치). 0이면 직각
    "line_width_pt": 1.25,
    "title_accent": "bar-left",  # bar-left | underline | none
    "section_background": "primary",  # 섹션 슬라이드 배경에 쓸 색 토큰
    "title_background": "background",
    "section_text": "on_primary",     # 섹션 슬라이드 글자색 토큰
    "title_text": None,               # 표지 글자색 토큰. None이면 배경에 따라 text 또는 on_primary
    "title_align": "left",            # left | center (제목과 표지·섹션 정렬)
    "callout_bar": True,              # 강조 상자 왼쪽 색 막대
    "column_bar": True,               # two_column 상자 위쪽 색 막대(끄면 제목 색만으로 두 열을 구분)
    "image_border": False,            # image 레이아웃 그림 둘레에 border 색 hairline을 그릴지
    "highlight_color": "primary",     # image.highlights 테두리 색 토큰
    "manual_wrap": False,             # 띄어쓰기에서만 줄을 바꾸도록 미리 나눈다(하이픈 식별자·조사 분리 방지)
    "word_wrap_korean": False,        # 한글을 낱말 단위로 줄바꿈(eaLnBrk=0). 끄면 글자 단위
    "line_spacing": 1.2,
    "heading_line_spacing": None,     # 제목용 줄 간격. None이면 line_spacing
    "heading_tracking_pt": 0,         # 제목 자간(pt). 음수면 좁힌다
}
VISUAL_LAYOUTS = {
    "flow", "layers", "cycle", "timeline", "graph", "code", "table",
    "image", "cards", "handson", "two_column",
}
HEX = re.compile(r"^#?[0-9A-Fa-f]{6}$")


class SpecError(ValueError):
    """slides.json 또는 theme.json이 규칙에 맞지 않을 때 던진다."""


def load_theme(path) -> dict:
    theme = json.loads(Path(path).read_text(encoding="utf-8"))
    colors = theme.get("colors", {})
    missing = [k for k in REQUIRED_COLORS if k not in colors]
    if missing:
        raise SpecError(f"theme.colors에 빠진 토큰: {missing}")
    for name, value in list(colors.items()):
        if not isinstance(value, str) or not HEX.match(value):
            raise SpecError(f"theme.colors.{name} 값이 6자리 hex가 아니다: {value!r}")
        colors[name] = value.lstrip("#").upper()
    fonts = theme.get("fonts", {})
    missing = [k for k in REQUIRED_FONTS if not fonts.get(k)]
    if missing:
        raise SpecError(f"theme.fonts에 빠진 토큰: {missing}")
    theme["sizes"] = {**DEFAULT_SIZES, **theme.get("sizes", {})}
    theme["style"] = {**DEFAULT_STYLE, **theme.get("style", {})}
    slide = {"width_in": 13.333, "height_in": 7.5, "margin_in": 0.6}
    slide.update(theme.get("slide", {}))
    theme["slide"] = slide
    theme.setdefault("footer", {})
    return theme


def char_em(ch: str, mono: bool = False) -> float:
    """글자 하나의 폭을 em 단위로 어림한다. 한글·한자·전각 문자는 1em으로 본다."""
    code = ord(ch)
    if code >= 0x1100 and (
        0x1100 <= code <= 0x11FF or 0x2E80 <= code <= 0xA4CF or 0xAC00 <= code <= 0xD7A3
        or 0xF900 <= code <= 0xFAFF or 0xFE30 <= code <= 0xFE4F or 0xFF00 <= code <= 0xFF60
        or 0xFFE0 <= code <= 0xFFE6
    ):
        return 1.0
    if mono:
        return 0.6
    if ch == " ":
        return 0.3
    if ch.isupper() or ch.isdigit():
        return 0.62
    return 0.52


def text_em(text: str, mono: bool = False) -> float:
    return sum(char_em(c, mono) for c in text)


def count_lines(text: str, usable_em: float, mono: bool = False, word_wrap: bool = False,
                manual: bool = False) -> int:
    """한 줄(개행 없음)이 몇 줄로 그려질지 어림한다.

    word_wrap이면 띄어쓰기 단위로 줄을 바꾼다고 보고(한글 낱말 단위 줄바꿈), 아니면 글자 단위로 본다.
    한 줄보다 긴 낱말은 글자 단위로 끊긴다고 본다.
    """
    if manual and not mono:
        return len(prewrap(text, usable_em))
    if not word_wrap:
        return max(1, math.ceil(text_em(text, mono) / usable_em))
    lines, cur = 1, 0.0
    space = char_em(" ", mono)
    for word in text.split(" "):
        w = text_em(word, mono)
        if w > usable_em:  # 긴 낱말: 남은 자리부터 글자 단위로 채운다
            total = cur + (space if cur else 0) + w
            lines += math.ceil(total / usable_em) - 1
            cur = total - (math.ceil(total / usable_em) - 1) * usable_em
            continue
        need = w if cur == 0 else cur + space + w
        if need <= usable_em:
            cur = need
        else:
            lines += 1
            cur = w
    return lines


KEEP_WITH_NEXT = {"PART", "SESSION", "실습", "adk", "npm"}  # 'adk run', 'npm run' 같은 명령 이름도 묶는다


def wrap_em(text: str) -> float:
    """미리 줄을 나눌 때 쓰는 폭 어림. 한글은 실제 렌더링 폭(약 0.92em)에 맞춘다.

    text_em(한글 1em)은 넘침 경고용 보수 어림이라 그대로 두고, 줄 나누기에만 이 값을 쓴다.
    """
    # Pretendard 렌더링으로 잰 값: 한글 약 0.92em, 라틴·숫자는 char_em의 약 0.9배(넉넉히)
    return sum(0.92 if char_em(c) == 1.0 else char_em(c) * 0.9 for c in text)


def wrap_lines(text: str, usable_em: float) -> list[str]:
    """띄어쓰기에서만 줄을 바꾸도록 미리 줄을 나눈다(style.manual_wrap).

    - 하이픈이 든 식별자(gemini-3.5-flash-lite, --mock)나 'DOC_AGENT_MODEL과'처럼 띄어쓰기 없는
      덩어리는 쪼개지 않는다. 글자는 그대로 두므로 복사해도 같은 글자다.
    - 'PART 3', 'SESSION 2', '세 곳'처럼 앞말과 붙어 다녀야 하는 짧은 낱말은 한 덩어리로 묶는다.
    - 마지막 줄에 덩어리 하나만 남으면 앞 줄의 마지막 덩어리를 내려 보낸다.
    """
    words = [w for w in text.split(" ")]
    units: list[str] = []
    i = 0
    while i < len(words):
        u = words[i]
        while i + 1 < len(words) and (
                u.split(" ")[-1] in KEEP_WITH_NEXT or len(u.split(" ")[-1]) == 1
                # 'TODO 3곳', 'Tool 1~3개'처럼 영문 낱말 뒤의 숫자는 떼지 않는다
                or (u.split(" ")[-1].isascii() and u.split(" ")[-1].isalpha() and words[i + 1][:1].isdigit())):
            i += 1
            u = f"{u} {words[i]}"
        units.append(u)
        i += 1
    space = char_em(" ")
    lines: list[list[str]] = [[]]
    cur = 0.0
    for u in units:
        w = wrap_em(u)
        need = w if not lines[-1] else cur + space + w
        if lines[-1] and need > usable_em:
            lines.append([u])
            cur = w
        else:
            lines[-1].append(u)
            cur = need
    short_tail = len(lines[-1]) == 1 or wrap_em(" ".join(lines[-1])) < usable_em * 0.2
    if len(lines) >= 2 and short_tail and len(lines[-2]) >= 3:
        moved = lines[-2].pop()
        if wrap_em(" ".join([moved] + lines[-1])) <= usable_em:
            lines[-1].insert(0, moved)
        else:
            lines[-2].append(moved)
    return [" ".join(l) for l in lines]


def prewrap(raw: str, full_em: float) -> list[str]:
    """한 줄에 들어가면 그대로 두고, 넘치면 상자보다 조금 좁게(0.96) 띄어쓰기에서만 나눈다."""
    if wrap_em(raw) <= full_em:
        return [raw]
    return wrap_lines(raw, full_em * 0.95)


def split_breaks(p_el):
    """문단 안 run의 줄바꿈 문자를 <a:br/>로 바꾼다(줄바꿈을 PowerPoint 표준 방식으로 저장)."""
    for r in list(p_el.findall(qn("a:r"))):
        t = r.find(qn("a:t"))
        if t is None or not t.text or "\n" not in t.text:
            continue
        parts = t.text.split("\n")
        t.text = parts[0]
        anchor = r
        rpr = r.find(qn("a:rPr"))
        for part in parts[1:]:
            br = p_el.makeelement(qn("a:br"), {})
            if rpr is not None:
                br.append(copy.deepcopy(rpr))
            anchor.addnext(br)
            nr = copy.deepcopy(r)
            nr.find(qn("a:t")).text = part
            br.addnext(nr)
            anchor = nr


def estimate_height_in(paras, width_in: float, size_pt: float, line_spacing: float = 1.2,
                       mono: bool = False, para_gap_pt: float = 0.0, word_wrap: bool = False,
                       manual: bool = False) -> float:
    """문단 목록이 주어진 폭에서 차지할 높이를 인치로 어림한다.

    paras: [(text, indent_in, size_pt 또는 None)]
    """
    total_pt = 0.0
    for text, indent_in, own_size in paras:
        size = own_size or size_pt
        usable_pt = max((width_in - indent_in) * 72.0, size)
        lines = 0
        for raw in (text.split("\n") or [""]):
            lines += count_lines(raw, usable_pt / size, mono, word_wrap, manual)
        total_pt += lines * size * line_spacing + para_gap_pt
    return total_pt / 72.0


class Deck:
    def __init__(self, theme: dict, repo_root=None):
        self.t = theme
        self.c = theme["colors"]
        self.f = theme["fonts"]
        self.s = theme["sizes"]
        self.st = theme["style"]
        self.repo_root = Path(repo_root) if repo_root else None
        self.W = float(theme["slide"]["width_in"])
        self.H = float(theme["slide"]["height_in"])
        self.M = float(theme["slide"]["margin_in"])
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.W)
        self.prs.slide_height = Inches(self.H)
        self.blank = self.prs.slide_layouts[6]
        self.warnings: list[str] = []
        self.meta: dict = {}
        self._n = 0
        self._cur = ""

    # ------------------------------------------------------------------ 기본 도구
    def rgb(self, token: str) -> RGBColor:
        """색 토큰 이름을 RGB로 바꾼다. theme에 없는 이름은 오류로 처리해 임의 색이 섞이지 않게 한다."""
        if token in self.c:
            return RGBColor.from_string(self.c[token])
        palette = self.t.get("palette", {})
        if token in palette:
            return RGBColor.from_string(palette[token].lstrip("#").upper())
        raise SpecError(f"{self._cur}: theme에 없는 색 토큰 '{token}'")

    def warn(self, msg: str):
        self.warnings.append(f"{self._cur}: {msg}")

    def _font(self, run, role: str):
        """폰트 역할(heading·body·mono)을 run에 입힌다.

        fonts.{role}_ea가 있으면 한글 등 동아시아 글자에는 그 폰트를 쓴다. 디자인 가이드의 폰트가
        라틴 전용일 때 한글이 임의의 대체 폰트로 그려지는 것을 막는다.
        """
        font_name = self.f[role]
        run.font.name = font_name
        rpr = run._r.get_or_add_rPr()
        if self.st.get("word_wrap_korean"):
            # PowerPoint는 언어가 한국어인 글자에만 '한글 낱말 단위 줄바꿈'을 적용한다
            rpr.set("lang", "ko-KR")
            rpr.set("altLang", "en-US")
        for tag in ("a:ea", "a:cs"):
            for old in rpr.findall(qn(tag)):
                rpr.remove(old)
        latin = rpr.find(qn("a:latin"))
        anchor = latin
        for tag in ("a:ea", "a:cs"):
            el = copy.deepcopy(latin)
            el.tag = qn(tag)
            if tag == "a:ea" and self.f.get(f"{role}_ea"):
                el.set("typeface", self.f[f"{role}_ea"])
            anchor.addnext(el)
            anchor = el
        tracking = float(self.st.get("heading_tracking_pt") or 0)
        if role == "heading" and tracking:
            rpr.set("spc", str(int(round(tracking * 100))))

    def text(self, slide, x, y, w, h, paras, size=None, color="text", font="body", bold=False,
             align="left", anchor="top", fit=True, min_size=None, mono=False, line_spacing=None,
             para_gap_pt=0.0, name=None, est_width=1.0):
        """텍스트 상자를 만든다. paras는 문자열 또는 dict(text, level, bold, color, size, bullet, runs) 목록이다.

        fit이 참이면 상자 높이에 맞을 때까지 글자 크기를 줄이고, 최소 크기에서도 넘치면 경고를 남긴다.
        """
        if isinstance(paras, (str, dict)):
            paras = [paras]
        norm = []
        for p in paras:
            if isinstance(p, str):
                p = {"text": p}
            norm.append(p)
        size = float(size or self.s["body"])
        min_size = float(min_size or self.s["min"])
        ls = line_spacing or (font == "heading" and self.st.get("heading_line_spacing"))
        ls = ls or self.st["line_spacing"]
        pad_x, pad_y = 0.08, 0.04
        inner_w, inner_h = max(w - 2 * pad_x, 0.2), max(h - 2 * pad_y, 0.1)

        def indent_of(p, sz):
            if p.get("bullet") is None and p.get("level") is None:
                return 0.0
            return (sz * 1.25 / 72.0) * (1 + int(p.get("level", 0)))

        def needed(scale):
            rows = []
            for p in norm:
                sz = (p.get("size") or size) * scale
                txt = p.get("text") if "runs" not in p else "".join(r["text"] for r in p["runs"])
                rows.append((txt or "", indent_of(p, sz), sz))
            # 미리 줄을 나눌 때는 줄 높이가 어림보다 조금 크게 그려져 12% 여유를 둔다
            safety = 1.12 if self.st.get("manual_wrap") and not mono else 1.0
            return safety * estimate_height_in(rows, inner_w * est_width, size * scale, ls, mono, para_gap_pt * scale,
                                      word_wrap=bool(self.st.get("word_wrap_korean")) and not mono,
                                      manual=bool(self.st.get("manual_wrap")) and not mono)

        scale = 1.0
        if fit:
            while needed(scale) > inner_h and size * scale > min_size:
                scale = max(min_size / size, scale - 0.04)
            if needed(scale) > inner_h * 1.02:
                preview = (norm[0].get("text") or "")[:24]
                self.warn(f"글이 상자를 넘친다(최소 {min_size:g}pt에서도). 내용을 줄이거나 슬라이드를 나눈다: '{preview}…'")

        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(pad_x)
        tf.margin_top = tf.margin_bottom = Inches(pad_y)
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                              "bottom": MSO_ANCHOR.BOTTOM}[anchor]
        for i, p in enumerate(norm):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if self.st.get("word_wrap_korean"):
                # 한글을 글자 단위가 아니라 낱말(띄어쓰기) 단위로 줄바꿈한다
                para._p.get_or_add_pPr().set("eaLnBrk", "0")
            para.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                              "right": PP_ALIGN.RIGHT}[p.get("align", align)]
            para.line_spacing = ls
            if para_gap_pt:
                para.space_after = Pt(para_gap_pt * scale)
            sz = (p.get("size") or size) * scale
            ind = indent_of(p, sz)
            runs = p.get("runs") or [{"text": p.get("text", "")}]
            if ind:
                ppr = para._p.get_or_add_pPr()
                ppr.set("marL", str(int(Inches(ind))))
                ppr.set("indent", str(-int(Inches(sz * 1.25 / 72.0))))
                bullet = p.get("bullet")
                if bullet is None:
                    bullet = "•" if int(p.get("level", 0)) == 0 else "–"
                runs = [{"text": f"{bullet}\t", "color": p.get("bullet_color", "primary")}] + runs
                tabs = ppr.makeelement(qn("a:tabLst"), {})
                tab = tabs.makeelement(qn("a:tab"), {"pos": str(int(Inches(ind))), "algn": "l"})
                tabs.append(tab)
                ppr.append(tabs)
            wrap_ok = (self.st.get("manual_wrap") and not mono and font != "mono"
                       and "runs" not in p and p.get("font", font) != "mono")
            for r in runs:
                run = para.add_run()
                txt = r.get("text", "")
                if wrap_ok and r is runs[-1]:
                    # 넘치는 줄만 상자보다 조금 좁게 미리 나눠 PowerPoint가 하이픈에서 다시 끊지 않게 한다
                    usable = max((inner_w - ind) * 72.0 / sz, 1.0)
                    txt = "\n".join(l for raw in txt.split("\n") for l in prewrap(raw, usable))
                run.text = txt
                run.font.size = Pt(round(sz * 2) / 2)
                run.font.bold = bool(r.get("bold", p.get("bold", bold)))
                self._font(run, r.get("font", p.get("font", font)))
                run.font.color.rgb = self.rgb(r.get("color", p.get("color", color)))
            if wrap_ok:
                split_breaks(para._p)
        return tb

    def box(self, slide, x, y, w, h, fill="surface", line="border", shape="box", text=None,
            text_color="text", size=None, bold=False, font="body", dash=False, line_width=None,
            align="center", name=None):
        kind = {
            "box": MSO_SHAPE.ROUNDED_RECTANGLE, "rect": MSO_SHAPE.RECTANGLE,
            "pill": MSO_SHAPE.ROUNDED_RECTANGLE, "db": MSO_SHAPE.CAN, "hex": MSO_SHAPE.HEXAGON,
            "oval": MSO_SHAPE.OVAL, "diamond": MSO_SHAPE.DIAMOND, "doc": MSO_SHAPE.FLOWCHART_DOCUMENT,
        }.get(shape)
        if kind is None:
            raise SpecError(f"{self._cur}: 알 수 없는 도형 '{shape}'")
        shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        if name:
            shp.name = name
        if shape in ("box", "pill"):
            # 조정값은 짧은 변 대비 비율이다. 반지름을 인치로 고정해야 큰 상자의 모서리가 과하게 둥글어지지 않는다.
            radius = 0.5 if shape == "pill" else float(self.st["corner_radius_in"]) / max(min(w, h), 0.01)
            shp.adjustments[0] = max(0.0, min(0.5, radius))
        shp.shadow.inherit = False
        if fill:
            shp.fill.solid()
            shp.fill.fore_color.rgb = self.rgb(fill)
        else:
            shp.fill.background()
        if line:
            shp.line.color.rgb = self.rgb(line)
            shp.line.width = Pt(line_width or self.st["line_width_pt"])
            if dash:
                shp.line.dash_style = MSO_LINE.DASH
        else:
            shp.line.fill.background()
        if text is not None:
            self.text(slide, x, y, w, h, text, size=size or self.s["small"], color=text_color,
                      bold=bold, font=font, align=align, anchor="middle")
        return shp

    def line(self, slide, x1, y1, x2, y2, color="muted", width=None, arrow=True, both=False,
             dash=False):
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                          Inches(x2), Inches(y2))
        conn.line.color.rgb = self.rgb(color)
        conn.line.width = Pt(width or self.st["line_width_pt"] * 1.4)
        if dash:
            conn.line.dash_style = MSO_LINE.DASH
        ln = conn.line._get_or_add_ln()
        if arrow:
            ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
        if both:
            ln.insert(len(ln) - 1 if arrow else len(ln),
                      ln.makeelement(qn("a:headEnd"), {"type": "triangle", "w": "med", "len": "med"}))
        return conn

    @staticmethod
    def _edge_point(cx, cy, w, h, tx, ty):
        """상자 중심에서 목표점으로 향하는 선이 상자 테두리와 만나는 점."""
        dx, dy = tx - cx, ty - cy
        if dx == 0 and dy == 0:
            return cx, cy
        sx = (w / 2) / abs(dx) if dx else float("inf")
        sy = (h / 2) / abs(dy) if dy else float("inf")
        s = min(sx, sy)
        return cx + dx * s, cy + dy * s

    def connect(self, slide, a, b, label=None, gap=0.06, **kw):
        """a, b는 (x, y, w, h) 상자다. 두 상자의 테두리 사이를 화살표로 잇는다."""
        acx, acy = a[0] + a[2] / 2, a[1] + a[3] / 2
        bcx, bcy = b[0] + b[2] / 2, b[1] + b[3] / 2
        x1, y1 = self._edge_point(acx, acy, a[2] + gap * 2, a[3] + gap * 2, bcx, bcy)
        x2, y2 = self._edge_point(bcx, bcy, b[2] + gap * 2, b[3] + gap * 2, acx, acy)
        self.line(slide, x1, y1, x2, y2, **kw)
        if label:
            mx, my = (x1 + x2) / 2, (y1 + y2) / 2
            lw = min(2.4, max(0.8, text_em(label) * self.s["caption"] / 72 + 0.3))
            # 짧은 선을 가리지 않도록 라벨을 선 옆으로 비켜 놓는다.
            if abs(x2 - x1) >= abs(y2 - y1):
                my -= 0.2
            else:
                mx += lw / 2 + 0.08
            self.text(slide, mx - lw / 2, my - 0.16, lw, 0.32, label, size=self.s["caption"],
                      color="muted", align="center", anchor="middle", fit=False)

    # ------------------------------------------------------------------ 슬라이드 틀
    def _new(self, spec, bg="background"):
        slide = self.prs.slides.add_slide(self.blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = self.rgb(bg)
        notes = spec.get("notes")
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return slide

    def _frame(self, spec):
        """제목·푸터가 있는 본문 슬라이드를 만들고 (slide, 본문 영역 x, y, w, h)를 돌려준다."""
        slide = self._new(spec)
        m = self.M
        title_y, title_h = m * 0.75, 0.95
        accent = self.st["title_accent"]
        talign = self.st["title_align"]
        tx = m
        if accent == "bar-left" and talign == "left":
            self.box(slide, m, title_y + 0.12, 0.09, title_h - 0.24, fill="primary", line=None,
                     shape="rect")
            tx = m + 0.22
        self.text(slide, tx, title_y, self.W - tx - m, title_h, spec.get("title", ""),
                  size=self.s["heading"], color="text", font="heading", bold=True, anchor="middle",
                  align=talign, name="title")
        if accent == "underline":
            ux = m if talign == "left" else self.W / 2 - 0.6
            self.box(slide, ux, title_y + title_h, 1.2, 0.05, fill="primary", line=None, shape="rect")
        top = title_y + title_h + 0.25
        if spec.get("lead"):
            self.text(slide, m, top - 0.1, self.W - 2 * m, 0.55, spec["lead"],
                      size=self.s["subheading"], color="muted", anchor="middle", align=talign)
            top += 0.55
        footer_h = 0.35
        fy = self.H - m * 0.55 - footer_h
        ftext = self.t["footer"].get("text") or self.meta.get("title", "")
        if ftext:
            self.text(slide, m, fy, self.W * 0.6, footer_h, ftext, size=self.s["caption"],
                      color="muted", anchor="middle", fit=False)
        if self.t["footer"].get("page_number", True):
            self.text(slide, self.W - m - 1.0, fy, 1.0, footer_h, str(self._n),
                      size=self.s["caption"], color="muted", align="right", anchor="middle",
                      fit=False)
        logo = self.t.get("logo")
        if logo and Path(logo).exists():
            slide.shapes.add_picture(str(logo), Inches(self.W - m - 2.3), Inches(fy),
                                     height=Inches(footer_h))
        return slide, m, top, self.W - 2 * m, fy - 0.15 - top

    @staticmethod
    def _bullets(items, level=0):
        out = []
        for it in items or []:
            if isinstance(it, str):
                out.append({"text": it, "level": level})
            else:
                out.append({"text": it.get("text", ""), "level": level, "bold": it.get("bold", False)})
                out.extend(Deck._bullets(it.get("sub"), level + 1))
        return out

    # ------------------------------------------------------------------ 레이아웃
    def l_title(self, spec):
        slide = self._new(spec, bg=self.st["title_background"])
        dark = self.st["title_background"] != "background"
        fg, sub = ("on_primary", "on_primary") if dark else ("text", "muted")
        if self.st.get("title_text"):
            fg = sub = self.st["title_text"]
        m = self.M
        al = self.st["title_align"]
        if self.st["title_accent"] != "none":
            bx = m if al == "left" else self.W / 2 - 0.7
            self.box(slide, bx, self.H * 0.30, 1.4, 0.1, fill=fg if dark else "primary",
                     line=None, shape="rect")
        self.text(slide, m, self.H * 0.30 + 0.3, self.W - 2 * m, 1.9, spec.get("title", ""),
                  size=self.s["title"], color=fg, font="heading", bold=True, anchor="top", align=al)
        if spec.get("subtitle"):
            self.text(slide, m, self.H * 0.30 + 2.25, self.W - 2 * m, 0.9, spec["subtitle"],
                      size=self.s["subheading"], color=sub, anchor="top", align=al)
        meta = " · ".join(x for x in [spec.get("author"), spec.get("date")] if x)
        if meta:
            self.text(slide, m, self.H - m - 0.5, self.W - 2 * m, 0.5, meta, size=self.s["small"],
                      color=sub, anchor="middle", align=al)

    def l_closing(self, spec):
        self.l_title(spec)

    def l_section(self, spec):
        bg = self.st["section_background"]
        slide = self._new(spec, bg=bg)
        fg = self.st["section_text"] if bg != "background" else "text"
        m = self.M
        al = self.st["title_align"]
        if spec.get("number") is not None:
            self.text(slide, m, self.H * 0.26, self.W - 2 * m, 1.0, str(spec["number"]).zfill(2),
                      size=self.s["section"] * 1.3, color=fg, font="heading", bold=True,
                      anchor="bottom", fit=False, align=al)
        self.text(slide, m, self.H * 0.26 + 1.1, self.W - 2 * m, 1.5, spec.get("title", ""),
                  size=self.s["section"], color=fg, font="heading", bold=True, align=al)
        if spec.get("subtitle"):
            self.text(slide, m, self.H * 0.26 + 2.7, self.W - 2 * m, 1.0, spec["subtitle"],
                      size=self.s["subheading"], color=fg, align=al)

    def l_statement(self, spec):
        slide = self._new(spec)
        m = self.M
        if self.st["title_accent"] != "none":
            self.box(slide, self.W / 2 - 0.7, self.H * 0.24, 1.4, 0.1, fill="accent", line=None,
                     shape="rect")
        self.text(slide, m * 2, self.H * 0.24 + 0.4, self.W - 4 * m, 2.6, spec.get("text", ""),
                  size=self.s["title"] * 0.85, color="text", font="heading", bold=True,
                  align="center", anchor="middle")
        if spec.get("caption"):
            self.text(slide, m * 2, self.H * 0.24 + 3.2, self.W - 4 * m, 0.8, spec["caption"],
                      size=self.s["subheading"], color="muted", align="center")

    def l_agenda(self, spec):
        slide, x, y, w, h = self._frame(spec)
        items = spec.get("items", [])
        n = max(len(items), 1)
        row = min(0.95, h / n)
        for i, it in enumerate(items):
            it = {"title": it} if isinstance(it, str) else it
            ry = y + i * row
            self.box(slide, x, ry + row * 0.15, row * 0.7, row * 0.7, fill="primary", line=None,
                     shape="oval", text=str(i + 1), text_color="on_primary", bold=True,
                     size=min(self.s["body"], row * 30))
            self.text(slide, x + row * 0.95, ry, w - row * 0.95 - 1.8, row, it.get("title", ""),
                      size=self.s["subheading"], anchor="middle", bold=True)
            if it.get("minutes"):
                self.text(slide, x + w - 1.7, ry, 1.7, row, f"{it['minutes']}분",
                          size=self.s["small"], color="muted", align="right", anchor="middle")
            if i < n - 1:
                self.box(slide, x + row * 0.95, ry + row - 0.01, w - row * 0.95, 0.012,
                         fill="border", line=None, shape="rect")

    def l_bullets(self, spec):
        slide, x, y, w, h = self._frame(spec)
        callout = spec.get("callout")
        ch = 0.95 if callout else 0
        self.text(slide, x, y, w, h - ch - (0.15 if callout else 0), self._bullets(spec.get("bullets")),
                  size=self.s["body"], para_gap_pt=8)
        if callout:
            self._callout(slide, x, y + h - ch, w, ch, callout)

    def _callout(self, slide, x, y, w, h, text):
        self.box(slide, x, y, w, h, fill="surface", line=None)
        if self.st["callout_bar"]:
            self.box(slide, x, y, 0.1, h, fill="accent", line=None, shape="rect")
        self.text(slide, x + 0.3, y, w - 0.5, h, text, size=self.s["body"], bold=True,
                  anchor="middle")

    def l_two_column(self, spec):
        slide, x, y, w, h = self._frame(spec)
        gap = 0.35
        cw = (w - gap) / 2
        # 글머리표가 짧으면 상자 높이를 내용에 맞추고 세로 가운데에 둔다(빈 상자 바닥 방지).
        bsize = self.s["body"] - 1
        need = max(estimate_height_in([(t["text"], 0.3 * (1 + t["level"]), bsize)
                                       for t in self._bullets(spec.get(k, {}).get("bullets"))] or [("", 0, bsize)],
                                      cw - 0.66, bsize, self.st["line_spacing"], para_gap_pt=6,
                                      word_wrap=bool(self.st.get("word_wrap_korean")),
                                      manual=bool(self.st.get("manual_wrap")))
                   for k in ("left", "right"))
        fit_h = 0.9 + need + 0.5
        if fit_h < h:
            y += (h - fit_h) / 2
            h = fit_h
        for i, key in enumerate(("left", "right")):
            col = spec.get(key, {})
            cx = x + i * (cw + gap)
            self.box(slide, cx, y, cw, h, fill="surface", line="border")
            head_color = col.get("color", "primary" if i == 0 else "secondary")
            if self.st["column_bar"]:
                self.box(slide, cx, y, cw, 0.08, fill=head_color, line=None, shape="rect")
            self.text(slide, cx + 0.25, y + 0.2, cw - 0.5, 0.6, col.get("heading", ""),
                      size=self.s["subheading"], color=head_color, font="heading", bold=True,
                      anchor="middle")
            self.text(slide, cx + 0.25, y + 0.9, cw - 0.5, h - 1.1, self._bullets(col.get("bullets")),
                      size=self.s["body"] - 1, para_gap_pt=6)

    def l_cards(self, spec):
        slide, x, y, w, h = self._frame(spec)
        cards = spec.get("cards", [])
        if not cards:
            raise SpecError(f"{self._cur}: cards가 비어 있다")
        per_row = spec.get("per_row") or (len(cards) if len(cards) <= 4 else math.ceil(len(cards) / 2))
        rows = math.ceil(len(cards) / per_row)
        gap = 0.3
        cw = (w - gap * (per_row - 1)) / per_row
        chh = (h - gap * (rows - 1)) / rows
        # 카드 본문이 짧으면 카드 높이를 내용에 맞춰 줄이고 묶음을 세로 가운데에 둔다(빈 카드 바닥 방지).
        bsize = self.s["small"] + 1
        need = max(estimate_height_in([(c.get("body", ""), 0.0, bsize)], cw - 0.66, bsize,
                                      self.st["line_spacing"],
                                      word_wrap=bool(self.st.get("word_wrap_korean")),
                                      manual=bool(self.st.get("manual_wrap"))) for c in cards)
        # 여러 줄 카드처럼 높이가 낮으면 배지와 제목을 한 줄에 놓는 압축 배치를 쓴다.
        compact = chh < 2.8
        body_top = 1.05 if compact else 1.75
        if self.st.get("manual_wrap"):
            need *= 1.12  # 미리 나눈 줄은 렌더링에서 조금 더 높게 그려진다(text()와 같은 여유)
        fit_h = body_top + 0.2 + need + 0.45
        if fit_h < chh:
            chh = fit_h
            y += (h - (chh * rows + gap * (rows - 1))) / 2
        for i, card in enumerate(cards):
            cx = x + (i % per_row) * (cw + gap)
            cy = y + (i // per_row) * (chh + gap)
            self.box(slide, cx, cy, cw, chh, fill="surface", line="border")
            badge = card.get("badge", str(i + 1))
            self.box(slide, cx + 0.25, cy + 0.25, 0.55, 0.55, fill="primary", line=None, shape="oval",
                     text=str(badge), text_color="on_primary", bold=True, size=self.s["small"])
            if compact:
                self.text(slide, cx + 0.95, cy + 0.15, cw - 1.2, 0.75, card.get("title", ""),
                          size=self.s["subheading"], font="heading", bold=True, anchor="middle")
            else:
                self.text(slide, cx + 0.25, cy + 0.95, cw - 0.5, 0.75, card.get("title", ""),
                          size=self.s["subheading"], font="heading", bold=True, anchor="middle")
            self.text(slide, cx + 0.25, cy + body_top, cw - 0.5, chh - body_top - 0.2, card.get("body", ""),
                      size=self.s["small"] + 1, color="muted")

    def l_flow(self, spec):
        slide, x, y, w, h = self._frame(spec)
        steps = spec.get("steps", [])
        n = len(steps)
        if n < 2:
            raise SpecError(f"{self._cur}: flow에는 단계가 2개 이상 필요하다")
        if n > 6:
            self.warn("flow 단계가 6개를 넘는다. 글자가 작아지므로 두 장으로 나누는 편이 낫다")
        gap = 0.55
        bw = (w - gap * (n - 1)) / n
        cap = spec.get("caption")
        bh = min(1.5, h * 0.36)
        by = y + (h - (0.9 if cap else 0)) * 0.18
        rects = []
        for i, st in enumerate(steps):
            st = {"label": st} if isinstance(st, str) else st
            bx = x + i * (bw + gap)
            emphasized = st.get("emphasis", False)
            self.box(slide, bx, by, bw, bh, fill="primary" if emphasized else "surface",
                     line=None if emphasized else "border", text=st.get("label", ""),
                     text_color="on_primary" if emphasized else "text", bold=True,
                     size=self.s["body"], font="heading")
            self.box(slide, bx + 0.12, by - 0.2, 0.42, 0.42, fill="accent", line=None, shape="oval",
                     text=str(i + 1), text_color="on_primary", bold=True, size=self.s["caption"])
            if st.get("desc"):
                self.text(slide, bx, by + bh + 0.2, bw, h - (by - y) - bh - 0.3 - (0.9 if cap else 0),
                          st["desc"], size=self.s["small"], color="muted", align="center")
            rects.append((bx, by, bw, bh))
        for a, b in zip(rects, rects[1:]):
            self.connect(slide, a, b, color="primary")
        if cap:
            self._callout(slide, x, y + h - 0.8, w, 0.8, cap)

    def l_layers(self, spec):
        slide, x, y, w, h = self._frame(spec)
        layers = spec.get("layers", [])
        n = len(layers)
        if not n:
            raise SpecError(f"{self._cur}: layers가 비어 있다")
        gap = 0.18
        lh = (h - gap * (n - 1)) / n
        label_w = min(2.6, w * 0.22)
        for i, layer in enumerate(layers):
            ly = y + i * (lh + gap)
            self.box(slide, x, ly, w, lh, fill="surface", line="border")
            self.box(slide, x, ly, label_w, lh, fill=layer.get("color", "primary"), line=None,
                     text=layer.get("label", ""), text_color="on_primary", bold=True,
                     size=self.s["body"] - 2, font="heading")
            items = layer.get("items", [])
            if items:
                igap = 0.2
                area = w - label_w - 0.5
                iw = (area - igap * (len(items) - 1)) / len(items)
                for j, item in enumerate(items):
                    self.box(slide, x + label_w + 0.25 + j * (iw + igap), ly + lh * 0.18, iw,
                             lh * 0.64, fill="background", line="border", text=item,
                             size=self.s["small"])

    def l_cycle(self, spec):
        slide, x, y, w, h = self._frame(spec)
        steps = spec.get("steps", [])
        n = len(steps)
        if n < 3:
            raise SpecError(f"{self._cur}: cycle에는 단계가 3개 이상 필요하다")
        cap = spec.get("caption")
        if cap:
            h -= 0.9
        bw, bh = min(2.6, w / 4.2), min(0.95, h / 4.5)
        cx, cy = x + w / 2, y + h / 2
        rx, ry = min(w / 2 - bw / 2 - 0.2, 4.2), h / 2 - bh / 2 - 0.05
        rects = []
        for i, st in enumerate(steps):
            st = {"label": st} if isinstance(st, str) else st
            ang = -math.pi / 2 + 2 * math.pi * i / n
            bx, by = cx + rx * math.cos(ang) - bw / 2, cy + ry * math.sin(ang) - bh / 2
            first = i == 0
            self.box(slide, bx, by, bw, bh, fill="primary" if first else "surface",
                     line=None if first else "border", text=st.get("label", ""),
                     text_color="on_primary" if first else "text", bold=True, size=self.s["small"] + 1)
            rects.append((bx, by, bw, bh))
        for i in range(n):
            self.connect(slide, rects[i], rects[(i + 1) % n], color="primary")
        if spec.get("center"):
            self.text(slide, cx - 1.6, cy - 0.6, 3.2, 1.2, spec["center"], size=self.s["subheading"],
                      color="primary", font="heading", bold=True, align="center", anchor="middle")
        if cap:
            self._callout(slide, x, y + h + 0.1, w, 0.8, cap)

    def l_timeline(self, spec):
        slide, x, y, w, h = self._frame(spec)
        events = spec.get("events", [])
        n = len(events)
        if n < 2:
            raise SpecError(f"{self._cur}: timeline에는 항목이 2개 이상 필요하다")
        cap = spec.get("caption")
        if cap:
            h -= 0.9
        ly = y + h * 0.42
        self.box(slide, x, ly - 0.03, w, 0.06, fill="border", line=None, shape="rect")
        seg = w / n
        for i, ev in enumerate(events):
            ex = x + seg * (i + 0.5)
            self.box(slide, ex - 0.17, ly - 0.17, 0.34, 0.34, fill="primary", line=None, shape="oval")
            self.text(slide, ex - seg / 2 + 0.1, ly - 1.25, seg - 0.2, 1.0, ev.get("label", ""),
                      size=self.s["body"], font="heading", bold=True, align="center", anchor="bottom")
            if ev.get("desc"):
                self.text(slide, ex - seg / 2 + 0.1, ly + 0.35, seg - 0.2, h - (ly - y) - 0.45,
                          ev["desc"], size=self.s["small"], color="muted", align="center")
        if cap:
            self._callout(slide, x, y + h + 0.1, w, 0.8, cap)

    def l_graph(self, spec):
        """격자(col, row)에 노드를 놓고 화살표로 잇는 범용 다이어그램."""
        slide, x, y, w, h = self._frame(spec)
        nodes = spec.get("nodes", [])
        if not nodes:
            raise SpecError(f"{self._cur}: graph에 nodes가 없다")
        cap = spec.get("caption")
        if cap:
            h -= 0.9
        ncol = max(float(n["col"]) for n in nodes) + 1
        nrow = max(float(n["row"]) for n in nodes) + 1
        cw, rh = w / ncol, h / nrow
        bw = min(cw * 0.72, 3.0)
        bh = min(rh * 0.6, 1.1)
        styles = {
            "default": ("surface", "border", "text"),
            "primary": ("primary", None, "on_primary"),
            "secondary": ("secondary", None, "on_primary"),
            "accent": ("accent", None, "on_primary"),
            "muted": ("background", "border", "muted"),
        }
        for g in spec.get("groups", []):
            gx = x + float(g["col0"]) * cw + cw * 0.04
            gy = y + float(g["row0"]) * rh + rh * 0.03
            gw = (float(g["col1"]) - float(g["col0"]) + 1) * cw - cw * 0.08
            gh = (float(g["row1"]) - float(g["row0"]) + 1) * rh - rh * 0.06
            self.box(slide, gx, gy, gw, gh, fill=None, line="muted", dash=True)
            self.text(slide, gx + 0.1, gy + 0.02, gw - 0.2, 0.35, g.get("label", ""),
                      size=self.s["caption"], color="muted", bold=True, fit=False)
        rects = {}
        for nd in nodes:
            if nd["id"] in rects:
                raise SpecError(f"{self._cur}: graph 노드 id 중복 '{nd['id']}'")
            kind = nd.get("kind", "default")
            if kind not in styles:
                raise SpecError(f"{self._cur}: 알 수 없는 노드 kind '{kind}'")
            fill, line, fg = styles[kind]
            nw = bw * float(nd.get("w", 1))
            nx = x + (float(nd["col"]) + 0.5) * cw - nw / 2
            ny = y + (float(nd["row"]) + 0.5) * rh - bh / 2
            self.box(slide, nx, ny, nw, bh, fill=fill, line=line, shape=nd.get("shape", "box"),
                     text=nd.get("label", ""), text_color=fg, bold=kind != "muted",
                     size=self.s["small"] + 1)
            rects[nd["id"]] = (nx, ny, nw, bh)
        for e in spec.get("edges", []):
            if e["from"] not in rects or e["to"] not in rects:
                raise SpecError(f"{self._cur}: graph 간선이 없는 노드를 가리킨다: {e}")
            self.connect(slide, rects[e["from"]], rects[e["to"]], label=e.get("label"),
                         color=e.get("color", "primary"), dash=e.get("dashed", False),
                         both=e.get("both", False))
        if cap:
            self._callout(slide, x, y + h + 0.1, w, 0.8, cap)

    def _load_source(self, src):
        if not self.repo_root:
            raise SpecError(f"{self._cur}: code.source를 쓰려면 --repo-root가 필요하다")
        path = self.repo_root / src["path"]
        if not path.is_file():
            raise SpecError(f"{self._cur}: code.source 파일이 없다: {src['path']}")
        lines = path.read_text(encoding="utf-8").splitlines()
        start, end = int(src.get("start", 1)), int(src.get("end", len(lines)))
        if not (1 <= start <= end <= len(lines)):
            raise SpecError(f"{self._cur}: code.source 줄 범위가 파일을 벗어난다: "
                            f"{src['path']}:{start}-{end} (전체 {len(lines)}줄)")
        code = textwrap.dedent("\n".join(lines[start - 1:end]))
        label = src["path"] if (start == 1 and end == len(lines)) else f"{src['path']}:{start}-{end}"
        return code, label

    def l_code(self, spec):
        slide, x, y, w, h = self._frame(spec)
        if spec.get("source"):
            code, label = self._load_source(spec["source"])
        else:
            code, label = spec.get("code", ""), spec.get("file", "")
        if not code.strip():
            raise SpecError(f"{self._cur}: code 슬라이드에 코드가 없다")
        explain = spec.get("explain")
        cw = w * 0.62 if explain else w
        lines = code.expandtabs(4).split("\n")
        hl = set(spec.get("highlight", []))
        head = 0.42 if label else 0
        self.box(slide, x, y, cw, h, fill="code_bg", line=None)
        if label:
            self.text(slide, x + 0.2, y + 0.05, cw - 0.4, head, label, size=self.s["caption"],
                      color="code_text", font="mono", anchor="middle", fit=False)
        size = float(self.s["code"])
        inner_w, inner_h = cw - 0.56, h - head - 0.3
        longest = max(text_em(l, True) for l in lines)
        while size > self.s["min"] - 1 and (
            longest * size / 72 > inner_w or len(lines) * size * 1.5 / 72 > inner_h
        ):
            size -= 0.5
        if longest * size / 72 > inner_w or len(lines) * size * 1.5 / 72 > inner_h:
            self.warn(f"코드가 {len(lines)}줄·최대 {longest:.0f}칸이라 상자를 넘친다. "
                      "보여 줄 줄 범위를 줄이거나 슬라이드를 나눈다")
        # 어두운 코드 배경에서는 accent가 묻힐 수 있어 전용 토큰이 있으면 그것을 쓴다.
        hl_color = "code_highlight" if "code_highlight" in self.c else "accent"
        paras = [{"text": l or " ", "color": hl_color if (i + 1) in hl else "code_text",
                  "bold": (i + 1) in hl} for i, l in enumerate(lines)]
        self.text(slide, x + 0.2, y + head + 0.1, cw - 0.4, inner_h + 0.1, paras, size=size,
                  font="mono", mono=True, fit=False, line_spacing=1.25, name="code")
        if explain:
            ex = x + cw + 0.3
            self.text(slide, ex, y, w - cw - 0.3, h, self._bullets(explain), size=self.s["body"] - 2,
                      para_gap_pt=8)

    def l_table(self, spec):
        slide, x, y, w, h = self._frame(spec)
        cols, rows = spec.get("columns", []), spec.get("rows", [])
        if not cols or not rows:
            raise SpecError(f"{self._cur}: table에 columns와 rows가 필요하다")
        for r in rows:
            if len(r) != len(cols):
                raise SpecError(f"{self._cur}: table 행의 열 수가 columns와 다르다: {r}")
        row_h = min(0.7, h / (len(rows) + 1))
        if (len(rows) + 1) * 0.42 > h:
            self.warn("표 행이 많아 한 장에 담기 어렵다. 행을 줄이거나 나눈다")
        shape = slide.shapes.add_table(len(rows) + 1, len(cols), Inches(x), Inches(y), Inches(w),
                                       Inches(row_h * (len(rows) + 1)))
        table = shape.table
        tbl_pr = shape._element.graphic.graphicData.tbl.tblPr
        for attr in ("bandRow", "firstRow"):
            tbl_pr.set(attr, "0")
        widths = spec.get("widths") or [1] * len(cols)
        for i, col in enumerate(table.columns):
            col.width = Emu(int(Inches(w) * widths[i] / sum(widths)))
        size = self.s["small"] + 1 if len(rows) <= 6 else self.s["small"]

        def fill_cell(cell, value, header, alt, col_w=None):
            cell.fill.solid()
            cell.fill.fore_color.rgb = self.rgb("primary" if header else ("surface" if alt else "background"))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.12)
            tf = cell.text_frame
            tf.word_wrap = True
            para = tf.paragraphs[0]
            if self.st.get("word_wrap_korean"):
                para._p.get_or_add_pPr().set("eaLnBrk", "0")
            run = para.add_run()
            txt = str(value)
            if self.st.get("manual_wrap") and col_w:
                usable = max((col_w - 0.24) * 72.0 / size, 1.0)
                txt = "\n".join(prewrap(txt, usable))
            run.text = txt
            run.font.size = Pt(size)
            run.font.bold = header
            self._font(run, "heading" if header else "body")
            run.font.color.rgb = self.rgb("on_primary" if header else "text")
            if self.st.get("manual_wrap") and col_w:
                split_breaks(para._p)

        col_ws = [w * widths[i] / sum(widths) for i in range(len(cols))]
        for j, c in enumerate(cols):
            fill_cell(table.cell(0, j), c, True, False, col_ws[j])
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                fill_cell(table.cell(i + 1, j), v, False, i % 2 == 1, col_ws[j])

    def l_image(self, spec):
        slide, x, y, w, h = self._frame(spec)
        path = Path(spec.get("path", ""))
        if not path.is_absolute() and self.repo_root:
            path = self.repo_root / path
        if not path.is_file():
            raise SpecError(f"{self._cur}: 이미지 파일이 없다: {spec.get('path')}")
        cap = spec.get("caption")
        ah = h - (0.55 if cap else 0)
        from PIL import Image
        with Image.open(path) as im:
            full_w, full_h = im.size
        # crop: [x0, y0, x1, y1] 이미지 픽셀. 스크린샷의 필요한 부분만 크게 보여 줄 때 쓴다.
        cx0, cy0, cx1, cy1 = spec.get("crop") or [0, 0, full_w, full_h]
        if not (0 <= cx0 < cx1 <= full_w and 0 <= cy0 < cy1 <= full_h):
            raise SpecError(f"{self._cur}: image.crop이 이미지({full_w}x{full_h}) 밖이다: {spec.get('crop')}")
        iw, ih = cx1 - cx0, cy1 - cy0
        scale = min(w / iw, ah / ih)
        pw, ph = iw * scale, ih * scale
        px, py = x + (w - pw) / 2, y + (ah - ph) / 2
        pic = slide.shapes.add_picture(str(path), Inches(px), Inches(py), Inches(pw), Inches(ph))
        if spec.get("crop"):
            pic.crop_left, pic.crop_top = cx0 / full_w, cy0 / full_h
            pic.crop_right, pic.crop_bottom = 1 - cx1 / full_w, 1 - cy1 / full_h
        if self.st["image_border"]:
            # 흰 바탕 스크린샷과 슬라이드 배경의 경계를 hairline으로 보여 준다(채움 없음).
            self.box(slide, px, py, pw, ph, fill=None, line="border", shape="rect")
        # highlights: 눌러야 할 곳을 테두리만 있는 상자로 표시한다. 좌표는 원본 이미지 픽셀.
        hl_color = self.st["highlight_color"]
        for hl in spec.get("highlights", []):
            bx0, by0, bx1, by1 = hl["box"]
            if not (cx0 <= bx0 < bx1 <= cx1 and cy0 <= by0 < by1 <= cy1):
                raise SpecError(f"{self._cur}: highlights.box {hl['box']}가 보이는 이미지 범위 "
                                f"{[cx0, cy0, cx1, cy1]} 밖이다")
            pad = 0.04
            hx, hy = px + (bx0 - cx0) * scale - pad, py + (by0 - cy0) * scale - pad
            hw, hh = (bx1 - bx0) * scale + 2 * pad, (by1 - by0) * scale + 2 * pad
            self.box(slide, hx, hy, hw, hh, fill=None, line=hl_color, shape="box",
                     line_width=float(self.st["line_width_pt"]) * 3)
            if hl.get("label"):
                lw = text_em(hl["label"]) * self.s["small"] / 72 + 0.4
                lx = min(max(hx, px), px + pw - lw)
                ly = hy + hh + 0.06 if hy + hh + 0.5 <= py + ph else hy - 0.46
                self.box(slide, lx, ly, lw, 0.4, fill=hl_color, line=None, shape="box",
                         text=hl["label"], text_color="on_primary", size=self.s["small"], bold=True)
        if cap:
            self.text(slide, x, y + ah + 0.05, w, 0.5, cap, size=self.s["caption"], color="muted",
                      align="center", anchor="middle")

    def l_handson(self, spec):
        slide, x, y, w, h = self._frame(spec)
        chips = [c for c in [spec.get("lab_id"), f"{spec['minutes']}분" if spec.get("minutes") else None,
                             spec.get("path")] if c]
        cx = x
        for i, chip in enumerate(chips):
            cwid = text_em(str(chip), i == 2) * self.s["caption"] / 72 + 0.45
            self.box(slide, cx, y, cwid, 0.38, fill="primary" if i == 0 else "surface",
                     line=None if i == 0 else "border", shape="pill", text=str(chip),
                     text_color="on_primary" if i == 0 else "text", size=self.s["caption"],
                     bold=i == 0, font="mono" if i == 2 else "body")
            cx += cwid + 0.15
        top = y + 0.6
        bh = h - 0.6
        lw = w * 0.45  # 오른쪽(명령·기대 결과)을 넓게: 기대 결과는 계약 문장을 그대로 옮겨 길다
        paras = []
        if spec.get("goal"):
            paras.append({"text": spec["goal"], "bold": True, "size": self.s["body"]})
        for i, st in enumerate(spec.get("steps", [])):
            paras.append({"text": st, "level": 0, "bullet": f"{i + 1}."})
        self.text(slide, x, top, lw - 0.3, bh, paras, size=self.s["body"] - 1, para_gap_pt=8)
        rx, rw = x + lw, w - lw
        cmd = spec.get("command")
        cmds = [cmd] if isinstance(cmd, str) else (cmd or [])
        # 긴 명령은 줄이 바뀌므로 실제 줄 수(고정폭 어림)로 상자 높이를 잡는다.
        per_line = max(1, int((rw - 0.56) * 72 / (0.6 * self.s["code"])))
        n_lines = sum(math.ceil((len(c) + 2) / per_line) for c in cmds)
        cmd_h = min(bh * 0.5, 0.75 + 0.36 * n_lines) if cmds else 0
        if cmds:
            self.box(slide, rx, top, rw, cmd_h, fill="code_bg", line=None)
            self.text(slide, rx + 0.2, top + 0.05, rw - 0.4, 0.35, "실행", size=self.s["caption"],
                      color="code_text", bold=True, anchor="middle", fit=False)
            self.text(slide, rx + 0.2, top + 0.42, rw - 0.4, cmd_h - 0.5,
                      [{"text": f"$ {c}"} for c in cmds], size=self.s["code"], color="code_text",
                      font="mono", mono=True, name="command")
        if spec.get("expected"):
            ey = top + cmd_h + (0.2 if cmds else 0)
            eh = bh - cmd_h - (0.2 if cmds else 0)
            self.box(slide, rx, ey, rw, eh, fill="surface", line="border")
            self.text(slide, rx + 0.2, ey + 0.08, rw - 0.4, 0.35, "기대 결과", size=self.s["caption"],
                      color="primary", bold=True, anchor="middle", fit=False)
            # 기대 결과는 계약 문장을 그대로 옮기므로 길어지기 쉽다. 고정폭 글꼴은 한글이 대체 글꼴로
            # 넓게 그려져 어림보다 넘치므로 본문 글꼴로 쓴다(명령 상자는 고정폭 유지).
            self.text(slide, rx + 0.2, ey + 0.48, rw - 0.4, eh - 0.6, spec["expected"],
                      size=self.s["small"], font="body",
                      est_width=0.8 if self.st.get("manual_wrap") else 0.88)

    # ------------------------------------------------------------------ 조립
    def add(self, spec: dict):
        self._n += 1
        layout = spec.get("layout")
        self._cur = f"슬라이드 {self._n}({layout})"
        fn = getattr(self, f"l_{layout}", None)
        if fn is None:
            known = sorted(n[2:] for n in dir(self) if n.startswith("l_"))
            raise SpecError(f"{self._cur}: 알 수 없는 layout. 사용 가능: {known}")
        fn(spec)

    def build(self, deck_spec: dict):
        self.meta = deck_spec.get("meta", {})
        slides = deck_spec.get("slides", [])
        if not slides:
            raise SpecError("slides.json에 slides가 없다")
        for spec in slides:
            self.add(spec)
        return self

    def save(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        self.prs.core_properties.title = self.meta.get("title", "")
        self.prs.core_properties.author = self.meta.get("author", "")
        self.prs.save(str(path))
