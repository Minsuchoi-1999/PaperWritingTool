"""포스터 JSON → 연구실 양식 A0 포스터 pptx.

사용법:
    python tools/build_pptx.py examples/xxx.poster.json [-o output/xxx.pptx]

방식: templates/lab_a0_poster.pptx(원본 포스터)를 열어 로고만 남기고 지운 뒤,
poster_template_spec.md 의 컴포넌트(섹션 헤더, 카드, 표, 그림 상자, 결론 박스, 참고문헌)를
같은 글꼴·크기·색으로 다시 그린다. 블록 높이는 글자 폭을 실제로 재서 계산하고,
왼쪽 단 → 오른쪽 단 순서로 흘려 배치한다. 결론과 참고문헌은 오른쪽 단 아래에 고정한다.
"""
import argparse
import copy
import json
import math
import sys
from pathlib import Path

from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "templates" / "lab_a0_poster.pptx"
KEEP_SHAPES = {"Image 0", "그래픽 214"}  # 오른쪽 로고(PNG), 왼쪽 로고(SVG)

# ── 양식 상수 (poster_template_spec.md) ────────────────────────────────
FONT = "나눔고딕"
FONT_DATA = "Pretendard"  # 표·영문 제목 줄
BODY_FONT = FONT          # 본문 글꼴: ko = 나눔고딕, en = Pretendard (main에서 언어에 따라 설정)
INK, BODY, MUTED, NAVY = "1A1D29", "3B4055", "6A6F82", "1F3A8A"
CARD_LINE, PANEL_LINE, HILITE = "DDE0E7", "C9CBD3", "E6EBF6"
BEIGE, BEIGE_LINE, WHITE = "F1EDE2", "C9C3B1", "FFFFFF"

COL_X = (5.48, 42.57)
COL_W = 36.05
TOP_MAX = 21.56       # 원본 양식의 본문 시작선 (헤더가 작으면 위로 올림)
HEADER_GAP = 1.8      # 헤더 끝 → 본문 시작 간격
TOP = TOP_MAX
BOTTOM = 111.53
BLOCK_GAP = 0.46      # 블록 사이
SECTION_GAP = 0.9     # 새 섹션 앞
PT_CM = 2.54 / 72
# 보조 글자 크기 (v0.3: 본문 28pt 대비 작아 보이던 요소를 키움)
TABLE_SIZE, TABLE_HEAD_SIZE = 24, 22   # 이전 20 / 18
BODY_SIZE = 30                          # 본문 (원본 28)
LINE_SPACING = 1.0                      # 줄 간격 배수 (원본 1.1: 글꼴 자체 줄 높이와 겹쳐 너무 넓었음)
CARD_SIZE = 26                          # 이전 24
CAPTION_SIZE = 24                       # 이전 20
FINDING_SIZE = 24                       # 이전 20
LINE_FACTOR = 1.2     # 줄 높이 (em). 글꼴 메트릭보다 작으면 메트릭 값을 씀

# ── 글자 폭 측정: fonts/ 의 실제 글꼴(나눔고딕, Pretendard) ──────────────
FONT_DIR = ROOT / "fonts"
FONT_FILES = {
    (FONT, False): "NanumGothic-Regular.ttf", (FONT, True): "NanumGothic-Bold.ttf",
    (FONT_DATA, False): "Pretendard-Regular.otf", (FONT_DATA, True): "Pretendard-Bold.otf",
}
_FONTS = {}


def _font(family, bold):
    family = family or BODY_FONT
    key = (family if (family, bold) in FONT_FILES else FONT, bold)
    if key not in _FONTS:
        path = FONT_DIR / FONT_FILES[key]
        if not path.exists():
            sys.exit(f"글꼴 파일이 없어요: {path}  (README의 글꼴 준비 참고)")
        _FONTS[key] = ImageFont.truetype(str(path), 100)
    return _FONTS[key]


def line_factor(family=None):
    asc, desc = _font(family, False).getmetrics()
    return max(LINE_FACTOR, (asc + desc) / 100 + 0.05)


def text_w_cm(text, size, bold=False, family=None):
    return _font(family, bold).getlength(text) * size / 100 * PT_CM * 1.02


def count_lines(segments, size, width_cm, family=None):
    """segments: [(text, bold)] → 단어 단위 줄바꿈으로 줄 수 계산."""
    lines, cur = 1, 0.0
    space = text_w_cm(" ", size, False, family)
    for text, bold in segments:
        for i, word in enumerate(text.split(" ")):
            if i > 0:
                cur += space
            w = text_w_cm(word, size, bold, family)
            if cur + w > width_cm and cur > 0:
                lines += 1
                cur = 0.0
            while w > width_cm:  # 아주 긴 단어
                lines += 1
                w -= width_cm
            cur += w
    return lines


def text_h_cm(segments, size, width_cm, spacing=None, space_after_pt=0, family=None):
    spacing = LINE_SPACING if spacing is None else spacing
    n = count_lines(segments, size, width_cm, family)
    return n * size * line_factor(family) * spacing * PT_CM + space_after_pt * PT_CM


# ── 그리기 도우미 ────────────────────────────────────────────────────
def style_run(run, size, bold=False, color=INK, font=None, spc=None):
    font = font or BODY_FONT
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        for el in rpr.findall(qn(tag)):
            rpr.remove(el)
    for tag in ("a:latin", "a:ea", "a:cs"):
        etree.SubElement(rpr, qn(tag)).set("typeface", font)
    if spc is not None:
        rpr.set("spc", str(spc))


def add_text(slide, x, y, w, h, paras, anchor="t", name=None):
    """paras: [{'runs': [(text, style_dict)], 'align': 'l'|'r'|'ctr', 'spacing': 1.1, 'after': pt}]"""
    tb = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "ctr": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "ctr": PP_ALIGN.CENTER}[para.get("align", "l")]
        if para.get("spacing"):
            p.line_spacing = para["spacing"]
        if para.get("after"):
            p.space_after = Pt(para["after"])
        for text, st in para["runs"]:
            r = p.add_run()
            r.text = text
            style_run(r, **st)
    return tb


def rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, name=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    if name:
        shp.name = name
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = RGBColor.from_string(line)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def rule(slide, x, y, w, color=INK, h=0.06):
    return rect(slide, x, y, w, h, fill=color)


def S(size, bold=False, color=INK, font=None, spc=None):
    return dict(size=size, bold=bold, color=color, font=font, spc=spc)


# ── 블록 (높이 계산 + 그리기) ─────────────────────────────────────────
class Block:
    keep_with_next = False
    gap_before = BLOCK_GAP

    def height(self, w):
        raise NotImplementedError

    def draw(self, slide, x, y, w):
        raise NotImplementedError


class AbstractCard(Block):
    PAD = 0.98

    def __init__(self, text, lang):
        self.text = text
        self.label = "A B S T R A C T   /   요  약" if lang == "ko" else "A B S T R A C T"

    def _text_h(self, w):
        return text_h_cm([(self.text, False)], BODY_SIZE, w - self.PAD - 0.6)

    def height(self, w):
        return 0.51 + 0.93 + 0.2 + self._text_h(w) + 0.6

    def draw(self, slide, x, y, w):
        h = self.height(w)
        rect(slide, x, y, w, h, fill=WHITE, line=CARD_LINE, name="Abstract card")
        rect(slide, x, y, 0.28, h, fill=NAVY, name="Abstract bar")
        add_text(slide, x + self.PAD, y + 0.51, w - self.PAD - 0.6, 0.93,
                 [{"runs": [(self.label, S(16, True, NAVY))]}], anchor="ctr")
        add_text(slide, x + self.PAD, y + 1.64, w - self.PAD - 0.6, self._text_h(w) + 0.2,
                 [{"runs": [(self.text, S(BODY_SIZE, False, INK))], "spacing": LINE_SPACING}])


class SectionHeader(Block):
    keep_with_next = True
    gap_before = SECTION_GAP

    def __init__(self, no, main, sub):
        self.no, self.main, self.sub = no, main, sub

    def height(self, w):
        return 2.03 + 0.06 + 0.42

    def draw(self, slide, x, y, w):
        add_text(slide, x, y, 3.96, 1.98, [{"runs": [(self.no, S(40, True, NAVY))]}], anchor="ctr")
        add_text(slide, x + 3.96, y, 22.07, 1.98, [{"runs": [(self.main, S(40, True, INK, spc=-92))]}], anchor="ctr")
        if self.sub:
            add_text(slide, x + w - 13.97, y, 13.97, 1.98,
                     [{"runs": [(self.sub, S(18, False, MUTED, spc=92))], "align": "r"}], anchor="ctr")
        rule(slide, x, y + 2.03, w)


class SubHeader(Block):
    keep_with_next = True
    gap_before = 0.7

    def __init__(self, no, title):
        self.no, self.title = no, title

    def height(self, w):
        return 1.28 + 0.22

    def draw(self, slide, x, y, w):
        add_text(slide, x, y, w, 1.28, [{"runs": [(self.no, S(32, True, NAVY)), ("   ", S(32)),
                                                  (self.title, S(32, True, INK))]}], anchor="ctr")


class Paragraph(Block):
    def __init__(self, text, lead=None):
        self.text, self.lead = text, lead

    def _segs(self):
        return ([(self.lead + ". ", True)] if self.lead else []) + [(self.text, False)]

    def height(self, w):
        return text_h_cm(self._segs(), BODY_SIZE, w, LINE_SPACING, 14)

    def draw(self, slide, x, y, w):
        runs = ([(self.lead + ". ", S(BODY_SIZE, True, INK))] if self.lead else []) + [(self.text, S(BODY_SIZE, False, BODY))]
        add_text(slide, x, y, w, self.height(w), [{"runs": runs, "spacing": LINE_SPACING, "after": 14}])


class LabeledBox(Block):
    """FIG / TABLE / 카드 공통: 흰 상자 + 상단 라벨 줄."""
    PAD = 0.7
    HEAD = 0.42 + 1.08 + 0.35


class TableBlock(LabeledBox):
    SIZE = TABLE_SIZE

    def __init__(self, no, data):
        self.no, self.d = no, data
        self.ncols = len(data["header"])

    def _col_widths(self, tw):
        cols = list(zip(*([self.d["header"]] + self.d["rows"])))
        need = [max(text_w_cm(str(c), self.SIZE, False, FONT_DATA) for c in col) + 0.6 for col in cols]
        total = sum(need)
        if total <= tw:
            extra = (tw - total) / len(need)
            return [n + extra for n in need]
        return [tw * n / total for n in need]

    def _row_heights(self, tw):
        cw = self._col_widths(tw)
        hs = []
        for ri, row in enumerate([self.d["header"]] + self.d["rows"]):
            size = TABLE_HEAD_SIZE if ri == 0 else self.SIZE
            lines = max(count_lines([(str(c), ri == 0)], size, w - 0.5, FONT_DATA) for c, w in zip(row, cw))
            hs.append(max(1.5, lines * size * line_factor(FONT_DATA) * PT_CM + 0.7))
        return hs

    def height(self, w):
        return self.HEAD + sum(self._row_heights(w - 2 * self.PAD)) + self.PAD

    def draw(self, slide, x, y, w):
        h = self.height(w)
        rect(slide, x, y, w, h, fill=WHITE, line=CARD_LINE, name=f"Table {self.no} box")
        add_text(slide, x + self.PAD, y + 0.42, 7, 1.08, [{"runs": [(f"TABLE {self.no}", S(20, True, NAVY))]}], anchor="ctr")
        add_text(slide, x + w - self.PAD - 25, y + 0.42, 25, 1.08,
                 [{"runs": [(self.d["title"], S(20, True, INK))], "align": "r"}], anchor="ctr")
        tw = w - 2 * self.PAD
        cw, rh = self._col_widths(tw), self._row_heights(tw)
        rows = [self.d["header"]] + self.d["rows"]
        gf = slide.shapes.add_table(len(rows), self.ncols, Cm(x + self.PAD), Cm(y + self.HEAD), Cm(tw), Cm(sum(rh)))
        tbl = gf.table
        tbl.first_row = False
        tbl.horz_banding = False
        sid = gf._element.find(".//" + qn("a:tableStyleId"))
        if sid is not None:
            sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
        for i, cwi in enumerate(cw):
            tbl.columns[i].width = Cm(cwi)
        hl = self.d.get("highlight_row")
        for ri, row in enumerate(rows):
            tbl.rows[ri].height = Cm(rh[ri])
            for ci in range(self.ncols):
                cell = tbl.cell(ri, ci)
                val = str(row[ci]) if ci < len(row) else ""
                if ri == 0:
                    fill, st = INK, S(TABLE_HEAD_SIZE, True, WHITE, FONT_DATA)
                else:
                    fill = HILITE if hl is not None and ri - 1 == hl else WHITE
                    st = S(self.SIZE, ci == 0, INK if ci == 0 else BODY, FONT_DATA)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(fill)
                cell.margin_left = cell.margin_right = Cm(0.25)
                cell.margin_top = cell.margin_bottom = Cm(0.1)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                r = p.add_run()
                r.text = val
                style_run(r, **st)
                _cell_borders(cell, CARD_LINE)


def _cell_borders(cell, color, w_pt=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
    for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        ln = etree.Element(qn(tag), w=str(int(w_pt * 12700)))
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
        tcPr.insert(i, ln)


class FigureBlock(LabeledBox):
    def __init__(self, no, data, base_dir, lang):
        self.no, self.d, self.lang = no, data, lang
        src = data["src"]
        self.path = None if src.startswith(("TODO", "chart:")) else (base_dir / src).resolve()
        if self.path and not self.path.exists():
            print(f"[경고] 그림 파일 없음: {self.path}")
            self.path = None
        self.aspect = 0.5
        if self.path:
            with Image.open(self.path) as im:
                self.aspect = im.height / im.width
        prefix = "그림" if lang == "ko" else "Fig."
        self.caption = f"{prefix} {no}. {data['caption']}"

    def _cap_h(self, w):
        return text_h_cm([(self.caption, False)], CAPTION_SIZE, w - 2 * self.PAD, LINE_SPACING)

    def height(self, w):
        iw = w - 2 * self.PAD
        return self.HEAD + iw * self.aspect + 0.35 + self._cap_h(w) + self.PAD

    def draw(self, slide, x, y, w):
        h = self.height(w)
        iw = w - 2 * self.PAD
        rect(slide, x, y, w, h, fill=WHITE, line=CARD_LINE, name=f"Figure {self.no} box")
        add_text(slide, x + self.PAD, y + 0.42, 7, 1.08, [{"runs": [(f"FIG. {self.no}", S(20, True, NAVY))]}], anchor="ctr")
        add_text(slide, x + w - self.PAD - 25, y + 0.42, 25, 1.08,
                 [{"runs": [(self.d["title"], S(20, True, INK))], "align": "r"}], anchor="ctr")
        iy = y + self.HEAD
        if self.path:
            slide.shapes.add_picture(str(self.path), Cm(x + self.PAD), Cm(iy), width=Cm(iw))
        else:
            rect(slide, x + self.PAD, iy, iw, iw * self.aspect, fill="F4F5F8", line=PANEL_LINE)
            add_text(slide, x + self.PAD, iy, iw, iw * self.aspect,
                     [{"runs": [((f"[그림 자리: {self.d['src']}]" if self.lang == "ko" else f"[Figure placeholder: {self.d['src']}]"), S(20, False, MUTED))], "align": "ctr"}], anchor="ctr")
        cy = iy + iw * self.aspect + 0.35
        add_text(slide, x + self.PAD, cy, iw, self._cap_h(w), [{"runs": [(self.caption, S(CAPTION_SIZE, False, MUTED))], "spacing": LINE_SPACING}])


class CardBlock(LabeledBox):
    SIZE = CARD_SIZE

    def __init__(self, data):
        self.d = data

    def _segs(self, it):
        return [(it["lead"] + ". ", True), (it["text"], False)]

    def _items_h(self, w):
        tw = w - 2 * self.PAD
        return sum(text_h_cm(self._segs(it), self.SIZE, tw, LINE_SPACING, 6) for it in self.d["items"])

    def height(self, w):
        return 0.42 + 0.93 + 0.35 + self._items_h(w) + 0.5

    def draw(self, slide, x, y, w):
        h = self.height(w)
        rect(slide, x, y, w, h, fill=WHITE, line=CARD_LINE, name="Card")
        add_text(slide, x + self.PAD, y + 0.42, 16, 0.93, [{"runs": [(self.d["label"], S(16, True, NAVY))]}], anchor="ctr")
        if self.d.get("summary"):
            add_text(slide, x + w - self.PAD - 18, y + 0.42, 18, 0.93,
                     [{"runs": [(self.d["summary"], S(18, True, INK))], "align": "r"}], anchor="ctr")
        paras = [{"runs": [(it["lead"] + ". ", S(self.SIZE, True, INK)), (it["text"], S(self.SIZE, False, BODY))],
                  "spacing": LINE_SPACING, "after": 6} for it in self.d["items"]]
        add_text(slide, x + self.PAD, y + 1.7, w - 2 * self.PAD, self._items_h(w) + 0.2, paras)


# ── 결론 · 참고문헌 (오른쪽 단 아래 고정) ──────────────────────────────
class Conclusion:
    PAD = 0.82
    CARD_W, CARD_GAP_X, CARD_GAP_Y = 16.92, 0.46, 0.38

    def __init__(self, d, lang):
        self.d, self.lang = d, lang
        t = d.get("title") or ({"main": "결론 및 향후 연구", "sub": "Conclusion"} if lang == "ko"
                               else {"main": "Conclusion", "sub": ""})
        self.main, self.sub = t["main"], t.get("sub", "")
        self.cards = [(f"FINDING {i + 1:02d} · {f['keyword']}", f["text"]) for i, f in enumerate(d["findings"])]
        self.cards.append(("FUTURE WORK", d["future_work"]))

    def _card_h(self):
        tw = self.CARD_W - 0.63 - 0.3
        need = max(1.41 + text_h_cm([(t, False)], FINDING_SIZE, tw, LINE_SPACING) + 0.4 for _, t in self.cards)
        return max(4.18, need)

    def _sum_h(self, w):
        return text_h_cm([(self.d["summary"], False)], BODY_SIZE, w - 2 * self.PAD, LINE_SPACING, 14)

    def height(self, w):
        rows = math.ceil(len(self.cards) / 2)
        return 2.45 + self._sum_h(w) + 0.2 + rows * self._card_h() + (rows - 1) * self.CARD_GAP_Y + 0.7

    def draw(self, slide, x, y, w):
        h = self.height(w)
        rect(slide, x, y, w, h, fill=BEIGE, line=BEIGE_LINE, name="Conclusion box")
        ix, iw = x + self.PAD, w - 2 * self.PAD
        add_text(slide, ix, y + 0.07, 4.19, 1.86, [{"runs": [("04", S(32, True, NAVY))]}], anchor="ctr")
        add_text(slide, ix + 3.84, y + 0.07, 19.75, 1.86, [{"runs": [(self.main, S(32, True, INK))]}], anchor="ctr")
        if self.sub:
            add_text(slide, x + w - 0.93 - 10.71, y + 0.07, 10.71, 1.86,
                     [{"runs": [(self.sub, S(18, False, MUTED))], "align": "r"}], anchor="ctr")
        rule(slide, ix, y + 2.05, iw)
        add_text(slide, ix, y + 2.45, iw, self._sum_h(w),
                 [{"runs": [(self.d["summary"], S(BODY_SIZE, False, BODY))], "spacing": LINE_SPACING, "after": 14}])
        ch = self._card_h()
        cy0 = y + 2.45 + self._sum_h(w) + 0.2
        for i, (label, text) in enumerate(self.cards):
            cx = ix + (i % 2) * (self.CARD_W + self.CARD_GAP_X)
            cy = cy0 + (i // 2) * (ch + self.CARD_GAP_Y)
            rect(slide, cx, cy, self.CARD_W, ch, fill=WHITE, line=CARD_LINE, line_w=0.5, name=f"Finding card {i + 1}")
            rect(slide, cx, cy, 0.23, ch, fill=NAVY)
            add_text(slide, cx + 0.63, cy + 0.41, self.CARD_W - 0.93, 0.95, [{"runs": [(label, S(16, True, NAVY))]}], anchor="ctr")
            add_text(slide, cx + 0.63, cy + 1.41, self.CARD_W - 0.93, ch - 1.6,
                     [{"runs": [(text, S(FINDING_SIZE, False, BODY))], "spacing": LINE_SPACING}])


class References:
    COL = 17.67

    def __init__(self, refs, lang):
        self.refs, self.lang = refs, lang

    def _item_h(self, r):
        return text_h_cm([(f"[{r['no']}] ", True), (r["text"], False)], 18, self.COL, 1.0) + 0.12

    def _rows(self):
        return [self.refs[i:i + 2] for i in range(0, len(self.refs), 2)]

    def height(self, w):
        return 1.74 + sum(max(self._item_h(r) for r in row) for row in self._rows())

    def draw(self, slide, x, y, w):
        add_text(slide, x, y, 4.19, 1.4, [{"runs": [("REF", S(32, True, NAVY))]}], anchor="ctr")
        add_text(slide, x + 3.96, y, 31.85, 1.4,
                 [{"runs": [("참고문헌" if self.lang == "ko" else "References", S(32, True, INK))]}], anchor="ctr")
        rule(slide, x, y + 1.28, w)
        cy = y + 1.74
        for row in self._rows():
            rh = max(self._item_h(r) for r in row)
            for j, r in enumerate(row):
                add_text(slide, x + j * (w - self.COL), cy, self.COL, rh,
                         [{"runs": [(f"[{r['no']}] ", S(18, True, NAVY)), (r["text"], S(18, False, BODY))]}])
            cy += rh


# ── 헤더 ──────────────────────────────────────────────────────────────
WORDS = {
    "ko": {"presenter": "(발표)", "co_first": "* 공동 제1저자", "corresponding": "** 교신저자"},
    "en": {"presenter": " (presenter)", "co_first": "* Co-first author", "corresponding": "** Corresponding author"},
}


def draw_header(slide, meta, lang="ko"):
    """ko: 윗줄 = 영문 제목(작게), 큰 제목 = 국문.  en(해외 학회): 국문 없이 영문 제목만 크게."""
    report = []
    main_t = meta["title"]["ko"] if lang == "ko" else meta["title"]["en"]
    if lang == "ko":
        sub_t = meta["title"]["en"]
        sub_size = next((s for s in (32, 28, 24) if count_lines([(sub_t, False)], s, 49.75, FONT_DATA) == 1), 24)
        sub_lines = count_lines([(sub_t, False)], sub_size, 49.75, FONT_DATA)
        sub_h = sub_lines * sub_size * line_factor(FONT_DATA) * PT_CM
        add_text(slide, 16.13, 7.06, 49.75, sub_h, [{"runs": [(sub_t, S(sub_size, False, INK, FONT_DATA))]}], name="Title sub")
        ko_y = 7.06 + sub_h + 0.95
        report.append(f"제목 윗줄: {sub_size}pt {sub_lines}줄")
    else:
        ko_y = 7.5
    # ko: 2줄 이내에서 가장 큰 크기. en: 윗줄이 없으니 60pt 이상이면 3줄까지 허용
    sizes = (72, 64, 60, 56, 52, 48) if lang == "ko" else (56, 52, 48)
    for ko_size in sizes:
        lines = count_lines([(main_t, True)], ko_size, 50.85)
        ko_h = lines * ko_size * line_factor() * PT_CM
        if lines <= 2 or (lang == "en" and lines <= 3):
            break
    add_text(slide, 16.13, ko_y, 50.85, ko_h, [{"runs": [(main_t, S(ko_size, True, INK))]}], name="Title main")
    report.append(f"큰 제목: {ko_size}pt {lines}줄")

    affs = meta["affiliations"]
    runs = []
    for i, a in enumerate(meta["authors"]):
        if i:
            runs.append(("  ·  ", S(32, True, INK)))
        mark = ("*" if a.get("co_first") else "") + (" **" if a.get("corresponding") else "")
        sup = str(a.get("affiliation", 0) + 1) if len(affs) > 1 else ""
        runs.append((a["name"] + sup + mark + (WORDS[lang]["presenter"] if a.get("presenter") else ""), S(32, True, INK)))
    legend = []
    if any(a.get("co_first") for a in meta["authors"]):
        legend.append(WORDS[lang]["co_first"])
    if any(a.get("corresponding") for a in meta["authors"]):
        legend.append(WORDS[lang]["corresponding"])
    aff_text = "   ".join(f"{i + 1} {a}" if len(affs) > 1 else a for i, a in enumerate(affs))
    line2 = aff_text + ("        " + "  ".join(legend) if legend else "")
    au_y = ko_y + ko_h + 0.4
    segs = [(t, True) for t, _ in runs]
    au_h = (count_lines(segs, 32, 50.85) * 32 + count_lines([(line2, False)], 24, 50.85) * 24) * line_factor() * 1.5 * PT_CM
    add_text(slide, 16.6, au_y, 50.85, au_h,
             [{"runs": runs, "spacing": 1.5}, {"runs": [(line2, S(24, False, BODY))], "spacing": 1.5}], name="Authors")
    bottom = au_y + au_h
    if bottom > TOP_MAX - 0.3:
        report.append(f"[경고] 헤더가 본문 시작선을 넘음: {bottom:.2f} cm > {TOP_MAX - 0.3:.2f} cm")
    return report, bottom


# ── 배치 ──────────────────────────────────────────────────────────────
def build_blocks(doc, base_dir):
    lang = doc["language"]
    blocks = [AbstractCard(doc["abstract"]["text"], lang)]
    fig_no = tab_no = 0

    def conv(b, sec_no, sub_counter):
        nonlocal fig_no, tab_no
        t = b["type"]
        if t == "paragraph":
            return [Paragraph(b["text"], b.get("lead"))]
        if t == "figure":
            fig_no += 1
            return [FigureBlock(fig_no, b, base_dir, lang)]
        if t == "table":
            tab_no += 1
            return [TableBlock(tab_no, b)]
        if t == "card":
            return [CardBlock(b)]
        if t == "subsection":
            sub_counter[0] += 1
            out = [SubHeader(f"{sec_no}.{sub_counter[0]}", b["title"])]
            for c in b["blocks"]:
                out += conv(c, sec_no, sub_counter)
            return out
        raise ValueError(t)

    for i, s in enumerate(doc["sections"], 1):
        blocks.append(SectionHeader(f"{i:02d}", s["heading"]["main"], s["heading"].get("sub", "")))
        counter = [0]
        for b in s["blocks"]:
            blocks += conv(b, i, counter)
    return blocks


FILL_SLACK = 1.5      # 단별 남는 공간 목표 상한 (cm)
OVERFLOW_TOL = 0.1    # 이 정도 초과는 반올림 오차로 보고 넘침으로 치지 않음 (cm)
MAX_EXTRA_GAP = 1.8   # 섹션 경계 간격의 추가 상한 (블록 사이는 1/3, 소절 앞은 2/3)


def _groups(blocks):
    """keep_with_next 블록은 다음 블록과 한 묶음으로."""
    groups, cur = [], []
    for b in blocks:
        cur.append(b)
        if not b.keep_with_next:
            groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)
    return groups


def _col_height(groups):
    h = 0.0
    for i, g in enumerate(groups):
        if i:
            h += g[0].gap_before
        h += sum(b.height(COL_W) for b in g) + BLOCK_GAP * (len(g) - 1)
    return h


def _gap_weight(g):
    """남는 공간은 섹션 경계에 가장 많이, 소절 앞에 그다음, 블록 사이에 조금."""
    return 3 if isinstance(g[0], SectionHeader) else 2 if isinstance(g[0], SubHeader) else 1


def _place_column(groups, col, limit, placed):
    """한 단에 묶음들을 쌓고, 남는 공간을 묶음 사이 간격에 가중치대로 나눈다."""
    free = limit - TOP - _col_height(groups)
    weights = [_gap_weight(g) for g in groups[1:]]
    unit = max(0.0, min(free / sum(weights), MAX_EXTRA_GAP / 3)) if weights else 0.0
    y = TOP
    for i, g in enumerate(groups):
        if i:
            y += g[0].gap_before + unit * _gap_weight(g)
        for k, b in enumerate(g):
            if k:
                y += BLOCK_GAP
            placed.append((b, col, y))
            y += b.height(COL_W)
    return y


def layout(blocks, right_limit):
    """모든 나눔 위치를 시도해 두 단이 모두 들어가고 남는 공간이 가장 비슷한 지점을 고른다."""
    groups = _groups(blocks)
    best = None
    for split in range(1, len(groups) + 1):
        left, right = groups[:split], groups[split:]
        lfree = BOTTOM - TOP - _col_height(left)
        rfree = right_limit - TOP - _col_height(right)
        fits = lfree >= 0 and rfree >= 0
        score = (0 if fits else 1, abs(lfree - rfree) if fits else -min(lfree, rfree))
        if best is None or score < best[0]:
            best = (score, split, lfree, rfree)
    _, split, lfree, rfree = best
    placed, warnings = [], []
    _place_column(groups[:split], 0, BOTTOM, placed)
    _place_column(groups[split:], 1, right_limit, placed)
    if lfree < -OVERFLOW_TOL:
        warnings.append(f"[넘침] 왼쪽 단 {-lfree:.2f} cm 초과 → 내용을 줄여야 해요")
    if rfree < -OVERFLOW_TOL:
        warnings.append(f"[넘침] 오른쪽 단 {-rfree:.2f} cm 초과 → 내용을 줄여야 해요")
    return placed, warnings, (lfree, rfree)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("json")
    ap.add_argument("-o", "--out")
    ap.add_argument("--template", default=str(TEMPLATE))
    args = ap.parse_args()

    jpath = Path(args.json).resolve()
    doc = json.loads(jpath.read_text(encoding="utf-8"))
    out = Path(args.out) if args.out else ROOT / "output" / (jpath.name.replace(".poster.json", "") + ".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(args.template)
    slide = prs.slides[0]
    for shp in list(slide.shapes):
        if shp.name not in KEEP_SHAPES:
            shp._element.getparent().remove(shp._element)
    for rId, rel in list(slide.part.rels.items()):
        if rel.reltype.endswith("/chart"):
            slide.part.drop_rel(rId)

    global BODY_FONT, TOP
    BODY_FONT = FONT_DATA if doc["language"] == "en" else FONT
    report, header_bottom = draw_header(slide, doc["meta"], doc["language"])
    TOP = min(TOP_MAX, header_bottom + HEADER_GAP)
    report.append(f"본문 시작선: {TOP:.2f} cm (양식 기본 {TOP_MAX} cm)")

    lang = doc["language"]
    refs = References(doc["references"], lang)
    concl = Conclusion(doc["conclusion"], lang)
    ref_y = BOTTOM - refs.height(COL_W)
    concl_y = ref_y - 1.74 - concl.height(COL_W)
    right_limit = concl_y - 1.0

    blocks = build_blocks(doc, jpath.parent)
    placed, warnings, (lfree, rfree) = layout(blocks, right_limit)
    for b, col, y in placed:
        b.draw(slide, COL_X[col], y, COL_W)
    concl.draw(slide, COL_X[1], concl_y, COL_W)
    refs.draw(slide, COL_X[1], ref_y, COL_W)
    rule(slide, COL_X[0], 112.32, COL_X[1] + COL_W - COL_X[0], color=PANEL_LINE)

    prs.save(out)

    print(f"저장: {out}")
    for r in report:
        print(r)
    left_end = max([y + b.height(COL_W) for b, c, y in placed if c == 0], default=TOP)
    right_end = max([y + b.height(COL_W) for b, c, y in placed if c == 1], default=TOP)
    print(f"왼쪽 단: 내용 끝 {left_end:.2f} cm (한계 {BOTTOM:.2f}) · 간격 조정 전 여유 {lfree:.2f} cm")
    print(f"오른쪽 단: 내용 끝 {right_end:.2f} cm (한계 {right_limit:.2f}) · 간격 조정 전 여유 {rfree:.2f} cm")
    if lfree > FILL_SLACK and rfree < 0 and lfree + rfree > -FILL_SLACK:
        print(f"[배치] 전체 분량은 맞지만 단 경계의 블록이 커서 왼쪽 단으로 못 넘어가요. "
              f"경계 근처에 {lfree:.1f} cm 이하의 작은 블록(문단·카드)을 큰 표·그림 앞으로 옮겨 보세요")
    for name, free in (("왼쪽", lfree), ("오른쪽", rfree)):
        if free > FILL_SLACK:
            print(f"[여유] {name} 단이 {free:.1f} cm 비어요 (목표 0–{FILL_SLACK:.1f} cm) → 원문에서 문단·표 행·그림을 되살려 채우세요")
    print(f"결론 박스 y={concl_y:.2f} h={concl.height(COL_W):.2f} / 참고문헌 y={ref_y:.2f} h={refs.height(COL_W):.2f}")
    for b, col, y in placed:
        print(f"  {'L' if col == 0 else 'R'} y={y:6.2f} h={b.height(COL_W):5.2f}  {type(b).__name__}")
    for w in warnings:
        print(w)
    return 0


if __name__ == "__main__":
    sys.exit(main())
