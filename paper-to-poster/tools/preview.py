"""pptx 포스터 → PNG 미리보기 (LibreOffice 없이 근사 렌더링).

사용법:  python tools/preview.py output/xxx.pptx [-o output/xxx.png] [--scale 20]

- 도형 채움·테두리, 텍스트(줄바꿈 포함), 표, PNG/JPG 그림을 그린다. SVG 로고는 회색 원으로 대신한다.
- 글꼴은 fonts/ 의 나눔고딕·Pretendard 실제 파일로 그린다. 텍스트가 상자보다 길면 빨간 테두리로 표시하고 목록을 출력한다.
"""
import argparse
import io
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

PT_CM = 2.54 / 72
FONTS = {}


FONT_DIR = Path(__file__).resolve().parent.parent / "fonts"
FONT_FILES = {
    ("NANUM", False): "NanumGothic-Regular.ttf", ("NANUM", True): "NanumGothic-Bold.ttf",
    ("PRETENDARD", False): "Pretendard-Regular.otf", ("PRETENDARD", True): "Pretendard-Bold.otf",
}


def family_key(name):
    return "PRETENDARD" if name and "pretendard" in name.lower() else "NANUM"


def font(px, bold, family="NANUM"):
    key = (max(1, int(round(px))), bold, family)
    if key not in FONTS:
        FONTS[key] = ImageFont.truetype(str(FONT_DIR / FONT_FILES[(family, bold)]), key[0])
    return FONTS[key]


def rgb(fill):
    try:
        if fill.type == 1:  # solid
            return "#" + str(fill.fore_color.rgb)
    except Exception:
        pass
    return None


def run_props(run, default_pt=18):
    f = run.font
    size = f.size.pt if f.size else default_pt
    color = "#" + str(f.color.rgb) if f.color and f.color.type is not None else "#000000"
    return size, bool(f.bold), color, family_key(f.name)


def layout_text(tf, width_px, scale):
    """문단·런을 단어 단위로 줄바꿈 → [(y_offset, [(x, word, font, color)])], total_h"""
    lines, y = [], 0.0
    for p in tf.paragraphs:
        runs = [r for r in p.runs if r.text]
        spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
        after = (p.space_after.pt if p.space_after is not None else 0) * PT_CM * scale
        if not runs:
            y += 18 * PT_CM * scale * 1.2
            continue
        cur, x, line_h = [], 0.0, 0.0
        for r in runs:
            size, bold, color, fam = run_props(r)
            fnt = font(size * PT_CM * scale, bold, fam)
            lh = size * PT_CM * scale * (1.25 if fam == "PRETENDARD" else 1.2) * spacing
            words = r.text.split(" ")
            for i, w in enumerate(words):
                token = (" " if i > 0 else "") + w
                tw = fnt.getlength(token)
                if x + tw > width_px and cur:
                    lines.append((y, cur, p.alignment))
                    y += line_h
                    cur, x, line_h = [], 0.0, 0.0
                    token, tw = w, fnt.getlength(w)
                cur.append((x, token, fnt, color))
                x += tw
                line_h = max(line_h, lh)
        if cur:
            lines.append((y, cur, p.alignment))
            y += line_h
        y += after
    return lines, y


def draw_text_frame(d, tf, x, y, w, h, scale, anchor_mid=False):
    lines, total = layout_text(tf, w, scale)
    oy = y + (h - total) / 2 if anchor_mid and total < h else y
    for ly, toks, align in lines:
        line_w = (toks[-1][0] + toks[-1][2].getlength(toks[-1][1])) if toks else 0
        shift = 0
        if align is not None and int(align) == 3:  # right
            shift = w - line_w
        elif align is not None and int(align) == 2:  # center
            shift = (w - line_w) / 2
        for tx, tok, fnt, color in toks:
            d.text((x + shift + tx, oy + ly), tok, font=fnt, fill=color)
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("-o", "--out")
    ap.add_argument("--scale", type=float, default=20.0, help="px per cm")
    a = ap.parse_args()
    prs = Presentation(a.pptx)
    sc = a.scale
    cm = lambda emu: Emu(emu).cm * sc
    W, H = int(cm(prs.slide_width)), int(cm(prs.slide_height))
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    overflow = []

    def walk(shapes):
        for s in shapes:
            if s.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(s.shapes)
                continue
            x, y, w, h = cm(s.left), cm(s.top), cm(s.width), cm(s.height)
            if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    pic = Image.open(io.BytesIO(s.image.blob)).convert("RGB").resize((max(1, int(w)), max(1, int(h))))
                    img.paste(pic, (int(x), int(y)))
                except Exception:
                    d.ellipse([x, y, x + w, y + h], fill="#D0D3DB")
                continue
            if s.has_table if hasattr(s, "has_table") else False:
                tbl = s.table
                cy = y
                for r in tbl.rows:
                    rh = cm(r.height)
                    cx = x
                    for ci, cell in enumerate(r.cells):
                        cw = cm(tbl.columns[ci].width)
                        d.rectangle([cx, cy, cx + cw, cy + rh], fill=rgb(cell.fill) or "white", outline="#DDE0E7")
                        pad = 0.25 * sc
                        th = draw_text_frame(d, cell.text_frame, cx + pad, cy, cw - 2 * pad, rh, sc, anchor_mid=True)
                        if th > rh + 2:
                            overflow.append(f"표 셀 '{cell.text[:20]}' {th / sc:.2f}cm > {rh / sc:.2f}cm")
                            d.rectangle([cx, cy, cx + cw, cy + rh], outline="red", width=3)
                        cx += cw
                    cy += rh
                continue
            fill = rgb(s.fill) if hasattr(s, "fill") else None
            line = None
            try:
                if s.line.fill.type == 1:
                    line = "#" + str(s.line.color.rgb)
            except Exception:
                pass
            if fill or line:
                d.rectangle([x, y, x + w, y + h], fill=fill, outline=line)
            if s.has_text_frame and s.text_frame.text.strip():
                anchor_mid = s.text_frame.vertical_anchor is not None and int(s.text_frame.vertical_anchor) == 3
                th = draw_text_frame(d, s.text_frame, x, y, w, h, sc, anchor_mid)
                if th > h + 0.15 * sc:
                    overflow.append(f"'{s.text_frame.text[:24]}…' 텍스트 {th / sc:.2f}cm > 상자 {h / sc:.2f}cm")
                    d.rectangle([x, y, x + w, y + th], outline="red", width=4)

    walk(prs.slides[0].shapes)
    out = Path(a.out) if a.out else Path(a.pptx).with_suffix(".png")
    img.save(out)
    print(f"미리보기: {out} ({W}x{H}px)")
    print(f"넘친 텍스트: {len(overflow)}개")
    for o in overflow:
        print("  -", o)


if __name__ == "__main__":
    sys.exit(main())
