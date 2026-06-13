"""Porter's generic strategies — competitive advantage (X) × competitive scope (Y).

A self-contained 2x2 framework (no native chart): the box is split by a faint cross
into four cells naming the four generic strategies a firm can pursue. Competitive
advantage runs left→right (Low Cost → Differentiation), competitive scope runs
bottom→top (Narrow → Broad), giving — Cost Leadership (broad / low cost),
Differentiation (broad / differentiation), Cost Focus (narrow / low cost), and
Differentiation Focus (narrow / differentiation). One strategy — the chosen position —
is highlighted in solid teal ACCENT and the other three cells stay a neutral faint
grey, so the shading reads as "where to compete" (the strategic choice), not as a
scale, and the message lands at presentation size.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Quadrant content, keyed by (broad_scope, low_cost):
#   (ko title, en caption)
_QUAD = {
    (True,  True):  ("원가 우위",     "Cost Leadership"),
    (True,  False): ("차별화",        "Differentiation"),
    (False, True):  ("원가 집중",     "Cost Focus"),
    (False, False): ("차별화 집중",   "Differentiation Focus"),
}


def add_porter_generic(slide, left, top, width, height, strategies=None, highlight=None,
                       x_title="경쟁우위 →", y_title="경쟁범위 →",
                       x_labels=("저원가", "차별화"),
                       y_labels=("넓은 시장", "좁은 시장")):
    """Draw Porter's generic strategies matrix inside the (left, top, width, height) box.

    strategies: optional dict mapping a quadrant key to a one-line note shown under the
        strategy name. Keys are either (broad_scope, low_cost) bool tuples or the EN
        strategy name ("Cost Leadership", ...). Missing notes are fine.
    highlight: the cell to draw in solid ACCENT (the chosen position). Accepts a
        (broad_scope, low_cost) bool tuple OR the EN name. Default = Cost Leadership.
    x_labels / y_labels: axis tick captions; y_labels are top→bottom (broad market on top).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    strategies = strategies or {}

    # ── normalise highlight to a (broad_scope, low_cost) key ───────────────────
    _name_to_key = {en: k for k, (_, en) in _QUAD.items()}
    if highlight is None:
        hi_key = (True, True)                     # Cost Leadership by default
    elif isinstance(highlight, str):
        hi_key = _name_to_key.get(highlight, (True, True))
    else:
        hi_key = (bool(highlight[0]), bool(highlight[1]))

    def _note(key, en):
        return strategies.get(key) or strategies.get(en) or ""

    # ── plot frame: gutters for the rotated Y title and the X title + ticks ────
    pad_l = int(Inches(0.34))      # Y-axis title (rotated)
    pad_yt = int(Inches(0.92))     # Y tick captions (broad/narrow market)
    pad_b = int(Inches(0.34))      # X-axis title
    pad_xt = int(Inches(0.30))     # X tick captions (low cost/differentiation)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2

    # ── four cells: faint grey background, highlight cell gets solid ACCENT ────
    # grid index: col 0 = low cost,    col 1 = differentiation
    #             row 0 = broad (top),  row 1 = narrow (bottom)
    for col in (0, 1):
        low_cost = (col == 0)
        for row in (0, 1):
            broad_scope = (row == 0)
            key = (broad_scope, low_cost)
            ko, en = _QUAD[key]
            is_hi = (key == hi_key)
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 1 else col_w
            ch = (pb - cy) if row == 1 else row_h

            # ONE teal ACCENT marks the chosen position; the rest stay a
            # neutral faint grey so the shading reads as "the choice", not a scale.
            fill = Palette.ACCENT if is_hi else Palette.GREY_100
            add_rect(slide, cx, cy, cw, ch, fill=fill,
                     line=Palette.WHITE, line_w=Pt(2))

            # text colour: white on the saturated highlight, else dark ink.
            ko_color = Palette.WHITE if is_hi else Palette.INK
            en_color = Palette.WHITE if is_hi else Palette.GREY_900
            inset = int(Inches(0.16))
            tw = cw - 2 * inset
            # strategy name (KO bold) + EN caption, top-left of the cell
            add_text(slide, cx + inset, cy + inset, tw, int(Inches(0.34)),
                     ko, size=14, bold=True, color=ko_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            add_text(slide, cx + inset, cy + inset + int(Inches(0.32)), tw,
                     int(Inches(0.24)), en, size=10, bold=False, color=en_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            # optional one-line note, lower-left of the cell
            note = _note(key, en)
            if note:
                note_color = Palette.WHITE if is_hi else Palette.GREY_900
                add_text(slide, cx + inset, cy + ch - int(Inches(0.78)),
                         tw, int(Inches(0.66)), note, size=10.5, bold=False,
                         color=note_color, align=PP_ALIGN.LEFT,
                         anchor=MSO_ANCHOR.BOTTOM)

    # ── frame outline over the cells (covers the inner seams cleanly) ──────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))

    # ── X tick captions (low cost / differentiation) below the grid ────────────
    for col, cap in enumerate(x_labels):
        add_text(slide, pl + col * col_w, pb + int(Inches(0.02)), col_w,
                 pad_xt, cap, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── Y tick captions (broad market on top, narrow below) ────────────────────
    for row, cap in enumerate(y_labels):
        add_text(slide, left + pad_l, pt + row * row_h,
                 pad_yt - int(Inches(0.06)), row_h, cap, size=11, bold=True,
                 color=Palette.GREY_900, align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)

    # ── axis titles: Y rotated up the far-left gutter, X along the bottom ──────
    if y_title:
        # Build the box horizontal (width spans the plot height, a comfortable
        # line-height as thickness) then rotate 270° about its centre, which sits
        # in the middle of the left gutter and vertically centred on the plot.
        bw, bh = ph, int(Inches(0.4))
        bx = left + int(pad_l / 2) - int(bw / 2)
        by = pt + int(ph / 2) - int(bh / 2)
        yt = add_text(slide, bx, by, bw, bh, y_title, size=11, bold=True,
                      color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        yt.text_frame.word_wrap = False          # keep "경쟁범위 →" on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.26)),
                 x_title, size=11, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "표준화·규모의 경제로 업계 최저 원가를 달성하는 원가 우위 전략에 집중해야 한다",
                     kicker="본원적 경쟁전략", source="출처: 예시 데이터 · 음영 = 선택한 전략")
    add_porter_generic(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.7),
                       strategies={
                           "Cost Leadership":       "표준화·규모의 경제로 최저 원가",
                           "Differentiation":       "프리미엄 브랜드·기술 차별화",
                           "Cost Focus":            "특정 세그먼트 저가 공략",
                           "Differentiation Focus": "니치 시장 맞춤형 프리미엄",
                       },
                       highlight="Cost Leadership")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "넓은 시장을 대상으로 최저 원가를 확보하는 원가 우위에 자원을 집중하라. "
                "어중간한 포지션(stuck in the middle)은 경쟁력을 잃으므로 한 전략을 명확히 선택해야 한다.")
