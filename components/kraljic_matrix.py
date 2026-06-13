"""Kraljic purchasing matrix — supplier items across supply risk (Y) and profit impact (X).

A self-contained 2x2 procurement framework: profit impact runs left→right and supply
risk runs bottom→top, giving four item categories — Non-critical (low risk / low impact),
Leverage (low risk / high impact), Bottleneck (high risk / low impact), and Strategic
(high risk / high impact). Each cell carries a KO category name, an EN caption, a one-line
sourcing strategy, and category examples. One cell — the items that warrant the most
management attention — is highlighted in solid teal ACCENT and the other three stay a
neutral faint grey, so the message lands at presentation size.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Quadrant content, keyed by (high_risk, high_impact):
#   (ko name, en caption, default sourcing strategy)
_QUAD = {
    (False, False): ("비핵심 품목", "Non-critical", "효율적 처리·재고 단순화"),
    (False, True):  ("레버리지 품목", "Leverage", "경쟁 입찰로 단가 절감"),
    (True,  False): ("병목 품목", "Bottleneck", "복수 공급선·안전재고 확보"),
    (True,  True):  ("전략 품목", "Strategic", "장기 파트너십·공동 개발"),
}


def add_kraljic(slide, left, top, width, height, examples=None, highlight=None,
                x_title="수익 영향 →", y_title="공급 리스크 →",
                x_labels=("낮음", "높음"),
                y_labels=("높음", "낮음")):
    """Draw a Kraljic purchasing matrix inside the (left, top, width, height) box.

    examples: optional dict mapping a quadrant key to a one-line example string shown
        under the sourcing strategy. Keys are either (high_risk, high_impact) bool tuples
        OR the EN category name ("Strategic", "Leverage", ...). Missing examples are fine.
    highlight: the quadrant to draw in solid ACCENT (the items needing most attention).
        Accepts a (high_risk, high_impact) bool tuple OR the EN name. Default = Strategic.
    x_labels / y_labels: axis tick captions; y_labels are top→bottom (high risk on top).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    examples = examples or {}

    # ── normalise highlight to a (high_risk, high_impact) key ──────────────────
    _name_to_key = {en: k for k, (_, en, _) in _QUAD.items()}
    if highlight is None:
        hi_key = (True, True)                     # Strategic by default
    elif isinstance(highlight, str):
        hi_key = _name_to_key.get(highlight, (True, True))
    else:
        hi_key = (bool(highlight[0]), bool(highlight[1]))

    def _ex(key, en):
        return examples.get(key) or examples.get(en) or ""

    # ── plot frame: gutters for the rotated Y title and the X title + ticks ────
    pad_l = int(Inches(0.34))      # Y-axis title (rotated)
    pad_yt = int(Inches(0.60))     # Y tick captions (high/low risk)
    pad_b = int(Inches(0.34))      # X-axis title
    pad_xt = int(Inches(0.30))     # X tick captions (low/high impact)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2

    # ── four cells: faint grey background, highlight cell gets solid ACCENT ────
    # grid index: col 0 = low impact, col 1 = high impact
    #             row 0 = high risk (top), row 1 = low risk (bottom)
    for col in (0, 1):
        high_impact = (col == 1)
        for row in (0, 1):
            high_risk = (row == 0)
            key = (high_risk, high_impact)
            ko, en, strat = _QUAD[key]
            is_hi = (key == hi_key)
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 1 else col_w
            ch = (pb - cy) if row == 1 else row_h

            # ONE teal ACCENT marks the focus cell; the rest stay a neutral faint
            # grey so the shading reads as "priority", not as a risk scale.
            fill = Palette.ACCENT if is_hi else Palette.GREY_100
            add_rect(slide, cx, cy, cw, ch, fill=fill,
                     line=Palette.WHITE, line_w=Pt(2))

            # text colour: white on the saturated highlight, else dark ink.
            ko_color = Palette.WHITE if is_hi else Palette.INK
            en_color = Palette.WHITE if is_hi else Palette.GREY_900
            inset = int(Inches(0.16))
            tw = cw - 2 * inset
            # category name (KO bold) + EN caption, top-left of the cell
            add_text(slide, cx + inset, cy + inset, tw, int(Inches(0.34)),
                     ko, size=14, bold=True, color=ko_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            add_text(slide, cx + inset, cy + inset + int(Inches(0.32)), tw,
                     int(Inches(0.24)), en, size=10, bold=False, color=en_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            # sourcing strategy + category examples, lower-left of the cell
            ex = _ex(key, en)
            body = strat if not ex else f"{strat}\n예) {ex}"
            body_color = Palette.WHITE if is_hi else Palette.GREY_900
            add_text(slide, cx + inset, cy + ch - int(Inches(0.82)),
                     tw, int(Inches(0.70)), body, size=10.5, bold=False,
                     color=body_color, align=PP_ALIGN.LEFT,
                     anchor=MSO_ANCHOR.BOTTOM)

    # ── frame outline over the cells (covers the inner seams cleanly) ─────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))

    # ── X tick captions (low / high impact) below the grid ─────────────────────
    for col, cap in enumerate(x_labels):
        add_text(slide, pl + col * col_w, pb + int(Inches(0.02)), col_w,
                 pad_xt, cap, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── Y tick captions (high risk on top, low below) ──────────────────────────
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
        yt.text_frame.word_wrap = False          # keep "공급 리스크 →" on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.26)),
                 x_title, size=11, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "공급 리스크와 수익 영향이 모두 큰 전략 품목에 구매 역량을 집중해야 한다",
                     kicker="구매 포트폴리오", source="출처: 예시 데이터 · 음영 = 집중 관리 대상")
    add_kraljic(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                examples={
                    "Non-critical": "사무용품, 소모품",
                    "Leverage":     "표준 원자재, 포장재",
                    "Bottleneck":   "특수 부품, 첨가제",
                    "Strategic":    "핵심 반도체, 구동 모터",
                },
                highlight="Strategic")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "전략 품목(핵심 반도체·구동 모터)은 공급 리스크와 수익 영향이 모두 커 "
                "장기 파트너십과 공동 개발로 안정적 공급을 확보해야 한다. "
                "레버리지 품목은 경쟁 입찰로 단가를 낮춘다.")
