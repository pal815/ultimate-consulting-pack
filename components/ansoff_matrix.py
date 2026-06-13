"""Ansoff matrix — growth strategy across products (X) and markets (Y) with risk shading.

A self-contained 2x2 framework: products (existing → new) run left→right, markets
(existing → new) run bottom→top, giving four growth strategies — Market Penetration
(existing product / existing market, lowest risk), Product Development (new product /
existing market), Market Development (existing product / new market), and Diversification
(new product / new market, highest risk). One strategy — the recommended move — is
highlighted in solid teal ACCENT and the other three cells stay a neutral faint grey,
so the shading reads as "where to grow first" (priority), not as a risk scale, and the
message lands at presentation size.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Quadrant content, keyed by (new_product, new_market):
#   (ko title, en caption, risk weight 0..1 used for the background tint)
_QUAD = {
    (False, False): ("시장 침투", "Market Penetration", 0.10),
    (True,  False): ("제품 개발", "Product Development", 0.45),
    (False, True):  ("시장 개척", "Market Development", 0.45),
    (True,  True):  ("다각화",   "Diversification",     0.85),
}


def add_ansoff(slide, left, top, width, height, strategies=None, highlight=None,
               x_title="제품 →", y_title="시장 →",
               x_labels=("기존 제품", "신규 제품"),
               y_labels=("신규 시장", "기존 시장")):
    """Draw an Ansoff growth matrix inside the (left, top, width, height) box.

    strategies: optional dict mapping a quadrant key to a one-line note shown under the
        strategy name. Keys are either ("existing"/"new" product, "existing"/"new" market)
        tuples or the EN strategy name ("Market Penetration", ...). Missing notes are fine.
    highlight: the quadrant to draw in solid ACCENT (the recommended move). Accepts a
        (new_product, new_market) bool tuple OR the EN name. Default = Diversification.
    x_labels / y_labels: axis tick captions; y_labels are top→bottom (new market on top).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    strategies = strategies or {}

    # ── normalise highlight to a (new_product, new_market) key ────────────────
    _name_to_key = {en: k for k, (_, en, _) in _QUAD.items()}
    if highlight is None:
        hi_key = (True, True)                     # Diversification by default
    elif isinstance(highlight, str):
        hi_key = _name_to_key.get(highlight, (True, True))
    else:
        hi_key = (bool(highlight[0]), bool(highlight[1]))

    def _note(key, en):
        return strategies.get(key) or strategies.get(en) or ""

    # ── plot frame: gutters for the rotated Y title and the X title + ticks ───
    pad_l = int(Inches(0.34))      # Y-axis title (rotated)
    pad_yt = int(Inches(0.92))     # Y tick captions (existing/new market)
    pad_b = int(Inches(0.34))      # X-axis title
    pad_xt = int(Inches(0.30))     # X tick captions (existing/new product)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2

    # ── four cells: risk-tinted background, highlight cell gets solid ACCENT ──
    # grid index: col 0 = existing product, col 1 = new product
    #             row 0 = new market (top),  row 1 = existing market (bottom)
    for col in (0, 1):
        new_product = (col == 1)
        for row in (0, 1):
            new_market = (row == 0)
            key = (new_product, new_market)
            ko, en, _risk = _QUAD[key]
            is_hi = (key == hi_key)
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 1 else col_w
            ch = (pb - cy) if row == 1 else row_h

            # ONE teal ACCENT marks the recommended cell; the rest stay a
            # neutral faint grey so the shading reads as "priority", not "risk".
            fill = Palette.ACCENT if is_hi else Palette.GREY_100
            add_rect(slide, cx, cy, cw, ch, fill=fill,
                     line=Palette.WHITE, line_w=Pt(2))

            # text colour: white on the saturated highlight, else dark ink.
            # EN caption uses GREY_900 (not GREY_600) so the sub-label clears
            # presentation-distance contrast on the faint GREY_100 cell —
            # GREY_600 read tone-on-tone against the light grey background.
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

    # ── frame outline over the cells (covers the inner seams cleanly) ─────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))

    # ── X tick captions (existing / new product) below the grid ───────────────
    for col, cap in enumerate(x_labels):
        add_text(slide, pl + col * col_w, pb + int(Inches(0.02)), col_w,
                 pad_xt, cap, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── Y tick captions (new market on top, existing below) ───────────────────
    for row, cap in enumerate(y_labels):
        add_text(slide, left + pad_l, pt + row * row_h,
                 pad_yt - int(Inches(0.06)), row_h, cap, size=11, bold=True,
                 color=Palette.GREY_900, align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)

    # ── axis titles: Y rotated up the far-left gutter, X along the bottom ─────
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
        yt.text_frame.word_wrap = False          # keep "시장 →" on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.26)),
                 x_title, size=11, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "기존 시장의 점유율 확대로 먼저 성장 동력을 확보한 뒤 다각화는 신중히 접근해야 한다",
                     kicker="성장 전략", source="출처: 예시 데이터 · 음영 = 권장 우선순위")
    add_ansoff(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.7),
               strategies={
                   "Market Penetration":  "가격·프로모션으로 재구매율 제고",
                   "Product Development":  "프리미엄 라인업 신규 출시",
                   "Market Development":   "동남아 신규 진출",
                   "Diversification":      "헬스케어 신사업 (고위험)",
               },
               highlight="Market Penetration")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "리스크가 가장 낮은 시장 침투에 자원을 집중해 단기 성장을 만든 뒤, "
                "그 현금흐름으로 다각화의 위험을 단계적으로 흡수하라.")
