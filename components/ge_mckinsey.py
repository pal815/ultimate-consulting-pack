"""GE-McKinsey nine-box matrix — portfolio prioritisation on two composite axes.

A 3x3 grid: the vertical axis is industry attractiveness (High at top → Low at
bottom), the horizontal axis is competitive strength (High at left → Low at right,
the standard GE convention). The nine cells split into three diagonal zones —
invest/grow (top-left), hold/selective (centre anti-diagonal), harvest/divest
(bottom-right) — shaded from an ACCENT tint down to grey so the eye reads the
priority gradient. Each business is an OVAL bubble sized by its magnitude (e.g.
revenue) and dropped into its cell; the priority business is highlighted in ACCENT,
the rest muted. Self-contained: bubbles are drawn shapes, not a native chart.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _tint(target, frac):
    """Interpolate WHITE -> target by frac in [0,1]; returns an RGBColor."""
    from pptx.dml.color import RGBColor
    f = max(0.0, min(1.0, float(frac)))
    base = Palette.WHITE
    r = int(round(base[0] + (target[0] - base[0]) * f))
    g = int(round(base[1] + (target[1] - base[1]) * f))
    b = int(round(base[2] + (target[2] - base[2]) * f))
    return RGBColor(r, g, b)


def _zone(col, row):
    """col, row in 0..2 measured from the top-left cell. Returns zone name."""
    s = col + row
    if s <= 1:
        return "invest"
    if s == 2:
        return "hold"
    return "harvest"


def add_ge_mckinsey(slide, left, top, width, height, businesses, colors=None,
                    highlight=None, x_title="경쟁력", y_title="산업 매력도",
                    levels=("상", "중", "하"), show_legend=True):
    """Draw a GE-McKinsey nine-box matrix inside the (left, top, width, height) box.

    businesses: list of dicts
        {"label": str, "attractiveness": int(0..2), "strength": int(0..2),
         "size": float}
        attractiveness 2=High(top) 0=Low(bottom); strength 2=High(left) 0=Low(right);
        size scales the bubble area.
    highlight:  label drawn in ACCENT (defaults to the largest bubble).
    levels:     the three tick labels High→Low for both axes.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    businesses = list(businesses or [])

    # ── layout: a left/bottom gutter for axis labels, then the 3x3 plot ──────
    axis_w = int(Inches(0.62))    # left gutter: y-axis title + tick labels
    axis_h = int(Inches(0.52))    # bottom gutter: x-axis title + tick labels
    grid_x = left + axis_w
    grid_y = top
    grid_w = width - axis_w
    grid_h = height - axis_h
    cw = grid_w // 3
    ch = grid_h // 3
    # snap the grid to the integer cell size so borders meet exactly
    grid_w = cw * 3
    grid_h = ch * 3

    # ── zone fills: invest = strongest accent tint, harvest = palest ─────────
    zone_tint = {"invest": 0.30, "hold": 0.14, "harvest": 0.05}
    for row in range(3):          # row 0 = top (High attractiveness)
        for col in range(3):      # col 0 = left (High strength)
            z = _zone(col, row)
            cx = grid_x + col * cw
            cy = grid_y + row * ch
            add_rect(slide, cx, cy, cw, ch,
                     fill=_tint(Palette.ACCENT, zone_tint[z]),
                     line=Palette.WHITE, line_w=Pt(2))

    # outer frame on top of the cells (clean single border)
    add_rect(slide, grid_x, grid_y, grid_w, grid_h, fill=None,
             line=Palette.GREY_400, line_w=Pt(1))

    # ── axis tick labels (H / M / L) ─────────────────────────────────────────
    # Y: top→bottom = High→Low, rotated would be ideal but keep upright & compact
    for row in range(3):
        cy = grid_y + row * ch
        add_text(slide, left, cy, axis_w - int(Inches(0.08)), ch, levels[row],
                 size=10, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    # X: left→right = High→Low
    for col in range(3):
        cx = grid_x + col * cw
        add_text(slide, cx, grid_y + grid_h + int(Inches(0.02)), cw, int(Inches(0.24)),
                 levels[col], size=10, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── axis titles ──────────────────────────────────────────────────────────
    # X title under its tick row, centred on the grid
    add_text(slide, grid_x, grid_y + grid_h + int(Inches(0.24)), grid_w, int(Inches(0.26)),
             f"{x_title}  (높음 → 낮음)", size=11, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # Y title: vertical text reading bottom-to-top in the left gutter.
    # A textbox rotates about its own centre, so build a box whose CENTRE sits
    # at the gutter's centre, sized grid_h (long) x band (short). After a 270°
    # turn its long side runs vertically and fills the grid height.
    band = int(Inches(0.32))
    yc = grid_y + grid_h // 2                 # vertical centre of the grid
    xc = left + band // 2                     # gutter column centre
    ytb = add_text(slide, int(xc - grid_h // 2), int(yc - band // 2),
                   grid_h, band,
                   f"{y_title}  (높음 → 낮음)", size=11, bold=True,
                   color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE)
    ytb.rotation = 270

    # ── decide the highlight (explicit label, else largest bubble) ───────────
    hi_label = highlight
    if hi_label is None and businesses:
        hi_label = max(businesses, key=lambda b: b.get("size", 0))["label"]

    # ── bubbles: OVAL sized by sqrt(value) so AREA encodes magnitude ─────────
    sizes = [max(0.0, float(b.get("size", 0))) for b in businesses] or [1.0]
    smax = max(sizes) or 1.0
    cell_min = min(cw, ch)
    d_min = int(cell_min * 0.26)
    d_max = int(cell_min * 0.66)

    # group businesses by cell so multiple bubbles in one cell can be offset
    from collections import defaultdict
    cells = defaultdict(list)
    for b in businesses:
        col = 2 - int(max(0, min(2, b.get("strength", 1))))      # High strength → left col
        row = 2 - int(max(0, min(2, b.get("attractiveness", 1))))  # High attr → top row
        cells[(col, row)].append(b)

    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY]
    mi = 0
    for (col, row), group in cells.items():
        cx0 = grid_x + col * cw
        cy0 = grid_y + row * ch
        k = len(group)
        for j, b in enumerate(group):
            val = max(0.0, float(b.get("size", 0)))
            frac = (val / smax) ** 0.5
            d = int(d_min + (d_max - d_min) * frac)
            # spread multiple bubbles in one cell along a short horizontal row
            if k == 1:
                ox = 0.0
            else:
                step = (cw - d) * 0.6 / k
                ox = (j - (k - 1) / 2.0) * step
            bx = int(cx0 + (cw - d) / 2 + ox)
            by = int(cy0 + (ch - d) / 2)
            # keep the bubble inside its cell
            bx = max(cx0 + int(Pt(2)), min(bx, cx0 + cw - d - int(Pt(2))))
            by = max(cy0 + int(Pt(2)), min(by, cy0 + ch - d - int(Pt(2))))

            is_hi = (b.get("label") == hi_label)
            col_fill = Palette.ACCENT if is_hi else muted[mi % len(muted)]
            if not is_hi:
                mi += 1
            bub = add_rect(slide, bx, by, d, d, fill=col_fill,
                           line=Palette.WHITE, line_w=Pt(1.5),
                           shape=MSO_SHAPE.OVAL)
            # label sits just below the bubble, inside the cell
            lbl_y = min(by + d + int(Pt(1)), cy0 + ch - int(Inches(0.2)))
            # the highlighted bubble can land on a dark accent-tinted cell, so its
            # label uses NAVY (not ACCENT) to stay legible and consistent.
            add_text(slide, cx0, lbl_y, cw, int(Inches(0.2)), b.get("label", ""),
                     size=9.5, bold=is_hi,
                     color=Palette.NAVY if is_hi else Palette.GREY_900,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── zone legend (invest / hold / harvest) ────────────────────────────────
    if show_legend:
        # trailing spaces pad add_legend's len-based label width so the CJK
        # labels never wrap to a second line.
        names = ["투자·성장   ", "선택·유지   ", "수확·철수   "]
        cols = [_tint(Palette.ACCENT, 0.30), _tint(Palette.ACCENT, 0.14),
                _tint(Palette.ACCENT, 0.05)]
        add_legend(slide, grid_x, top + height + int(Inches(0.12)), names, cols,
                   swatch=Pt(11), gap=Inches(0.20), size=10)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "클라우드는 매력도·경쟁력 모두 최상위로 최우선 투자 대상이다",
                     kicker="사업 포트폴리오 (GE-맥킨지 9박스)",
                     source="출처: 예시 데이터 · 버블 크기 = 매출(억원)")
    # attractiveness/strength: 2=상(High), 1=중, 0=하(Low)
    businesses = [
        {"label": "클라우드", "attractiveness": 2, "strength": 2, "size": 920},
        {"label": "결제",     "attractiveness": 2, "strength": 1, "size": 610},
        {"label": "보안",     "attractiveness": 1, "strength": 2, "size": 540},
        {"label": "광고",     "attractiveness": 1, "strength": 1, "size": 430},
        {"label": "커머스",   "attractiveness": 1, "strength": 0, "size": 300},
        {"label": "단말",     "attractiveness": 0, "strength": 0, "size": 230},
    ]
    add_ge_mckinsey(slide, MARGIN, Inches(2.0), Inches(7.7), Inches(4.4),
                    businesses, highlight="클라우드")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "클라우드는 좌상단 최우선 투자 대상이며, 결제도 상단 투자존에 "
                "있어 자원을 집중하라. 단말은 우하단 수확존으로, 철수 또는 "
                "제휴를 검토해야 한다.")
