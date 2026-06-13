"""ADL life-cycle matrix — portfolio across industry maturity (X) and competitive position (Y).

The Arthur D. Little framework: a grid whose four COLUMNS are the industry life-cycle
stages (Embryonic → Growth → Mature → Aging) and whose five ROWS are the competitive
position bands (Dominant → Strong → Favourable → Tenable → Weak, strongest at the top).
Each cell carries a broad strategic posture — from "natural development" in the strong/
early cells (top-left) through "selective development" down to "withdraw" in the weak/
late cells (bottom-right) — so the grid is shaded from an ACCENT tint down to grey along
that diagonal and the eye reads the posture gradient. Each business unit is a DOT dropped
into its cell; the focus unit is highlighted in ACCENT, the rest muted navy/grey.
Self-contained: the grid and dots are drawn shapes, not a native chart.
"""
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _tint(target, frac):
    """Interpolate WHITE -> target by frac in [0,1]; returns an RGBColor."""
    f = max(0.0, min(1.0, float(frac)))
    base = Palette.WHITE
    r = int(round(base[0] + (target[0] - base[0]) * f))
    g = int(round(base[1] + (target[1] - base[1]) * f))
    b = int(round(base[2] + (target[2] - base[2]) * f))
    return RGBColor(r, g, b)


def add_adl_matrix(slide, left, top, width, height, businesses, colors=None,
                   highlight=None,
                   maturity=("태동기", "성장기", "성숙기", "쇠퇴기"),
                   positions=("지배적", "강력", "우위", "방어가능", "취약"),
                   x_title="산업 성숙도", y_title="경쟁 지위", show_legend=True):
    """Draw an ADL life-cycle matrix inside the (left, top, width, height) box.

    businesses: list of dicts
        {"label": str, "maturity": int(0..3), "position": int(0..4), ...}
        maturity 0=Embryonic(left) .. 3=Aging(right);
        position 0=Dominant(top) .. 4=Weak(bottom).
    highlight:  label drawn in ACCENT (defaults to the first business).
    maturity:   the four column captions (life-cycle stages), left→right.
    positions:  the five row captions (competitive bands), top→bottom.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    businesses = list(businesses or [])
    nc = len(maturity)            # columns = industry maturity (4)
    nr = len(positions)           # rows = competitive position (5)

    # ── layout: a left gutter for the row labels + Y title, a bottom gutter for
    #    the X tick row + title, and a header row for the maturity captions ──────
    axis_w = int(Inches(1.18))    # left gutter: Y-axis title band + row labels
    head_h = int(Inches(0.34))    # top header row: maturity stage captions
    axis_h = int(Inches(0.30))    # bottom gutter: X-axis title
    grid_x = left + axis_w
    grid_y = top + head_h
    grid_w = width - axis_w
    grid_h = height - head_h - axis_h
    cw = grid_w // nc
    ch = grid_h // nr
    # snap the grid to integer cell size so borders meet exactly
    grid_w = cw * nc
    grid_h = ch * nr

    # ── cell fills: posture gradient. Strength = strong position + early maturity
    #    (top-left) shades deepest ACCENT; weak + aging (bottom-right) palest. ────
    span = (nc - 1) + (nr - 1)
    for row in range(nr):         # row 0 = top (Dominant)
        for col in range(nc):     # col 0 = left (Embryonic)
            s = col + row                     # 0 = top-left .. span = bottom-right
            frac = 0.30 * (1 - s / span)      # 0.30 (strong) → 0.0 (weak)
            cx = grid_x + col * cw
            cy = grid_y + row * ch
            add_rect(slide, cx, cy, cw, ch,
                     fill=_tint(Palette.ACCENT, frac),
                     line=Palette.WHITE, line_w=Pt(2))

    # outer frame on top of the cells (clean single border)
    add_rect(slide, grid_x, grid_y, grid_w, grid_h, fill=None,
             line=Palette.GREY_400, line_w=Pt(1))

    # ── column headers: maturity stages across the top ────────────────────────
    for col in range(nc):
        cx = grid_x + col * cw
        add_text(slide, cx, top, cw, head_h, maturity[col], size=10.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)

    # ── row labels: competitive position down the left gutter ──────────────────
    for row in range(nr):
        cy = grid_y + row * ch
        add_text(slide, left + int(Inches(0.30)), cy,
                 axis_w - int(Inches(0.38)), ch, positions[row],
                 size=10, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # ── axis titles ────────────────────────────────────────────────────────────
    # X title under the grid, centred
    add_text(slide, grid_x, grid_y + grid_h + int(Inches(0.04)), grid_w,
             int(Inches(0.24)), f"{x_title}  (태동 → 쇠퇴)", size=10.5, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # Y title: vertical text reading bottom-to-top in the left edge of the gutter.
    # A textbox rotates about its centre, so build a box centred on the gutter's
    # left band, sized grid_h (long) x band (short); after 270° its long side runs
    # vertically and fills the grid height.
    band = int(Inches(0.30))
    yc = grid_y + grid_h // 2
    xc = left + band // 2
    ytb = add_text(slide, int(xc - grid_h // 2), int(yc - band // 2),
                   grid_h, band, f"{y_title}  (강 → 약)", size=10.5, bold=True,
                   color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE)
    ytb.rotation = 270

    # ── decide the highlight (explicit label, else the first business) ─────────
    hi_label = highlight
    if hi_label is None and businesses:
        hi_label = businesses[0].get("label")

    # ── dots: one per business, dropped into its (maturity, position) cell ─────
    # group by cell so several units in one cell are spread along a short row
    from collections import defaultdict
    cells = defaultdict(list)
    for b in businesses:
        col = int(max(0, min(nc - 1, b.get("maturity", 0))))
        row = int(max(0, min(nr - 1, b.get("position", 0))))
        cells[(col, row)].append(b)

    d = int(min(cw, ch) * 0.34)               # dot diameter (uniform — position, not size)
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY]
    mi = 0
    for (col, row), group in cells.items():
        cx0 = grid_x + col * cw
        cy0 = grid_y + row * ch
        k = len(group)
        for j, b in enumerate(group):
            # spread multiple dots in one cell along a short horizontal row
            if k == 1:
                ox = 0.0
            else:
                step = (cw - d) * 0.62 / k
                ox = (j - (k - 1) / 2.0) * step
            bx = int(cx0 + (cw - d) / 2 + ox)
            by = int(cy0 + (ch - d) / 2 - int(Inches(0.04)))
            # keep the dot inside its cell
            bx = max(cx0 + int(Pt(2)), min(bx, cx0 + cw - d - int(Pt(2))))
            by = max(cy0 + int(Pt(2)), min(by, cy0 + ch - d - int(Pt(2))))

            is_hi = (b.get("label") == hi_label)
            col_fill = Palette.ACCENT if is_hi else muted[mi % len(muted)]
            if not is_hi:
                mi += 1
            add_rect(slide, bx, by, d, d, fill=col_fill, line=Palette.WHITE,
                     line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
            # label sits just below the dot, inside the cell
            lbl_y = min(by + d + int(Pt(0.5)), cy0 + ch - int(Inches(0.2)))
            add_text(slide, cx0, lbl_y, cw, int(Inches(0.2)), b.get("label", ""),
                     size=9.5, bold=is_hi,
                     color=Palette.NAVY if is_hi else Palette.GREY_900,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── posture legend (natural / selective / withdraw) ────────────────────────
    if show_legend:
        # trailing spaces pad add_legend's len-based label width so CJK labels
        # never wrap to a second line.
        names = ["자연적 개발   ", "선택적 개발   ", "철수·회수   "]
        cols = [_tint(Palette.ACCENT, 0.30), _tint(Palette.ACCENT, 0.15),
                _tint(Palette.ACCENT, 0.04)]
        add_legend(slide, grid_x, top + height + int(Inches(0.10)), names, cols,
                   swatch=Pt(11), gap=Inches(0.20), size=10)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "클라우드는 성장기·지배적 지위로 자연적 개발 대상이며, 단말은 쇠퇴기·취약으로 철수를 검토해야 한다",
                     kicker="사업 포트폴리오 (ADL 라이프사이클 매트릭스)",
                     source="출처: 예시 데이터 · 점 = 사업 단위 위치")
    # maturity: 0=태동기 1=성장기 2=성숙기 3=쇠퇴기
    # position: 0=지배적 1=강력 2=우위 3=방어가능 4=취약
    businesses = [
        {"label": "클라우드", "maturity": 1, "position": 0},   # 성장기 · 지배적
        {"label": "결제",     "maturity": 2, "position": 1},   # 성숙기 · 강력
        {"label": "보안",     "maturity": 0, "position": 2},   # 태동기 · 우위
        {"label": "단말",     "maturity": 3, "position": 4},   # 쇠퇴기 · 취약
    ]
    add_adl_matrix(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                   businesses, highlight="클라우드")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "클라우드는 성장기에서 지배적 지위를 점해 자연적 개발로 점유를 "
                "확대하라. 보안은 태동기 우위로 선택적 육성하고, 단말(쇠퇴기·취약)은 "
                "철수 또는 제휴를 검토해야 한다.")
