"""Heatmap table — a matrix of cells color-shaded by value (custom shapes).

A grid of row × column cells where each cell's fill is interpolated from a light tint to
Palette.ACCENT by the cell's value (relative to the matrix max). Row/column headers and the
value sit on each cell. Use to surface where the hot spots are across two categorical axes
(e.g., region × product) at a glance — the eye lands on the darkest cells first.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    MARGIN)


# Lightest cells stop at a faint teal tint rather than pure white: with cells
# separated by white gaps (no fill on the slide background), a pure-white minimum
# cell is indistinguishable from a missing/hole cell. #D6EFF0 keeps the floor of the
# ramp visibly a (very pale) member of the teal family.
_RAMP_MIN = (0xD6, 0xEF, 0xF0)
# Thin light-grey cell border so even the palest cell keeps a boundary on the
# white slide.
_CELL_BORDER = (0xE0, 0xE0, 0xE0)


def _shade(frac):
    """Interpolate the faint-teal floor -> ACCENT by frac in [0,1]; returns an RGBColor."""
    f = max(0.0, min(1.0, float(frac)))
    base, acc = _RAMP_MIN, Palette.ACCENT
    r = int(round(base[0] + (acc[0] - base[0]) * f))
    g = int(round(base[1] + (acc[1] - base[1]) * f))
    b = int(round(base[2] + (acc[2] - base[2]) * f))
    from pptx.dml.color import RGBColor
    return RGBColor(r, g, b)


def add_heatmap(slide, left, top, width, height, row_labels, col_labels, values,
                fmt="{:,.0f}", label_w=None, header_h=None, gap=Pt(2)):
    """Draw a value-shaded matrix inside the (left, top, width, height) box.

    row_labels: list[str]            (one per row, shown down the left edge)
    col_labels: list[str]            (one per column, shown across the top)
    values:     list[list[float]]    (values[r][c]; rows × cols)
    fmt:        per-cell number format string
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    nr, nc = len(row_labels), len(col_labels)
    label_w = int(label_w) if label_w else int(Inches(1.55))
    header_h = int(header_h) if header_h else int(Inches(0.42))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nc)
    row_h = grid_h // max(1, nr)

    # GLOBAL fill ramp: a single min→max over the whole matrix so the shading is
    # strictly monotonic with value (a larger value never renders lighter). Stretching
    # across the actual [vmin, vmax] range — rather than 0→vmax — spreads the mid-band
    # values far enough apart that adjacent cells stay visually ordered.
    flat = [v for row in values for v in row]
    vmin = min(flat, default=0.0)
    vmax = max(flat, default=0.0)
    vspan = (vmax - vmin) or 1.0

    # column headers (across the top)
    for j, cl in enumerate(col_labels):
        cx = grid_x + j * col_w
        add_text(slide, cx, top, col_w, header_h, cl, size=11, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)

    for i, rl in enumerate(row_labels):
        ry = grid_y + i * row_h
        # row header (down the left edge)
        add_text(slide, left, ry, label_w - int(Inches(0.12)), row_h, rl,
                 size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        row_vals = values[i] if i < len(values) else []
        for j in range(nc):
            val = row_vals[j] if j < len(row_vals) else 0.0
            frac = (val - vmin) / vspan
            cx = grid_x + j * col_w
            from pptx.dml.color import RGBColor
            add_rect(slide, cx + gap, ry + gap, col_w - gap, row_h - gap,
                     fill=_shade(frac), line=RGBColor(*_CELL_BORDER), line_w=Pt(1))
            # dark text on light cells, white text on saturated cells
            txt_color = Palette.WHITE if frac >= 0.55 else Palette.GREY_900
            add_text(slide, cx, ry, col_w, row_h, fmt.format(val),
                     size=11.5, bold=True, color=txt_color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "수도권의 프리미엄 라인이 매출 히트맵의 핵심 거점이다",
                     kicker="지역 x 제품 매출", source="출처: 예시 데이터 (단위: 억원)")
    rows = ["수도권", "영남", "호남", "충청"]
    cols = ["프리미엄", "스탠다드", "이코노미", "신제품"]
    values = [
        [182, 120, 64, 95],
        [88, 102, 57, 41],
        [54, 73, 48, 30],
        [47, 61, 39, 22],
    ]
    add_heatmap(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
                rows, cols, values)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "수도권 프리미엄이 단일 셀 최대 매출이다. 마케팅 예산을 이 거점에 집중하라.")
