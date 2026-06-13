"""Column + target line — monthly actuals (native column chart) with a horizontal
TARGET line overlaid as a shape across the plot.

python-pptx has no combo/secondary-axis chart type, so the base is a styled NATIVE
single-series column chart with a fixed value-axis range; the target line and its label
are then drawn as autoshapes positioned over the (approximated) plot rectangle. Bars at or
above target are highlighted with ACCENT, bars below are muted to grey.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    MARGIN, FONT)


def add_combo_target(slide, left, top, width, height, categories, values, target,
                     series_name="실적", target_label="목표", value_fmt='#,##0"억"'):
    """categories: list[str]; values: list[float] (one bar each); target: float line.

    Bars >= target are colored ACCENT (highlight), the rest GREY_400. A dashed target
    line spans the plot with an end label. value-axis is pinned to a fixed range so the
    overlaid line lands on the correct value.

    value_fmt is an Excel number-format code (e.g. '#,##0"억"', '#,##0', '0%'), applied
    to the bar data labels. It is NOT a Python format string. The target chip reuses the
    same Excel code so its number matches the bars exactly.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)

    # ── fixed value-axis range → lets us place the target line deterministically ──
    vmax_data = max(max(values), target)
    axis_max = _nice_ceiling(vmax_data * 1.10)   # headroom above tallest bar / target
    axis_min = 0.0

    # ── base native column chart (single series) ──────────────────────────────
    cd = CategoryChartData()
    cd.categories = categories
    cd.add_series(series_name, values)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                left, top, width, height, cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT
    chart.has_legend = False
    chart.has_title = False

    plot = chart.plots[0]
    plot.gap_width = 80
    # All value labels are drawn manually below (native column data-labels render
    # unreliably here and can vanish) — this guarantees EVERY bar, incl. the highlight,
    # carries its value, with the highlight bars' labels in ACCENT.
    plot.has_data_labels = False

    # one highlight color per point: ACCENT if it clears the target, else muted grey
    s = chart.series[0]
    s.format.fill.solid()
    s.format.fill.fore_color.rgb = Palette.GREY_400
    for i, pt in enumerate(s.points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = (Palette.ACCENT if values[i] >= target
                                         else Palette.GREY_400)

    vax = chart.value_axis
    vax.minimum_scale = axis_min
    vax.maximum_scale = axis_max
    vax.has_major_gridlines = False
    vax.has_minor_gridlines = False
    vax.format.line.fill.background()
    vax.tick_labels.font.size = Pt(10)
    vax.tick_labels.font.name = FONT
    vax.tick_labels.font.color.rgb = Palette.GREY_600

    cax = chart.category_axis
    cax.has_major_gridlines = False
    cax.format.line.color.rgb = Palette.GREY_400
    cax.format.line.width = Pt(1)
    cax.tick_labels.font.size = Pt(10.5)
    cax.tick_labels.font.name = FONT
    cax.tick_labels.font.color.rgb = Palette.GREY_900

    # ── overlay: horizontal TARGET line across the plot rectangle ─────────────
    # Approximate the plot area inside the chart graphic frame. python-pptx exposes
    # no plot geometry, so use measured insets typical for this styling (no gridlines,
    # bottom-only category axis, left value tick labels).
    pl_left = left + int(width * 0.085)        # room for value tick labels
    pl_right = left + width - int(width * 0.015)
    pl_top = top + int(height * 0.045)         # small top headroom
    pl_bottom = top + height - int(height * 0.115)  # room for category labels
    pl_w = pl_right - pl_left
    pl_h = pl_bottom - pl_top

    frac = (target - axis_min) / (axis_max - axis_min) if axis_max > axis_min else 0
    y = pl_bottom - int(pl_h * frac)

    # dashed target line drawn as a connector (valid OOXML; no fill conflict)
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, pl_left, y, pl_right, y)
    conn.shadow.inherit = False
    conn.line.color.rgb = Palette.NAVY
    conn.line.width = Pt(1.6)
    _dash_connector(conn)

    # ── value labels: one WHITE chip just above EVERY bar top (highlight in ACCENT) ──
    # Drawn manually (native labels off) so all bars are labelled deterministically. For a
    # bar whose top sits right at the target line, the chip floats just ABOVE the line so
    # the dashed line never strikes through the digits.
    n = len(values)
    lab_h = int(Inches(0.22))                 # one value-label line (font 10.5pt + gap)
    chip_gap = int(Pt(2.5))                   # clearance above bar top / line
    chip_h = lab_h
    for i in range(n):
        bar_frac = ((values[i] - axis_min) / (axis_max - axis_min)
                    if axis_max > axis_min else 0)
        bar_top_y = pl_bottom - int(pl_h * bar_frac)
        txt = _excel_fmt_to_text(values[i], value_fmt)
        chip_w = int(Inches(0.10) + Inches(0.082) * len(txt))
        cx = pl_left + int((i + 0.5) * pl_w / n)
        chip_x = max(pl_left, min(cx - chip_w // 2, pl_right - chip_w))
        chip_y = bar_top_y - chip_gap - chip_h          # default: hug the bar top
        if bar_top_y - lab_h <= y <= bar_top_y + chip_gap:   # would clash with the line
            chip_y = y - chip_gap - chip_h               # → float above the line instead
        is_hi = values[i] >= target
        add_rect(slide, chip_x, chip_y, chip_w, chip_h, fill=Palette.WHITE)
        add_text(slide, chip_x, chip_y, chip_w, chip_h, txt, size=10.5, bold=True,
                 color=Palette.ACCENT if is_hi else Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # Target chip: anchored at the LEFT end of the plot and floated just ABOVE the
    # target line, so it never collides with the tall right-most bar or its value
    # label. value_fmt is an Excel code, so render the chip number with a matching
    # Python formatter (not value_fmt.format(...), which would choke on the Excel code).
    lbl = f"{target_label} {_excel_fmt_to_text(target, value_fmt)}"
    chip_w = int(Inches(0.12) + Inches(0.085) * len(lbl))
    chip_h = int(Inches(0.26))
    chip_x = pl_left
    chip_y = y - chip_h - int(Pt(3))
    add_rect(slide, chip_x, chip_y, chip_w, chip_h, fill=Palette.NAVY)
    add_text(slide, chip_x, chip_y, chip_w, chip_h, lbl, size=10, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return chart


def _excel_fmt_to_text(value, excel_fmt):
    """Render `value` for the chip the way the chart will render its data labels, given
    an Excel number-format code (e.g. '#,##0"억"', '#,##0', '0%'). This is a light shim
    covering the formats this component uses — NOT a full Excel format engine.

    - quoted literals ("억", "원", ...) are pulled out and appended verbatim
    - '%' scales by 100 and appends '%'
    - the numeric part is shown with a thousands separator and no decimals
    """
    import re
    fmt = excel_fmt or ""
    suffix = "".join(re.findall(r'"([^"]*)"', fmt))   # literal text inside quotes
    is_pct = "%" in fmt
    n = value * 100 if is_pct else value
    body = f"{n:,.0f}"
    if is_pct:
        return f"{body}%{suffix}"
    return f"{body}{suffix}"


def _hide_point_label(point):
    """Delete a single data point's native label via OOXML `<c:dLbl><c:idx/><c:delete/>`.
    Used when we redraw that label ourselves on a white chip. We rebuild the dLbl to the
    `delete` form (idx + delete only) so it stays schema-valid; failures are non-fatal."""
    try:
        from pptx.oxml.ns import qn
        dl = point.data_label
        dLbl = dl._get_or_add_dLbl()
        idx_el = dLbl.find(qn("c:idx"))
        idx_val = idx_el.get("val") if idx_el is not None else "0"
        for child in list(dLbl):
            dLbl.remove(child)
        dLbl.append(dLbl.makeelement(qn("c:idx"), {"val": idx_val}))
        dLbl.append(dLbl.makeelement(qn("c:delete"), {"val": "1"}))
    except Exception:
        pass


def _nice_ceiling(x):
    """Round x up to a clean axis maximum (1/2/2.5/5 × 10^k)."""
    if x <= 0:
        return 1.0
    import math
    mag = 10 ** math.floor(math.log10(x))
    for m in (1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 7, 8, 10):
        if x <= m * mag:
            return m * mag
    return 10 * mag


def _dash_connector(conn):
    """Make a connector's (already solid-filled) line dashed. prstDash must follow the
    fill element in CT_LineProperties, so we append after line.color.rgb has created it."""
    try:
        from pptx.oxml.ns import qn
        ln = conn.line._get_or_add_ln()
        if ln.find(qn("a:prstDash")) is None:
            ln.append(ln.makeelement(qn("a:prstDash"), {"val": "dash"}))
    except Exception:
        pass


def demo(slide):
    add_action_title(slide, "상반기 내내 월 매출이 목표선을 밑돌다 6월에야 처음 돌파했다",
                     kicker="월별 실적 vs 목표", source="출처: 예시 데이터")
    add_combo_target(slide, MARGIN, Inches(2.0), Inches(8.3), Inches(4.3),
                     ["1월", "2월", "3월", "4월", "5월", "6월"],
                     [38, 41, 44, 47, 49, 56],
                     target=50, series_name="월 매출", target_label="목표",
                     value_fmt='#,##0"억"')
    add_callout(slide, Inches(9.3), Inches(2.0), Inches(3.45), Inches(3.0),
                "5개월 연속 미달 후 6월에 목표(50억)를 처음 상회했다. "
                "하반기 모멘텀 유지가 관건이다.")
