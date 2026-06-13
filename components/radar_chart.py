"""Radar (profile) chart — multi-criterion profile comparison (styled native chart).

Plots 1-2 entities across several capability axes so their strengths and gaps read at a
glance. The highlight entity (own company) is drawn in ACCENT; the comparison entity is
muted to NAVY so the contrast carries the message. The concentric web is the value axis.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                             XL_TICK_MARK)
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_radar(slide, left, top, width, height, axes, series, colors=None,
              vmax=None, vmin=0):
    """axes: list[str] (the capability axes); series: list[(name, [values])] (1-2 entities).
    Highlight series first (drawn in ACCENT); the rest are muted (NAVY/greys)."""
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = axes
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.RADAR_MARKERS,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT

    # Legend only when comparing more than one entity.
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    # The concentric web IS the reference frame on a radar; keep it but make it faint.
    # Coarse rings (major unit 1 → 0–5 by 1) read far cleaner than the default ~0.5
    # increments, which crowd the web with ~11 rings.
    va = chart.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = Palette.GREY_200
    va.major_gridlines.format.line.width = Pt(0.75)
    if vmax is not None:
        va.maximum_scale = vmax
    va.minimum_scale = vmin
    va.major_unit = (vmax - vmin) / 5.0 if vmax is not None else 1
    try:
        va.has_minor_gridlines = False
        va.major_tick_mark = XL_TICK_MARK.NONE
        va.minor_tick_mark = XL_TICK_MARK.NONE
    except Exception:
        pass
    # Hide the radial scale labels entirely: on a radar they print over the vertical
    # spoke and the data lines, and the faint web already conveys the scale. Set the
    # tickLblPos attribute directly — the high-level setter does not persist here.
    tlp = va._element.find(qn("c:tickLblPos"))
    if tlp is None:
        tlp = va._element.makeelement(qn("c:tickLblPos"), {})
        va._element.append(tlp)
    tlp.set("val", "none")

    # Axis (category) labels around the rim.
    ca = chart.category_axis
    try:
        ca.tick_labels.font.size = Pt(10.5)
        ca.tick_labels.font.color.rgb = Palette.GREY_900
        ca.format.line.color.rgb = Palette.GREY_400
    except Exception:
        pass

    # One highlight series in ACCENT; mute the rest. Lines + clean circular markers.
    for i, s in enumerate(chart.series):
        col = colors[i % len(colors)]
        s.format.line.color.rgb = col
        s.format.line.width = Pt(2.5 if i == 0 else 1.75)
        s.marker.style = XL_MARKER_STYLE.CIRCLE
        s.marker.size = 7 if i == 0 else 6
        s.marker.format.fill.solid()
        s.marker.format.fill.fore_color.rgb = col
        s.marker.format.line.color.rgb = Palette.WHITE
        s.marker.format.line.width = Pt(1.0)
    return chart


def demo(slide):
    add_action_title(slide, "자사는 데이터·가격에서 앞서지만 브랜드·채널은 경쟁사에 뒤진다",
                     kicker="역량 프로파일", source="출처: 예시 데이터")
    add_radar(slide, MARGIN, Inches(1.95), Inches(8.0), Inches(4.7),
              ["제품력", "가격", "브랜드", "유통채널", "고객서비스", "데이터역량"],
              [("자사", [4.3, 4.5, 2.8, 2.6, 3.6, 4.6]),
               ("경쟁사 A", [3.8, 3.2, 4.4, 4.5, 3.9, 3.0])],
              vmax=5, vmin=0)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.2),
                "강점(데이터·가격)은 지키고, 브랜드·유통 격차를 메우는 투자에 우선순위를 둬야 한다.")
