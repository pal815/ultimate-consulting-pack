"""Line chart — trend of one or more series over an ordered axis (styled native chart).

The first series is the message line: thick and ACCENT-colored with markers; the rest are
muted (navy/greys), thin, and marker-light so the eye lands on the highlighted trend.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION,
                             XL_MARKER_STYLE, XL_TICK_MARK)
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_line_chart(slide, left, top, width, height, categories, series,
                   colors=None, markers=True, value_fmt=None):
    """categories: list[str]; series: list[(name, [values])].

    The first series is highlighted (thick + ACCENT); later series are muted.
    markers: draw point markers on the highlight series; value_fmt: e.g. '#,##0'.
    """
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)

    ctype = XL_CHART_TYPE.LINE_MARKERS if markers else XL_CHART_TYPE.LINE
    gf = slide.shapes.add_chart(ctype, int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT

    # Legend: bottom for multi-series, off for a single line.
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    # Value axis: drop the chartjunk box AND the gridlines for a clean plot.
    va = chart.value_axis
    va.has_major_gridlines = False
    va.format.line.color.rgb = Palette.GREY_200
    va.tick_labels.font.size = Pt(10)
    va.tick_labels.font.color.rgb = Palette.GREY_600
    if value_fmt:
        va.tick_labels.number_format = value_fmt
        va.tick_labels.number_format_is_linked = False

    # Category axis: a thin baseline, muted labels, no tick marks.
    ca = chart.category_axis
    ca.has_major_gridlines = False
    ca.format.line.color.rgb = Palette.GREY_400
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.minor_tick_mark = XL_TICK_MARK.NONE
    ca.tick_labels.font.size = Pt(10)
    ca.tick_labels.font.color.rgb = Palette.GREY_600

    # Style each line: series[0] is the loud one, the rest recede.
    for i, s in enumerate(chart.series):
        color = colors[i % len(colors)]
        s.smooth = False
        s.format.line.color.rgb = color
        s.format.line.width = Pt(2.75) if i == 0 else Pt(1.5)
        if markers and i == 0:
            s.marker.style = XL_MARKER_STYLE.CIRCLE
            s.marker.size = 7
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.rgb = color
            s.marker.format.line.color.rgb = Palette.WHITE
            s.marker.format.line.width = Pt(1.25)
        else:
            s.marker.style = XL_MARKER_STYLE.NONE

    return chart


def demo(slide):
    add_action_title(slide, "온라인 매출은 3년 연속 우상향하며 오프라인을 추월했다",
                     kicker="월별 매출 추세", source="출처: 예시 데이터 (단위: 억 원)")
    months = ["1월", "2월", "3월", "4월", "5월", "6월",
              "7월", "8월", "9월", "10월", "11월", "12월"]
    # online stays below offline through 10월, then overtakes in 11월 (matches the SO WHAT)
    online = [34, 38, 42, 45, 48, 52, 55, 58, 61, 63, 71, 81]
    offline = [62, 60, 63, 61, 64, 62, 65, 63, 66, 64, 67, 69]
    add_line_chart(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                   months,
                   [("온라인", online), ("오프라인", offline)])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "온라인은 CAGR 26%로 성장해 11월에 오프라인을 추월했다. "
                "성장 자원을 온라인 채널에 집중하라.")
