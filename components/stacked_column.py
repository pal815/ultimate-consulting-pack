"""Stacked column chart — part-to-whole over categories (styled native chart).

Each category's column is split into stacked segments so the reader sees both the
category total (column height) and the mix within it. Highlight the message series with
ACCENT and mute the rest with navy/greys for data-ink discipline.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_stacked_column(slide, left, top, width, height, categories, series, colors=None):
    """categories: list[str]; series: list[(name, [values])] — stacked top of base."""
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11); chart.font.name = FONT
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    va = chart.value_axis
    va.has_major_gridlines = False
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.minimum_scale = 0
    va.maximum_scale = 120
    va.major_unit = 20
    ca = chart.category_axis
    ca.major_tick_mark = XL_TICK_MARK.NONE
    for i, s in enumerate(chart.series):
        s.format.fill.solid(); s.format.fill.fore_color.rgb = colors[i % len(colors)]
    chart.plots[0].gap_width = 80
    return chart


def demo(slide):
    add_action_title(slide, "온라인 채널이 전체 매출의 절반 이상으로 성장의 축이 되었다",
                     kicker="연도별 채널 구성", source="출처: 예시 데이터")
    add_stacked_column(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
                       ["2021", "2022", "2023", "2024", "2025"],
                       [("온라인", [22, 31, 40, 49, 58]),
                        ("오프라인", [55, 52, 49, 46, 42]),
                        ("제휴", [13, 15, 16, 18, 20])])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "온라인 비중이 24%p 확대되며 오프라인을 대체했다. 채널 투자를 온라인에 집중하라.")
