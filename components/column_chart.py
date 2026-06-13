"""Clustered column chart — item comparison across categories/periods (styled native chart).

A native COLUMN_CLUSTERED chart, de-Office-d to a consulting look: one ACCENT highlight
series, the rest muted to navy/greys (data-ink discipline), no gridlines, thin axes, and
a bottom legend only when there is more than one series.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK, XL_LABEL_POSITION
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_text, add_action_title, add_callout, MARGIN


def add_column_chart(slide, left, top, width, height, categories, series,
                     colors=None, number_format=None, gap_width=80, value_labels=False):
    """categories: list[str]; series: list[(name, [values])].

    The first series is the highlight (SERIES[0] = ACCENT); the rest are muted in order.
    Pass ``value_labels=True`` to print data labels on top of the bars.
    """
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart

    # base typography
    chart.font.size = Pt(11)
    chart.font.name = FONT
    chart.font.color.rgb = Palette.GREY_600

    # legend only when it adds information
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(10)
        chart.legend.font.color.rgb = Palette.GREY_900

    # value axis: kill gridlines + tick marks, mute the line
    va = chart.value_axis
    va.has_major_gridlines = False
    va.has_minor_gridlines = False
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.minor_tick_mark = XL_TICK_MARK.NONE
    va.format.line.color.rgb = Palette.GREY_200
    va.tick_labels.font.size = Pt(10)
    va.tick_labels.font.color.rgb = Palette.GREY_900
    if number_format:
        va.tick_labels.number_format = number_format
        va.tick_labels.number_format_is_linked = False

    # category axis: keep a thin baseline, drop tick marks
    ca = chart.category_axis
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.minor_tick_mark = XL_TICK_MARK.NONE
    ca.format.line.color.rgb = Palette.GREY_400
    ca.tick_labels.font.size = Pt(10.5)
    ca.tick_labels.font.color.rgb = Palette.GREY_900

    # color each series; only the highlight gets data labels by default
    for i, s in enumerate(chart.series):
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = colors[i % len(colors)]
        s.format.line.fill.background()
        if value_labels:
            dl = s.data_labels
            dl.number_format_is_linked = number_format is None
            if number_format:
                dl.number_format = number_format
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.font.size = Pt(9.5)
            dl.font.bold = i == 0
            dl.font.color.rgb = colors[i % len(colors)] if i == 0 else Palette.GREY_600

    chart.plots[0].gap_width = gap_width
    return chart


def demo(slide):
    add_action_title(slide, "프리미엄 라인이 일반 대비 매 분기 격차를 벌리고 있다",
                     kicker="분기별 매출", source="출처: 예시 데이터")
    add_column_chart(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     ["1분기", "2분기", "3분기", "4분기"],
                     [("프리미엄", [38, 47, 59, 74]), ("일반", [55, 57, 58, 60])],
                     colors=[Palette.ACCENT, Palette.GREY_400],
                     number_format='#,##0"억"', value_labels=True)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "프리미엄은 4분기 누적 95% 성장한 반면 일반은 9% 증가에 그쳤다. "
                "성장 자본을 프리미엄에 집중하라.")
