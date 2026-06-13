"""Scatter plot — correlation of two metrics across observations (styled native chart).

Each point is one observation positioned by its (x, y) metric pair; the cloud's shape
reveals the relationship (here, price vs. satisfaction). One series is highlighted in
ACCENT; extra series are muted so the message reads at presentation size.
"""
from pptx.chart.data import XyChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_scatter(slide, left, top, width, height, series, colors=None,
                x_title=None, y_title=None, marker_size=9):
    """series: list of (name, [(x, y), ...]). First series is the highlight (ACCENT)."""
    colors = colors or SERIES
    cd = XyChartData()
    for name, points in series:
        s = cd.add_series(name)
        for x, y in points:
            s.add_data_point(x, y)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11); chart.font.name = FONT
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    for i, s in enumerate(chart.series):
        color = colors[i % len(colors)]
        # markers as filled dots; no connecting line (data-ink discipline)
        s.marker.style = XL_MARKER_STYLE.CIRCLE
        s.marker.size = marker_size
        s.marker.format.fill.solid()
        s.marker.format.fill.fore_color.rgb = color
        s.marker.format.line.color.rgb = Palette.WHITE
        s.marker.format.line.width = Pt(0.75)
        s.format.line.fill.background()

    # clean both axes: thin grey lines, no gridlines, ticks outside
    for axis, title in ((chart.value_axis, y_title), (chart.category_axis, x_title)):
        axis.has_major_gridlines = False
        axis.has_minor_gridlines = False
        axis.format.line.color.rgb = Palette.GREY_400
        axis.format.line.width = Pt(0.75)
        axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
        axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.tick_labels.font.size = Pt(10)
        axis.tick_labels.font.name = FONT
        axis.tick_labels.font.color.rgb = Palette.GREY_600
        if title:
            axis.has_title = True
            axis.axis_title.text_frame.text = title
            tf = axis.axis_title.text_frame
            r = tf.paragraphs[0].runs[0]
            r.font.size = Pt(11); r.font.bold = True
            r.font.name = FONT; r.font.color.rgb = Palette.GREY_900

    # tighten the value-axis range so the cloud fills the plot and the
    # correlation reads strongly (otherwise auto-scale wastes the lower band)
    chart.value_axis.minimum_scale = 50
    chart.value_axis.maximum_scale = 100
    return chart


def demo(slide):
    add_action_title(slide, "가격이 높아질수록 고객 만족도가 함께 오르는 양의 상관이 뚜렷하다",
                     kicker="가격–만족도 상관", source="출처: 예시 데이터 (제품 8종)")
    add_scatter(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                [("제품", [(1.2, 62), (1.8, 65), (2.4, 71), (3.0, 74),
                           (3.6, 79), (4.2, 83), (4.8, 88), (5.4, 92)])],
                x_title="가격 (만원)", y_title="만족도 (점)")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "프리미엄 가격대일수록 만족도가 높다. 저가 라인의 만족도 개선이 우선 과제다.")
