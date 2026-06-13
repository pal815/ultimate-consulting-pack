"""Horizontal bar (ranking) — items sorted descending so length encodes rank.

A single-series clustered BAR chart read as a league table: the longest bar (rank #1)
sits at the top in Palette.ACCENT, the rest are muted to navy/grey (data-ink discipline).
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_bar_chart(slide, left, top, width, height, items, highlight=0,
                  value_fmt="{:,.0f}", number_format='#,##0'):
    """items: list[(label, value)]. Sorted descending = ranking (#1 on top).

    `highlight` is the rank index (0 = top bar) painted in Palette.ACCENT; the rest
    are muted. Returns the styled chart.
    """
    # Rank descending. Office plots the first category at the BOTTOM, so reverse the
    # sorted list -> the largest value (rank #1) renders at the TOP of the plot.
    ranked = sorted(items, key=lambda kv: kv[1], reverse=True)
    plotted = list(reversed(ranked))
    top_pos = len(plotted) - 1 - highlight  # data-point index of the highlighted bar

    cd = CategoryChartData()
    cd.categories = [lbl for lbl, _ in plotted]
    cd.add_series("값", [v for _, v in plotted], number_format=number_format)

    gf = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT
    chart.has_legend = False
    chart.has_title = False  # drop auto "값" series-name title; units live in labels

    # Value (horizontal) axis: clean — no gridlines, no ticks, hidden axis line.
    val_ax = chart.value_axis
    val_ax.has_major_gridlines = False
    val_ax.has_minor_gridlines = False
    val_ax.visible = False

    # Category (vertical) axis: keep labels, drop ticks for a clean league table.
    cat_ax = chart.category_axis
    cat_ax.has_major_gridlines = False
    cat_ax.major_tick_mark = XL_TICK_MARK.NONE
    cat_ax.minor_tick_mark = XL_TICK_MARK.NONE
    cat_ax.tick_labels.font.size = Pt(11)
    cat_ax.tick_labels.font.name = FONT
    cat_ax.format.line.color.rgb = Palette.GREY_400
    cat_ax.format.line.width = Pt(0.75)

    plot = chart.plots[0]
    plot.gap_width = 60
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.number_format = number_format
    dl.number_format_is_linked = False
    dl.font.size = Pt(11)
    dl.font.bold = True
    dl.font.name = FONT
    dl.position = XL_LABEL_POSITION.OUTSIDE_END

    # Single series: color each bar individually. Highlight = ACCENT, rest muted navy/grey.
    s = chart.series[0]
    s.format.fill.solid()
    s.format.fill.fore_color.rgb = Palette.NAVY  # series default
    for i, pt in enumerate(s.points):
        pt.format.fill.solid()
        if i == top_pos:
            pt.format.fill.fore_color.rgb = Palette.ACCENT
        else:
            pt.format.fill.fore_color.rgb = Palette.GREY_400
    # Make the highlighted bar's label pop in accent; mute the rest.
    for i, pt in enumerate(s.points):
        pt.data_label.font.size = Pt(11)
        pt.data_label.font.bold = True
        pt.data_label.font.name = FONT
        pt.data_label.font.color.rgb = (
            Palette.ACCENT if i == top_pos else Palette.GREY_600)

    return chart


def demo(slide):
    add_action_title(slide, "물류비가 전체 비용의 1위로, 절감 여력이 가장 크다",
                     kicker="부문별 비용 순위", source="출처: 예시 데이터")
    add_bar_chart(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.6),
                  [("물류", 312), ("인건비", 268), ("원자재", 241),
                   ("마케팅", 175), ("IT/시스템", 132), ("기타 관리", 88)])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.2),
                "물류비는 2위 인건비보다 16% 크다. 단가 재협상과 적재 효율화에 "
                "우선순위를 두면 효과가 가장 빠르게 나타난다.")
