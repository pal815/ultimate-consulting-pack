"""100% stacked bar — composition (share) comparison across categories (styled native chart).

Each bar is normalized to 100%, so segment LENGTH reads as that segment's share of the
category. Use to compare how a mix shifts across groups; the first series is the highlight.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN, lum


def add_stacked_bar_100(slide, left, top, width, height, categories, series,
                        colors=None, show_labels=True):
    """categories: list[str]; series: list[(name, [values])].

    Segment LENGTH is normalized to 100% per category regardless of scale. The
    in-bar data labels, however, render each series' RAW stored value through a
    percent ('0%') format — so pass fractions that sum to 1.0 per category
    (e.g. 0.68 -> "68%"), NOT integer percents (68 would read "6800%").
    series[0] is the highlight (ACCENT)."""
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11); chart.font.name = FONT

    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

    # Category axis: clean, no gridlines; value axis carries the 0–100% scale, muted.
    cat_axis = chart.category_axis
    cat_axis.has_major_gridlines = False
    cat_axis.format.line.color.rgb = Palette.GREY_400
    tl = cat_axis.tick_labels.font
    tl.size = Pt(11); tl.name = FONT; tl.color.rgb = Palette.GREY_900

    val_axis = chart.value_axis
    val_axis.has_major_gridlines = False
    val_axis.minimum_scale = 0.0
    val_axis.maximum_scale = 1.0
    val_axis.tick_labels.number_format = "0%"
    val_axis.tick_labels.number_format_is_linked = False
    vl = val_axis.tick_labels.font
    vl.size = Pt(10); vl.name = FONT; vl.color.rgb = Palette.GREY_400

    # Color each series; data-ink: highlight = ACCENT (SERIES[0]), rest muted.
    for i, s in enumerate(chart.series):
        c = colors[i % len(colors)]
        s.format.fill.solid(); s.format.fill.fore_color.rgb = c
        s.format.line.color.rgb = Palette.WHITE
        s.format.line.width = Pt(1)
        if show_labels:
            dl = s.data_labels
            dl.show_value = True
            dl.number_format = "0%"
            dl.number_format_is_linked = False
            dl.position = XL_LABEL_POSITION.CENTER
            dl.font.size = Pt(10); dl.font.bold = True; dl.font.name = FONT
            # white text on dark segments, dark on light — by LUMINANCE (theme-safe)
            dl.font.color.rgb = Palette.WHITE if lum(c) < 0.52 else Palette.GREY_900

    chart.plots[0].gap_width = 80
    return chart


def demo(slide):
    add_action_title(slide, "온라인 채널 비중이 신규 세그먼트일수록 절반을 넘어선다",
                     kicker="세그먼트별 채널 구성비", source="출처: 예시 데이터")
    add_stacked_bar_100(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
                        ["대형 고객", "중견 고객", "소상공인", "신규 가입"],
                        [("온라인", [0.28, 0.41, 0.55, 0.68]),
                         ("대면 영업", [0.52, 0.39, 0.30, 0.22]),
                         ("파트너", [0.20, 0.20, 0.15, 0.10])])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "신규 가입의 온라인 비중은 68%로, 대형 고객(28%)의 두 배를 넘는다. "
                "디지털 우선 온보딩에 자원을 집중하라.")
