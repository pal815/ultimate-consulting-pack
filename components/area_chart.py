"""Stacked area chart — cumulative magnitude / composition over time (styled native chart)."""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, FONT, add_action_title, add_callout, MARGIN


def add_area_chart(slide, left, top, width, height, categories, series, colors=None,
                   y_title=None):
    """categories: list[str]; series: list[(name, [values])]. Stacked area (AREA_STACKED).

    y_title: optional unit label for the value axis (e.g. "누적 사용자(명)") so the
    magnitude of the bare 0–800 scale is unambiguous."""
    colors = colors or SERIES
    cd = CategoryChartData()
    cd.categories = categories
    for name, vals in series:
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.AREA_STACKED,
                                int(left), int(top), int(width), int(height), cd)
    chart = gf.chart
    chart.font.size = Pt(11); chart.font.name = FONT
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    val_axis = chart.value_axis
    val_axis.has_major_gridlines = False
    val_axis.format.line.fill.background()
    val_axis.major_tick_mark = XL_TICK_MARK.NONE
    if y_title:
        val_axis.has_title = True
        tf = val_axis.axis_title.text_frame
        tf.text = y_title
        f = tf.paragraphs[0].runs[0].font
        f.size = Pt(10); f.bold = False; f.name = FONT
        f.color.rgb = Palette.GREY_600
    cat_axis = chart.category_axis
    cat_axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
    cat_axis.format.line.color.rgb = Palette.GREY_400
    for i, s in enumerate(chart.series):
        s.format.fill.solid(); s.format.fill.fore_color.rgb = colors[i % len(colors)]
        s.format.line.color.rgb = Palette.WHITE
        s.format.line.width = Pt(1.0)
    return chart


def demo(slide):
    add_action_title(slide, "누적 사용자는 신규·복귀·추천 세 축의 동반 성장으로 우상향한다",
                     kicker="누적 사용자 추이", source="출처: 예시 데이터")
    # 추천 유입 is the message series → teal ACCENT; the other two muted (navy + grey).
    # Its band widens fastest (accelerating month-over-month) to match the 시사점 claim.
    add_area_chart(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
                   ["1월", "2월", "3월", "4월", "5월", "6월"],
                   [("신규 가입", [120, 150, 180, 205, 235, 260]),
                    ("복귀 사용자", [50, 62, 75, 88, 100, 112]),
                    ("추천 유입", [20, 55, 95, 150, 215, 300])],
                   colors=[Palette.NAVY, Palette.GREY_400, Palette.ACCENT],
                   y_title="누적 사용자(명)")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "추천 유입이 가장 빠르게 늘며 누적 성장의 새 동력으로 자리잡았다.")
