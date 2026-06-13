"""Doughnut chart — part-to-whole composition for a single entity (styled native chart).

One series, <=6 segments. The largest (or first) slice is highlighted with ACCENT;
the rest are muted navy/greys for data-ink discipline. A center hole carries the
headline number so the eye lands on the total, not the chart.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_action_title,
                    add_callout, MARGIN, lum)


def add_doughnut(slide, left, top, width, height, segments, colors=None,
                 hole=58, highlight=0, center_value=None, center_label=None,
                 number_fmt="{:,.0f}"):
    """segments: list[(label, value)], <=6. Single-entity composition.
       highlight: index of the slice to emphasize with ACCENT (others muted).
       center_value/center_label: text shown in the doughnut hole (total by default).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    labels = [s[0] for s in segments]
    values = [float(s[1]) for s in segments]
    total = sum(values) or 1.0

    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("composition", values)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, left, top, width, height, cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT
    # the eyebrow already labels the slide — drop the raw series-name chart title
    chart.has_title = False

    # legend along the bottom — one entity, so the breakdown lives in the legend
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(10)
    chart.legend.font.color.rgb = Palette.GREY_600

    plot = chart.plots[0]
    series = chart.series[0]

    # one accent slice, the rest muted: ACCENT -> NAVY -> greys
    muted = [Palette.NAVY, Palette.GREY_400, Palette.GREY_600,
             Palette.GREY_200, Palette.GREY_100]
    # dark fills need white data labels for contrast — decide by LUMINANCE so it stays
    # correct for any firm theme (a dark navy highlight slice, etc.), not a hard-coded set.
    dark_slice = [False] * len(values)
    mi = 0
    for i, point in enumerate(series.points):
        if i == highlight:
            fill = colors[0] if colors else Palette.ACCENT
        else:
            fill = muted[mi % len(muted)]
            mi += 1
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = fill
        point.format.line.color.rgb = Palette.WHITE
        point.format.line.width = Pt(1.5)
        dark_slice[i] = lum(fill) < 0.52

    # percentage data labels on the ring
    plot.has_data_labels = True
    dls = plot.data_labels
    dls.show_percentage = True
    dls.show_value = False
    dls.show_category_name = False
    dls.show_series_name = False
    dls.number_format = "0%"
    dls.number_format_is_linked = False
    # NOTE: doughnut charts do NOT support an explicit data-label position
    # (c:dLblPos is invalid for doughnut and makes PowerPoint refuse the file).
    dls.font.size = Pt(10.5)
    dls.font.bold = True
    dls.font.name = FONT
    dls.font.color.rgb = Palette.GREY_900

    # per-slice label contrast: white on teal/navy/dark-grey, dark only on light greys
    for i, point in enumerate(series.points):
        dl = point.data_label
        dl.font.size = Pt(10.5)
        dl.font.bold = True
        dl.font.name = FONT
        dl.font.color.rgb = Palette.WHITE if dark_slice[i] else Palette.GREY_900

    # center hole size (bigger hole = thinner, cleaner ring)
    dough = chart._chartSpace.xpath(".//c:doughnutChart")[0]
    hs = dough.find(qn("c:holeSize"))
    if hs is None:
        hs = dough.makeelement(qn("c:holeSize"), {})
        dough.append(hs)
    hs.set("val", str(int(hole)))

    # headline number floated in the hole — the real takeaway, not chartjunk
    cv = center_value if center_value is not None else number_fmt.format(total)
    cl = center_label if center_label is not None else "합계"
    # hole spans ~`hole`% of the plot; the plot occupies the upper area above the legend
    plot_h = int(height * 0.80)
    # nudge the box left so the headline number clears the inner ring on the right
    cx = left + int(width * 0.5) - int(Inches(1.08))
    cy = top + plot_h // 2 - int(Inches(0.42))
    add_text(slide, cx, cy, int(Inches(2.0)), Inches(0.5), cv,
             size=20, bold=True, color=Palette.INK,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, cx, cy + int(Inches(0.42)), int(Inches(2.0)), Inches(0.28), cl,
             size=10.5, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return chart


def demo(slide):
    add_action_title(slide, "매출의 절반이 모바일 채널에서 발생하고 있다",
                     kicker="채널별 매출 비중", source="출처: 예시 데이터")
    add_doughnut(slide, MARGIN, Inches(2.0), Inches(7.4), Inches(4.6),
                 [("모바일", 48), ("오프라인 매장", 27),
                  ("웹", 17), ("제휴·기타", 8)],
                 center_value="1,240억", center_label="총매출")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "모바일(48%)이 단일 최대 채널이다. 자원을 모바일 전환에 우선 배분하라.")
