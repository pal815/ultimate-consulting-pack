"""Strategy canvas (Blue Ocean) — a value curve plotting how strongly each player invests
in the competing factors of an industry (styled native line chart).

Competing factors run along the X axis; the Y axis is a qualitative offering level
(낮음 → 높음). Two value curves are drawn: 자사 (the message curve — thick, ACCENT teal,
markers) and 업계 평균 (muted grey). The numeric Y scale is meaningless on a strategy
canvas (it is a relative judgement, not a measured quantity), so the value tick numbers are
hidden and replaced by 낮음/높음 anchor labels — the canonical Blue Ocean depiction.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION,
                             XL_MARKER_STYLE, XL_TICK_MARK)
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, FONT, add_text, add_action_title, add_callout,
                    MARGIN)


def add_strategy_canvas(slide, left, top, width, height, factors, curves,
                        colors=None, level_max=5,
                        low_label="낮음", high_label="높음"):
    """factors: list[str] (competing factors on the X axis);
    curves: list[(name, [levels])] where each level is 0..level_max.

    The FIRST curve is the message curve — thick, ACCENT teal, with markers; later curves
    recede (navy/greys, thin, no markers). The value axis is pinned to 0..level_max and its
    numbers are hidden (offering level is qualitative), with 낮음/높음 anchors at the ends.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or [Palette.ACCENT, Palette.GREY_400, Palette.NAVY,
                        Palette.GREY_600]

    # ── reserve a thin gutter on the left for the 낮음/높음 axis anchors ──────────
    anchor_w = int(Inches(0.42))
    chart_left = left + anchor_w
    chart_w = width - anchor_w

    cd = CategoryChartData()
    cd.categories = factors
    for name, levels in curves:
        cd.add_series(name, levels)

    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,
                                chart_left, top, chart_w, height, cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT

    # Legend at the bottom names the two curves; drop it for a single curve.
    chart.has_legend = len(curves) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(11)
        chart.legend.font.name = FONT
        chart.legend.font.color.rgb = Palette.GREY_900

    # Value axis: qualitative 0..level_max. Hide the numbers (Excel ';;;' shows nothing),
    # drop the gridlines and the spine — the 낮음/높음 anchors carry the meaning.
    va = chart.value_axis
    va.minimum_scale = 0
    va.maximum_scale = level_max
    va.major_unit = 1
    va.has_major_gridlines = False
    va.has_minor_gridlines = False
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.minor_tick_mark = XL_TICK_MARK.NONE
    va.format.line.fill.background()
    va.tick_labels.number_format = ';;;'          # valid Excel code → blank labels
    va.tick_labels.number_format_is_linked = False

    # Category axis: a thin baseline with the competing-factor labels, no tick marks.
    ca = chart.category_axis
    ca.has_major_gridlines = False
    ca.format.line.color.rgb = Palette.GREY_400
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.minor_tick_mark = XL_TICK_MARK.NONE
    ca.tick_labels.font.size = Pt(10)
    ca.tick_labels.font.color.rgb = Palette.GREY_900

    # Style each curve: curve[0] is the loud one (자사), the rest recede.
    for i, s in enumerate(chart.series):
        color = colors[i % len(colors)]
        s.smooth = False
        s.format.line.color.rgb = color
        s.format.line.width = Pt(3.0) if i == 0 else Pt(1.75)
        if i == 0:
            s.marker.style = XL_MARKER_STYLE.CIRCLE
            s.marker.size = 8
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.rgb = color
            s.marker.format.line.color.rgb = Palette.WHITE
            s.marker.format.line.width = Pt(1.25)
        else:
            s.marker.style = XL_MARKER_STYLE.NONE

    # ── 낮음/높음 anchors + axis title in the reserved left gutter ────────────────
    # Mirrors the qualitative scale of a Blue Ocean canvas without showing bare numbers.
    add_text(slide, left, top, anchor_w - int(Inches(0.06)), int(Inches(0.28)),
             high_label, size=9, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    # leave room above the legend/category labels for the 낮음 anchor
    add_text(slide, left, top + height - int(Inches(0.78)),
             anchor_w - int(Inches(0.06)), int(Inches(0.28)),
             low_label, size=9, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)

    return chart


def demo(slide):
    add_action_title(slide, "핵심 군더더기를 덜고 경험·간편함을 키워 경쟁 무대를 새로 그린다",
                     kicker="Blue Ocean 전략 캔버스",
                     source="출처: 예시 데이터 (제공 수준: 상대 평가)")
    factors = ["가격", "매장 규모", "제품 다양성", "셀프 주문",
               "매장 경험", "정기 구독"]
    # 자사 (ACCENT) intentionally diverges from 업계 평균: it CUTS 매장 규모·제품 다양성,
    # and RAISES/CREATES 셀프 주문·매장 경험·정기 구독 → the value-innovation 'so what'.
    jasa  = [4.3, 1.6, 1.9, 4.7, 4.5, 4.8]
    avg   = [2.8, 4.1, 4.4, 1.5, 2.2, 1.1]
    add_strategy_canvas(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        factors,
                        [("자사", jasa), ("업계 평균", avg)])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.2),
                "군더더기(매장 규모·제품 다양성)는 과감히 덜어내고 셀프 주문·매장 경험·"
                "정기 구독을 키워, 가격을 낮추면서도 차별화한 가치 곡선을 만든다.")
