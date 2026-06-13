"""Experience curve (경험곡선) — unit cost falls a fixed % each time cumulative volume doubles.

A single ACCENT curve plots unit cost (Y) against cumulative volume (X, log scale) so that
equal doublings are equally spaced and the constant learning rate reads as a near-straight
decline. The learning rate is annotated on the plot; greys carry the supporting axis ink.
"""
from pptx.chart.data import XyChartData
from pptx.chart.axis import ValueAxis
from pptx.enum.chart import (XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE,
                             XL_TICK_MARK)
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from .theme import (Palette, FONT, add_action_title, add_callout, add_text,
                    add_rect, MARGIN)


def _set_log_base(value_axis_xml, base):
    """Insert <c:logBase> as the first child of the axis <c:scaling> (the schema-required
    position) so the axis renders on a log scale — doublings become evenly spaced."""
    scaling = value_axis_xml.find(qn("c:scaling"))
    existing = scaling.find(qn("c:logBase"))
    if existing is not None:
        scaling.remove(existing)
    lb = scaling.makeelement(qn("c:logBase"), {"val": str(base)})
    scaling.insert(0, lb)


def add_experience_curve(slide, left, top, width, height, points,
                         learning_rate=None, x_min=None, x_max=None,
                         x_title="누적생산량 (대수, log)", y_title="단위원가 (지수)",
                         color=Palette.ACCENT):
    """points: list[(cumulative_volume, unit_cost)] — the declining cost curve.

    X is a log2 axis so each doubling of cumulative volume is equally spaced and the constant
    learning rate reads as a near-straight decline. learning_rate: optional float (e.g. 0.78);
    when given, a "학습률 ··%" annotation is drawn on the plot.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    xs = [p[0] for p in points]
    ys = [p[1] for p in points]

    cd = XyChartData()
    s = cd.add_series("단위원가")
    for x, y in points:
        s.add_data_point(x, y)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES,
                                left, top, width, height, cd)
    chart = gf.chart
    chart.font.size = Pt(11); chart.font.name = FONT
    chart.has_legend = False

    # The single curve: thick ACCENT line with white-ringed markers on each point. Straight
    # segments between doublings read near-linear on the log2 X axis (the framework signature).
    ser = chart.series[0]
    ser.format.line.color.rgb = color
    ser.format.line.width = Pt(2.75)
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 7
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = color
    ser.marker.format.line.color.rgb = Palette.WHITE
    ser.marker.format.line.width = Pt(1.25)

    cs = chart._chartSpace
    # For an XY scatter python-pptx emits two <c:valAx>: [0] = X, [1] = Y. Wrap each so we get
    # the full axis styling API; chart.value_axis already returns the Y axis (idx 1).
    x_axis = ValueAxis(cs.valAx_lst[0])
    y_axis = chart.value_axis

    # X axis: log2 so equal doublings are equally spaced (the canonical experience-curve frame).
    _set_log_base(cs.valAx_lst[0], 2)
    x_axis.minimum_scale = x_min if x_min is not None else min(xs)
    x_axis.maximum_scale = x_max if x_max is not None else max(xs)
    x_axis.has_major_gridlines = True          # faint vertical lines = the doublings grid
    x_axis.has_minor_gridlines = False
    x_axis.major_gridlines.format.line.color.rgb = Palette.GREY_100
    x_axis.major_gridlines.format.line.width = Pt(0.75)
    x_axis.format.line.color.rgb = Palette.GREY_400
    x_axis.format.line.width = Pt(0.75)
    x_axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
    x_axis.minor_tick_mark = XL_TICK_MARK.NONE
    x_axis.tick_labels.number_format = "#,##0"
    x_axis.tick_labels.number_format_is_linked = False
    x_axis.tick_labels.font.size = Pt(10)
    x_axis.tick_labels.font.name = FONT
    x_axis.tick_labels.font.color.rgb = Palette.GREY_600

    # Y axis: clean unit-cost scale, no gridlines, thin grey baseline.
    y_axis.minimum_scale = 0
    y_axis.maximum_scale = max(ys) * 1.05
    y_axis.has_major_gridlines = False
    y_axis.has_minor_gridlines = False
    y_axis.format.line.color.rgb = Palette.GREY_400
    y_axis.format.line.width = Pt(0.75)
    y_axis.major_tick_mark = XL_TICK_MARK.NONE
    y_axis.minor_tick_mark = XL_TICK_MARK.NONE
    y_axis.tick_labels.number_format = "#,##0"
    y_axis.tick_labels.number_format_is_linked = False
    y_axis.tick_labels.font.size = Pt(10)
    y_axis.tick_labels.font.name = FONT
    y_axis.tick_labels.font.color.rgb = Palette.GREY_600

    # Axis titles (muted, like the other chart components).
    for axis, title in ((x_axis, x_title), (y_axis, y_title)):
        if title:
            axis.has_title = True
            tf = axis.axis_title.text_frame
            tf.text = title
            f = tf.paragraphs[0].runs[0].font
            f.size = Pt(10); f.bold = False; f.name = FONT
            f.color.rgb = Palette.GREY_600

    # Learning-rate annotation: a small accent-keyed label pinned to the upper-right of the
    # plot, where the curve has descended away — the defining number of the framework.
    if learning_rate is not None:
        drop = int(round((1 - learning_rate) * 100))
        ann_w, ann_h = int(Inches(2.95)), int(Inches(0.62))
        ann_l = left + width - ann_w - int(Inches(0.35))
        ann_t = top + int(Inches(0.28))
        add_rect(slide, ann_l, ann_t, ann_w, ann_h, fill=Palette.GREY_100)
        add_rect(slide, ann_l, ann_t, Pt(3.2), ann_h, fill=color)
        add_text(slide, ann_l + Inches(0.14), ann_t + Inches(0.06),
                 ann_w - Inches(0.2), Inches(0.26),
                 f"학습률 {int(round(learning_rate * 100))}%",
                 size=11, bold=True, color=color)
        add_text(slide, ann_l + Inches(0.14), ann_t + Inches(0.31),
                 ann_w - Inches(0.2), Inches(0.26),
                 f"누적생산량 2배당 단위원가 −{drop}%",
                 size=9.5, color=Palette.GREY_900)

    return chart


def demo(slide):
    add_action_title(slide, "누적생산량이 2배가 될 때마다 단위원가가 22%씩 하락한다",
                     kicker="경험곡선", source="출처: 예시 데이터 (단위원가 = 초기 100 기준 지수)")
    # 78% 학습률: cost(2N) = 0.78 * cost(N). Volume doublings on a log2 X axis read as a
    # near-straight decline — the canonical experience-curve signature.
    points = [(100, 100.0), (200, 78.0), (400, 60.8), (800, 47.5),
              (1600, 37.0), (3200, 28.9), (6400, 22.5)]
    add_experience_curve(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                         points, learning_rate=0.78,
                         x_min=100, x_max=6400)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.0),
                "원가 우위는 규모가 아니라 누적 경험에서 나온다. "
                "초기에 점유율을 선점해 누적생산량을 빠르게 키워라.")
