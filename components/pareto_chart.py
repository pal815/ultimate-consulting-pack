"""Pareto (80/20) chart — bars sorted descending + a cumulative % line.

The base bars are a styled NATIVE column chart (sorted high→low). python-pptx cannot
draw a true combo chart, so the cumulative-share line, its markers, and the 80% reference
line are drawn as overlaid autoshapes/connectors over the chart's plot area (approximate
but clean). The single tallest driver is highlighted in ACCENT; the rest are muted.
"""
import math

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import Palette, add_text, add_rect, add_action_title, add_callout, add_legend, MARGIN


# Calibrated plot-area insets as a fraction of the chart frame. python-pptx does not expose
# the computed plot rectangle, so we hide the value axis (left inset → small) and keep the
# category axis (bottom inset → room for labels) and align the overlay to these fractions.
_PLOT_L = 0.020      # left gutter (value axis hidden)
_PLOT_R = 0.020      # right gutter
_PLOT_T = 0.075      # top headroom (above tallest bar)
_PLOT_B = 0.140      # bottom band for category labels


def add_pareto(slide, left, top, width, height, items, ref=0.80,
               highlight=0, num_fmt="#,##0", line_color=None):
    """items: list of (label, value). Bars are sorted descending automatically; the
    cumulative share is computed over that sorted order and drawn as a marker line.
        ref:      horizontal reference line as a share (0..1), e.g. 0.80 for 80/20.
        highlight: index (in sorted order) of the bar to paint in ACCENT.
        num_fmt:   Office number-format code for the bar (count) data labels.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    line_color = line_color or Palette.NAVY

    # ── sort descending + cumulative share ────────────────────────────────
    data = sorted(items, key=lambda kv: kv[1], reverse=True)
    labels = [d[0] for d in data]
    values = [float(d[1]) for d in data]
    total = sum(values) or 1.0
    cum, run = [], 0.0
    for v in values:
        run += v
        cum.append(run / total)             # 0..1 running share

    n = len(values)

    # ── base NATIVE column chart (single series, muted; highlight one bar) ──
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("건수", values)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,
                                left, top, width, height, cd)
    chart = gf.chart
    chart.font.size = Pt(10.5)
    chart.font.name = "Arial"
    chart.has_legend = False
    chart.has_title = False

    s = chart.series[0]
    s.format.fill.solid()
    s.format.fill.fore_color.rgb = Palette.GREY_400
    s.format.line.fill.background()
    # per-point recolor: highlight the chosen bar, mute the rest
    for i, pt in enumerate(s.points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = (Palette.ACCENT if i == highlight
                                         else Palette.GREY_400)
        pt.format.line.fill.background()

    chart.plots[0].gap_width = 70
    chart.plots[0].has_data_labels = True
    dls = chart.plots[0].data_labels
    dls.number_format = num_fmt
    dls.number_format_is_linked = False
    dls.font.size = Pt(10)
    dls.font.bold = True
    dls.font.name = "Arial"
    dls.font.color.rgb = Palette.GREY_900

    # value axis: clean, hidden (we keep our own numbers via data labels + the % line)
    va = chart.value_axis
    va.has_major_gridlines = False
    va.has_minor_gridlines = False
    va.visible = False
    va.minimum_scale = 0.0
    va.maximum_scale = max(values) * 1.18      # headroom matches _PLOT_T

    # category axis: keep labels, drop the spine clutter
    ca = chart.category_axis
    ca.has_major_gridlines = False
    ca.has_minor_gridlines = False
    ca.tick_labels.font.size = Pt(10)
    ca.tick_labels.font.name = "Arial"

    # ── overlay geometry: the plot rectangle inside the chart frame ────────
    px = left + int(width * _PLOT_L)
    pw = width - int(width * (_PLOT_L + _PLOT_R))
    py = top + int(height * _PLOT_T)
    ph = height - int(height * (_PLOT_T + _PLOT_B))
    slot = pw / n
    centers = [px + slot * (i + 0.5) for i in range(n)]

    def y_of(share):                            # share 0..1 → y over the plot
        return py + int(ph * (1.0 - share))

    # 80% reference line (dashed-look via a thin grey rule + label)
    ry = y_of(ref)
    add_rect(slide, px, ry, pw, Pt(1.1), fill=Palette.GREY_400)
    add_text(slide, int(px + pw - Inches(0.9)), int(ry - Inches(0.26)),
             Inches(0.9), Inches(0.22), f"{ref*100:.0f}%",
             size=9.5, bold=True, color=Palette.GREY_600, align=PP_ALIGN.RIGHT)

    # cumulative line: segments between consecutive markers, drawn as rotated bars
    seg_t = Pt(1.8)
    for i in range(n - 1):
        x1, y1 = centers[i], y_of(cum[i])
        x2, y2 = centers[i + 1], y_of(cum[i + 1])
        _connector(slide, x1, y1, x2, y2, seg_t, line_color)

    # markers + cumulative % labels
    # Labels sit up-and-to-the-right of each marker instead of centered on it, so they
    # clear both the marker glyph and the bar's value label (which is centered directly
    # above the same x). Up-right is always away from the monotonically rising line, so
    # this stays collision-free for arbitrary inputs. The last marker hugs the right edge
    # of the plot, so flip its label to the left to keep it on-canvas.
    mk = int(Inches(0.085))
    lbl_w = int(Inches(0.62))
    dx = int(Inches(0.10))                       # horizontal nudge off the marker
    dy = int(Inches(0.30))                        # vertical nudge above the marker
    for i, c in enumerate(cum):
        cx, cy = int(centers[i]), y_of(c)
        add_rect(slide, cx - mk // 2, cy - mk // 2, mk, mk,
                 fill=Palette.WHITE, line=line_color, line_w=Pt(1.6),
                 shape=MSO_SHAPE.OVAL)
        last = (i == n - 1)
        lx = cx - dx - lbl_w if last else cx + dx
        align = PP_ALIGN.RIGHT if last else PP_ALIGN.LEFT
        add_text(slide, lx, cy - dy,
                 lbl_w, Inches(0.22), f"{c*100:.0f}%",
                 size=9.5, bold=True, color=line_color, align=align)

    return chart


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Draw a straight line segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def demo(slide):
    add_action_title(slide,
                     "상위 3개 원인이 전체 불량의 80%를 차지한다 — 여기에 개선을 집중하라",
                     kicker="불량 원인 파레토", source="출처: 예시 데이터")
    items = [
        ("납땜 불량", 312),
        ("부품 정렬", 198),
        ("외관 스크래치", 121),
        ("치수 공차", 64),
        ("라벨 오류", 33),
        ("기타", 19),
    ]
    add_pareto(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.4), items, ref=0.80)
    add_legend(slide, MARGIN, Inches(6.6), ["불량 건수", "누적 비율"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.2),
                "납땜·부품 정렬·외관 3개 항목만 잡아도 불량의 80%가 사라진다. "
                "꼬리의 소수 원인에 자원을 분산하지 말 것.")
