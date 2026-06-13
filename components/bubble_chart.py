"""Bubble chart — three variables at once: x, y position plus bubble SIZE (magnitude).

A native python-pptx bubble chart (BubbleChartData). Each item is one (x, y, size) point;
size encodes a third measure (e.g. revenue) on top of the two positional axes. Used for
portfolio / attractiveness-vs-competitiveness views where a 2-axis scatter loses the
"how big is each business" story. One business is highlighted in ACCENT, the rest muted.
"""
import math
from pptx.chart.data import BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_MARK
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_bubble(slide, left, top, width, height, points, colors=None,
               x_title="", y_title="", highlight=None, quadrant=True):
    """points: list of dicts {"label": str, "x": float, "y": float, "size": float}.
       Each point becomes its own one-point series so it carries a distinct color and
       a name label. `highlight` (label) is drawn in ACCENT; the rest are muted greys/navy.
       `quadrant`=True draws a faint cross at the axis midpoints behind the plot.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES

    # axis scale: snap to clean rounded bounds + a round major unit so the ticks read
    # 0,2,4,6,8,10 instead of the raw data-derived fractions. Anchored at 0 when the data
    # is non-negative (portfolio quadrants read off the origin) and rounded up with at
    # least half a major step of headroom so the largest bubble never clips the frame.
    xs = [p["x"] for p in points] or [0, 1]
    ys = [p["y"] for p in points] or [0, 1]

    def nice_axis(lo, hi):
        hi = max(hi, lo + 1e-9)
        base = 0.0 if lo >= 0 else lo
        raw_step = (hi - base) / 5.0                     # aim for ~5 intervals
        mag = 10 ** math.floor(math.log10(raw_step)) if raw_step > 0 else 1.0
        step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw_step - 1e-9)
        amin = 0.0 if lo >= 0 else math.floor(lo / step) * step
        amax = math.ceil(hi / step) * step
        if amax - hi < step * 0.5:                       # headroom so big bubbles clear the top
            amax += step
        return amin, amax, step

    x_lo, x_hi, x_unit = nice_axis(min(xs), max(xs))
    y_lo, y_hi, y_unit = nice_axis(min(ys), max(ys))

    # plot rectangle (approx inset inside the chart frame, leaving room for axes/labels)
    pl = left + int(width * 0.085)
    pr = left + int(width * 0.985)
    pt_ = top + int(height * 0.045)
    pb = top + int(height * 0.875)

    def to_xy(dx, dy):
        px = pl + int((pr - pl) * (dx - x_lo) / (x_hi - x_lo))
        py = pt_ + int((pb - pt_) * (1 - (dy - y_lo) / (y_hi - y_lo)))
        return px, py

    # Faint quadrant cross at the data midpoints. Z-ORDER: draw the lines BEFORE the chart
    # so the bubbles render ON TOP of them — otherwise the crosshair slices through a bubble
    # (the "보안" defect). Shapes added later sit above earlier ones in the slide's z-order.
    if quadrant:
        vx, _ = to_xy((x_lo + x_hi) / 2.0, y_lo)
        _, hy = to_xy(x_lo, (y_lo + y_hi) / 2.0)
        add_rect(slide, vx, pt_, Pt(1), pb - pt_, fill=Palette.GREY_200)
        add_rect(slide, pl, hy, pr - pl, Pt(1), fill=Palette.GREY_200)

    cd = BubbleChartData()
    for p in points:
        s = cd.add_series(p["label"])
        s.add_data_point(p["x"], p["y"], p["size"])
    gf = slide.shapes.add_chart(XL_CHART_TYPE.BUBBLE, left, top, width, height, cd)
    chart = gf.chart
    chart.font.size = Pt(11)
    chart.font.name = FONT
    chart.has_legend = False

    # decide the highlight: explicit label, else the largest bubble
    hi_label = highlight
    if hi_label is None and points:
        hi_label = max(points, key=lambda p: p["size"])["label"]

    # color each one-point series; highlight in ACCENT, others muted
    muted = [Palette.NAVY, Palette.GREY_400, Palette.GREY_600, Palette.GREY_400]
    mi = 0
    for ser, p in zip(chart.series, points):
        is_hi = (p["label"] == hi_label)
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = col
        ser.format.line.color.rgb = Palette.WHITE
        ser.format.line.width = Pt(1.25)
    chart.plots[0].bubble_scale = 70   # keep bubbles inside the frame

    # axes: fixed scale, no gridlines, light ticks, axis titles
    vax = chart.value_axis          # Y
    cax = chart.category_axis       # X (value axis on a bubble chart)
    for ax, lo, hi, unit, title in ((vax, y_lo, y_hi, y_unit, y_title),
                                     (cax, x_lo, x_hi, x_unit, x_title)):
        ax.has_major_gridlines = False
        ax.has_minor_gridlines = False
        ax.minimum_scale = lo
        ax.maximum_scale = hi
        ax.major_unit = unit            # round step -> ticks land on 0,2,4,6,8,10
        # whole-number ticks for integer steps, else keep one decimal; valid Excel codes
        ax.tick_labels.number_format = "0" if float(unit).is_integer() else "0.0"
        ax.tick_labels.number_format_is_linked = False
        ax.major_tick_mark = XL_TICK_MARK.NONE
        ax.minor_tick_mark = XL_TICK_MARK.NONE
        ax.tick_labels.font.size = Pt(9)
        ax.tick_labels.font.name = FONT
        ax.tick_labels.font.color.rgb = Palette.GREY_600
        ax.format.line.color.rgb = Palette.GREY_400
        ax.format.line.width = Pt(1)
        if title:
            ax.has_title = True
            ax.axis_title.text_frame.text = title
            tf = ax.axis_title.text_frame
            r = tf.paragraphs[0].runs[0]
            r.font.size = Pt(11)
            r.font.bold = True
            r.font.name = FONT
            r.font.color.rgb = Palette.GREY_600

    # per-bubble name labels overlaid above each point (python-pptx can't style
    # native bubble data labels per-series, so draw clean textboxes instead)
    lab_w = int(Inches(1.6))
    lab_h = int(Inches(0.26))
    max_size = max(s["size"] for s in points) or 1
    for p in points:
        is_hi = (p["label"] == hi_label)
        cx, cy = to_xy(p["x"], p["y"])
        # offset the label just clear of the bubble TOP. A bubble's rendered RADIUS scales with
        # sqrt(size) (area ∝ size), so use sqrt here too — a linear offset under-clears the
        # mid-size bubbles and the glyphs land on the fill. The 0.42" coefficient tracks the
        # bubble_scale=70 rendered radius (the largest bubble's radius ≈ 0.42"); an oversized
        # coefficient pushes every label too high and the mid-size "광고" bubble's label floats
        # far off and crosses the quadrant line. Plus a small constant gap so the label hugs the
        # arc without a glyph ever touching it — the SAME small offset for every bubble.
        r = int(Inches(0.10)) + int(Inches(0.42) * math.sqrt(p["size"] / max_size))
        add_text(slide, cx - lab_w // 2, cy - r - lab_h, lab_w, lab_h, p["label"],
                 size=10.5, bold=is_hi, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM,
                 color=Palette.ACCENT if is_hi else Palette.GREY_900)

    return chart


def demo(slide):
    add_action_title(slide, "고성장·고경쟁력 사업(클라우드)에 투자를 집중해야 한다",
                     kicker="사업 포트폴리오", source="출처: 예시 데이터 · 버블 크기 = 매출(억원)")
    add_bubble(slide, MARGIN, Inches(2.0), Inches(8.2), Inches(4.5),
               [{"label": "클라우드", "x": 8.2, "y": 7.6, "size": 920},
                {"label": "보안",     "x": 6.4, "y": 5.1, "size": 540},
                {"label": "결제",     "x": 5.0, "y": 6.2, "size": 610},
                {"label": "광고",     "x": 3.6, "y": 3.4, "size": 380},
                {"label": "단말",     "x": 2.4, "y": 2.1, "size": 260}],
               x_title="시장 매력도 →", y_title="경쟁력 →", highlight="클라우드")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.2),
                "클라우드는 매력도·경쟁력·매출이 모두 1위다. 단말은 두 축 모두 하위로, "
                "철수 또는 제휴를 검토하라.")
