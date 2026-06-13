"""Bullet chart — a KPI's actual value vs. target, read against qualitative bands.

One horizontal row per KPI: graded background bands (poor → ok → good, light→dark grey),
a thin measure bar for the actual value (ACCENT = the one series that carries the message),
and a target tick. A compact, label-rich replacement for a gauge or a row of dials.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN)


def add_bullet(slide, left, top, width, height, kpis, label_w=Inches(2.2),
               value_w=Inches(1.05), band_colors=None, value_fmt="{:,.0f}",
               axis_max=100.0):
    """kpis: list of dicts
         {"label": str, "value": float, "target": float, "bands": [b1, b2, b3]}
       bands are cumulative upper bounds (poor ≤ b1, ok ≤ b2, good ≤ b3) given as
       absolute values on a COMMON axis (0 … axis_max, default 100). Every row shares
       that one axis, so bar lengths are directly comparable across KPIs: the measure
       bar width is value/axis_max, and the target tick sits at target/axis_max on the
       same scale. The measure bar uses ACCENT; bands are graded greys; the target is a
       NAVY tick. A faint full-width track to axis_max + a 0…axis_max end label give the
       eye a shared ruler.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w, value_w = int(label_w), int(value_w)
    # poor / ok / good — light → dark so "better" reads as deeper grey
    band_colors = band_colors or [Palette.GREY_100, Palette.GREY_200, Palette.GREY_400]

    track_x = left + label_w
    track_w = width - label_w - value_w
    axis_max = float(axis_max) or 1.0
    n = len(kpis)
    row = height // n
    barh = int(row * 0.30)        # slim measure bar, classic bullet proportion
    bandh = int(row * 0.56)       # taller band block the bar sits inside

    def x_at(v):
        """Pixel x for a value on the shared 0…axis_max axis (clamped)."""
        f = max(0.0, min(float(v), axis_max)) / axis_max
        return track_x + int(track_w * f)

    for i, k in enumerate(kpis):
        bands = k["bands"]
        y = top + i * row
        band_y = int(y + (row - bandh) // 2)
        bar_y = int(y + (row - barh) // 2)

        # faint full-width track to the common axis_max — the shared reference edge
        add_rect(slide, track_x, band_y, track_w, bandh, fill=Palette.GREY_100)

        # qualitative bands (cumulative), each edge anchored on the SHARED axis
        prev = 0.0
        for b, c in zip(bands, band_colors):
            seg_x = x_at(prev)
            seg_w = max(0, x_at(b) - seg_x)
            add_rect(slide, seg_x, band_y, seg_w, bandh, fill=c)
            prev = b

        # measure bar — the one highlighted series; width is value on the shared axis
        bar_w = max(int(Pt(1.5)), x_at(k["value"]) - track_x)
        add_rect(slide, track_x, bar_y, bar_w, barh, fill=Palette.ACCENT)

        # target tick — a tall NAVY marker anchored at target on the SHARED axis
        tx = x_at(k["target"])
        tick_h = int(bandh * 1.18)
        tick_y = int(y + (row - tick_h) // 2)
        add_rect(slide, int(tx - Pt(1.4)), tick_y, int(Pt(2.8)), tick_h, fill=Palette.NAVY)

        # KPI label (left gutter)
        add_text(slide, left, y, label_w - int(Inches(0.12)), row,
                 k["label"], size=11.5, bold=True, color=Palette.GREY_900,
                 anchor=MSO_ANCHOR.MIDDLE)
        # actual value (right gutter); accent if it cleared target, else muted
        hit = k["value"] >= k["target"]
        add_text(slide, track_x + track_w + int(Inches(0.08)), y, value_w, row,
                 value_fmt.format(k["value"]), size=12.5, bold=True,
                 color=Palette.ACCENT if hit else Palette.GREY_600,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # subtle scale reference: 0 at the track start, axis_max under the shared right edge,
    # so every row is read against the same visible 0…axis_max ruler
    axis_y = top + n * row - int(Inches(0.02))
    add_text(slide, track_x, axis_y, int(Inches(0.5)), int(Inches(0.26)),
             "0", size=8.5, color=Palette.GREY_400,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, track_x + track_w - int(Inches(0.5)), axis_y, int(Inches(0.5)),
             int(Inches(0.26)), value_fmt.format(axis_max), size=8.5,
             color=Palette.GREY_400, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "고객 만족과 정시 배송은 목표를 넘었지만 재구매율은 미달이다",
                     kicker="핵심 성과 지표", source="출처: 예시 데이터")
    kpis = [
        {"label": "고객만족 (NPS)", "value": 72, "target": 65, "bands": [40, 60, 80]},
        {"label": "정시 배송률 (%)", "value": 94, "target": 90, "bands": [80, 90, 100]},
        {"label": "재구매율 (%)",   "value": 38, "target": 45, "bands": [30, 45, 60]},
    ]
    add_bullet(slide, MARGIN, Inches(2.1), Inches(8.0), Inches(3.6), kpis)
    # band key (poor / ok / good) + target marker, under the plot
    add_legend(slide, MARGIN + Inches(2.2), Inches(5.95),
               ["미흡", "보통", "우수", "목표"],
               [Palette.GREY_100, Palette.GREY_200, Palette.GREY_400, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.1), Inches(3.7), Inches(3.0),
                "재구매율만 목표선(검정)에 못 미친다. 리텐션 프로그램에 자원을 집중하라.")
