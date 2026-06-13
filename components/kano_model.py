"""Kano 모델 — customer satisfaction (Y) vs. functionality/실현 정도 (X) with three response curves.

Kano's model maps how three classes of product attributes drive satisfaction as their degree of
implementation grows. The Y axis runs from 불만족(dissatisfied) up through a zero midline to
만족(delighted); the X axis runs from 미충족(absent) to 완전충족(fully implemented). Three curves
share the plane:
  • 기본 품질 (Must-be / 당연): concave-saturating — absence plunges deep into dissatisfaction, but
    even full implementation only climbs back to neutral (it can never delight).
  • 성능 품질 (One-dimensional / 일원): a straight diagonal through the origin — more is linearly better.
  • 매력 품질 (Attractive / 매력, exciters): convex — absence is shrugged off (stays near neutral), but
    implementation curves steeply up into delight.
The story curve carries the message in ACCENT; the other two recede to navy/grey (data-ink discipline).
python-pptx has no curve primitive, so each curve is a dense polyline of thin rotated rectangles (the
library connector idiom) over a quiet grey 2-axis frame whose origin sits at the satisfaction midline.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Straight segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def _polyline(slide, pts, thick, color):
    """Chain a list of (x, y) points into one continuous polyline of segments."""
    for j in range(len(pts) - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, thick, color)


# ── The three canonical Kano response profiles, each mapping functionality t∈[0,1] → satisfaction
#    v∈[-1,1] (−1 = 불만족 floor, 0 = 중립 midline, +1 = 만족 ceiling). ──────────────────────────
def _basic(t):
    """Must-be: deep dissatisfaction when absent, saturating just above neutral when fully met."""
    return -1.0 + 1.12 * (1.0 - math.exp(-3.4 * t))      # concave; tops out ≈ +0.08


def _performance(t):
    """One-dimensional: linear through the origin — satisfaction tracks functionality 1:1."""
    return -0.92 + 1.84 * t                              # straight −0.92 → +0.92


def _attractive(t):
    """Attractive/exciter: near-neutral when absent, curving steeply up into delight when present."""
    return -0.06 + 0.98 * (math.exp(2.6 * t) - 1.0) / (math.exp(2.6) - 1.0)  # convex; ≈ −0.06 → +0.92


# Default three curves: (label, profile fn). Order = legend/draw order; `highlight` picks the
# ACCENT story curve and the rest mute to navy/grey.
_CURVES = [
    ("매력적 품질", _attractive),
    ("성능 품질", _performance),
    ("기본 품질", _basic),
]


def add_kano(slide, left, top, width, height, curves=None, highlight=0,
             samples=64, colors=None,
             x_label="제품·서비스의 실현 정도 (기능 충족도)",
             y_label="고객 만족도",
             x_lo="미충족", x_hi="완전 충족",
             y_lo="불만족", y_hi="만족", legend=True):
    """Draw the Kano model inside the (left, top, width, height) box.

    curves: list of (label, fn) where fn maps functionality t∈[0,1] → satisfaction v∈[-1,1]
        (−1 floor / 0 midline / +1 ceiling). Defaults to the three canonical Kano curves
        매력적/성능/기본 품질. The curve the eye should land on is `highlight`.
    highlight: index of the curve drawn thick in ACCENT teal (it carries the message); the
        rest recede to navy/grey, thinner.
    samples: polyline resolution per curve.

    The plane has its origin at the satisfaction midline: the X axis (functionality) is a grey
    rule across the vertical centre with 미충족→완전충족 anchors, and the Y axis is a grey rule up
    the left gutter with 불만족/만족 anchors. Each curve is labelled at its right end.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    curves = curves or _CURVES
    n = max(1, len(curves))
    # muted palette for the non-story curves: navy first (reads as a peer to the teal), then grey
    muted = colors or [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.GREY_600]

    # ── plot box: left gutter for the rotated y-caption + 불만족/만족 anchors, a right gutter
    #    for the curve end-labels, foot for the x-caption, headroom up top ──
    pad_l = int(Inches(0.74))                  # gutter: rotated y-label + 만족/불만족 anchors
    pad_r = int(Inches(1.72))                  # right gutter for curve end-labels
    pad_b = int(Inches(0.50))                  # foot band: x-axis caption + 미충족/완전충족 anchors
    pad_t = int(Inches(0.22))                  # headroom so the top crest never clips
    plot_l = left + pad_l
    plot_r = left + width - pad_r
    plot_w = plot_r - plot_l
    plot_t = top + pad_t
    plot_b = top + height - pad_b
    plot_h = plot_b - plot_t
    mid_y = int(plot_t + plot_h / 2.0)         # satisfaction = 0 (the origin line)

    def x_of(t):                               # t in 0..1 → functionality axis
        return plot_l + plot_w * t

    def y_of(v):                               # v in −1..1 → satisfaction, 0 at the midline
        return mid_y - (plot_h / 2.0) * max(-1.0, min(1.0, v))

    # ── quiet frame: faint band behind the plot, a Y rule up the left edge, and the X rule
    #    along the satisfaction midline (the defining Kano origin) ──
    add_rect(slide, plot_l, plot_t, plot_w, plot_h, fill=Palette.GREY_100)
    # Y axis (satisfaction): thin grey spine up the left edge
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.4), plot_h, fill=Palette.GREY_400)
    # X axis (functionality): grey rule across the vertical centre = the 만족/불만족 divide
    add_rect(slide, plot_l, int(mid_y - Pt(0.7)), plot_w, Pt(1.4), fill=Palette.GREY_400)

    # ── axis end-anchors: 만족/불만족 up the Y gutter, 미충족/완전충족 along the X foot ──
    add_text(slide, int(plot_l - Inches(0.70)), int(plot_t - Inches(0.02)),
             int(Inches(0.64)), int(Inches(0.26)), y_hi, size=9.5, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, int(plot_l - Inches(0.70)), int(plot_b - Inches(0.24)),
             int(Inches(0.64)), int(Inches(0.26)), y_lo, size=9.5, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, int(plot_l - Inches(0.04)), int(plot_b + Pt(3)),
             int(Inches(1.4)), int(Inches(0.24)), x_lo, size=9.5, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, int(plot_r - Inches(1.4)), int(plot_b + Pt(3)),
             int(Inches(1.4)), int(Inches(0.24)), x_hi, size=9.5, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)

    # ── the three response curves over the frame; the story curve is ACCENT + thick ──────
    ts = [i / (samples - 1) for i in range(samples)]
    end_labels = []                            # (endpoint_y, label, color, bold) for the right gutter
    for i, (label, fn) in enumerate(curves):
        is_msg = (i == highlight)
        color = Palette.ACCENT if is_msg else muted[(i - (1 if i > highlight else 0)) % len(muted)]
        pts = [(x_of(t), y_of(fn(t))) for t in ts]
        _polyline(slide, pts, Pt(3.0) if is_msg else Pt(1.75), color)
        end_labels.append((pts[-1][1], label,
                           Palette.ACCENT if is_msg else Palette.GREY_900, is_msg))

    # ── curve end-labels: pinned in the right gutter at each curve's terminal height. Some curves
    #    terminate at near-identical satisfaction (매력적 vs 성능 both ≈ +0.92), so a min-spacing pass
    #    de-conflicts coincident labels — sort by endpoint-y, then push any label closer than
    #    `min_gap` to its predecessor downward, clamped to the plot band, before drawing. ─────────
    lbl_h = int(Inches(0.26))
    min_gap = int(Inches(0.24))                # min vertical separation between adjacent label tops
    band_lo = int(plot_t - Inches(0.04))       # highest a label top may sit
    band_hi = int(plot_b - Inches(0.22))       # lowest a label top may sit
    order = sorted(range(len(end_labels)), key=lambda k: end_labels[k][0])
    tops = {}
    prev_top = None
    for k in order:
        ey = end_labels[k][0]
        lbl_t = min(max(int(ey - lbl_h / 2.0), band_lo), band_hi)
        if prev_top is not None and lbl_t < prev_top + min_gap:
            lbl_t = prev_top + min_gap          # push down to clear the label above it
        tops[k] = lbl_t
        prev_top = lbl_t
    # if the stack overran the bottom of the band, lift the whole group back up so it stays in-plot
    overflow = (prev_top or band_lo) - band_hi
    if overflow > 0:
        for k in order:
            tops[k] = max(band_lo, tops[k] - overflow)

    for k, (ey, label, color, is_msg) in enumerate(end_labels):
        add_text(slide, int(plot_r + Inches(0.08)), tops[k],
                 int(pad_r - Inches(0.14)), lbl_h, label,
                 size=10.5, bold=is_msg,
                 color=color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── axis captions ───────────────────────────────────────────────────────────────────
    # x-axis: functionality, centred under the foot band
    add_text(slide, plot_l, int(plot_b + Inches(0.24)), plot_w, Inches(0.26), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: satisfaction, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.07)),
                    int(plot_t + plot_h / 2.0 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [c[0] for c in curves]
        cols = [(Palette.ACCENT if i == highlight
                 else muted[(i - (1 if i > highlight else 0)) % len(muted)])
                for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "기본 품질은 충족해도 만족을 못 주므로, 차별화는 매력적 품질 기능에 투자해야 만들어진다",
                     kicker="Kano 모델",
                     source="출처: 예시 데이터 · 3개 품질 곡선 (만족도는 상대 평가)")
    add_kano(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), highlight=0)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "기본 품질은 아무리 충족해도 중립을 넘지 못하고, 성능 품질은 투입한 만큼만 "
                "올라간다. 경쟁 우위는 부재해도 불만이 없지만 구현하면 만족이 급상승하는 "
                "매력적 품질에서 나오니, 한정된 개발 자원을 그곳에 집중하라.")
