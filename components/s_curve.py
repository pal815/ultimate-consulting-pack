"""S-Curve — overlapping technology/growth S-curves on a performance vs effort plane.

The S-curve (technology/innovation): performance rises slowly while a technology is
immature, accelerates steeply through its growth phase, then flattens as it nears its
natural limit — tracing a logistic "S". Disruption is the canonical two-curve story: an
incumbent S-curve is already flattening near its ceiling when an emerging S-curve, born
later and lower, climbs through and overtakes it. The emerging curve carries the
strategic message, so it is drawn in ACCENT while the incumbent recedes to navy/grey
(data-ink discipline). python-pptx has no curve primitive, so every curve is a dense
polyline of thin rotated rectangles (the library connector idiom) and the crossover —
where the new curve overtakes the old — is marked as the inflection of the narrative.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, add_text, add_rect, add_action_title,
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


def _logistic(t, mid, steep, amp, base=0.0):
    """A logistic S in [0,1] time: rises from `base` toward `amp`, with its steep
    growth phase centred on `mid` and slope set by `steep` (larger = sharper)."""
    return base + (amp - base) / (1.0 + math.exp(-steep * (t - mid)))


# Default two S-curves: (label, sub, mid-time 0..1, steepness, amplitude 0..1, base).
# Incumbent matures early and flattens near a lower ceiling; the new curve is born
# later and lower but climbs through to a higher ceiling — the disruption story.
_CURVES = [
    ("기존 기술", "성숙·한계 도달", 0.32, 11.0, 0.66, 0.06),
    ("신규 기술", "도약·추월", 0.66, 12.0, 1.00, 0.02),
]


def add_s_curve(slide, left, top, width, height, curves=None,
                colors=None, highlight=1, samples=72,
                x_label="투입 / 시간", y_label="성능",
                limit_label="기술적 한계", legend=False):
    """Draw overlapping technology S-curves inside the (left, top, width, height) box.

    curves: list of (label, sub, mid, steep, amp, base) — one logistic S each. `mid`
        is the centre of the steep growth phase (0=left/start, 1=right/future), `steep`
        the slope of that phase, `amp` the ceiling height (0..1 of the plot), `base` the
        low starting plateau. Order incumbent→emerging; the emerging curve should reach a
        higher `amp` so it visibly overtakes (the disruption narrative).
    highlight: index drawn in ACCENT (the message curve); the rest mute to navy/grey.
    samples: polyline resolution per curve.

    The highlighted curve is a thick ACCENT line ending in a marker; the incumbent is a
    quiet navy line with a dashed-look ceiling rule, and the crossover point — where the
    new curve overtakes the old — is marked so the hand-off reads at a glance.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    curves = curves or _CURVES
    n = len(curves)

    # Muted palette for the non-message curves: navy + greys only, never ACCENT —
    # teal is reserved for the single highlighted curve so both curves read apart.
    # (Default SERIES starts with ACCENT, which would clash with the highlight.)
    muted = colors or [Palette.NAVY, Palette.GREY_400, Palette.GREY_600,
                       Palette.GREY_900, Palette.GREY_400, Palette.GREY_600]

    def color_of(i):
        return Palette.ACCENT if i == highlight else muted[i % len(muted)]

    # ── plot box: leave a left gutter for the y-axis caption, a foot for the x-axis ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_r = int(Inches(1.55))                 # right gutter for end markers + curve labels
    pad_b = int(Inches(0.42))                 # foot band for axis + x label
    pad_t = int(Inches(0.30))                 # headroom so the tallest ceiling never clips
    plot_l = left + pad_l
    plot_r = left + width - pad_r
    plot_w = plot_r - plot_l
    plot_t = top + pad_t
    plot_b = top + height - pad_b
    plot_h = plot_b - plot_t

    def x_of(t):
        return plot_l + plot_w * t

    def y_of(v):                               # v in 0..1 of plot height
        return plot_b - plot_h * v

    # ── faint baseline + left axis rule (the quiet frame) ─────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # pre-sample the shared time axis so we can both shade and stroke each curve
    ts = [i / (samples - 1) for i in range(samples)]

    # ── draw back-to-front: muted curves first, the ACCENT one on top ─────────
    order = sorted(range(n), key=lambda i: 0 if i == highlight else 1, reverse=True)

    # shaded bands under each curve: thin vertical slivers from baseline up to the line
    for idx in order:
        label, sub, mid, steep, amp, base = curves[idx]
        band_fill = Palette.GREY_100          # all bands share one very-light tint
        ys = [_logistic(t, mid, steep, amp, base) for t in ts]
        pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, ys)]
        sliver_w = max(1, int(plot_w / (samples - 1)) + int(Pt(0.4)))
        for (px, py) in pts:
            h = int(plot_b - py)
            if h <= 0:
                continue
            add_rect(slide, int(px - sliver_w / 2), int(py), sliver_w, h,
                     fill=band_fill)

    # ── ceiling guide for the highlighted curve (its "기술적 한계") ───────────
    hl = curves[highlight]
    ceil_y = int(y_of(min(1.0, hl[4])))
    seg = int(Inches(0.12))
    gap = int(Inches(0.07))
    cx0 = plot_l
    while cx0 < plot_r:                        # dashed-look horizontal limit rule
        add_rect(slide, cx0, int(ceil_y - Pt(0.6)), min(seg, plot_r - cx0), Pt(1.2),
                 fill=Palette.GREY_400)
        cx0 += seg + gap
    add_text(slide, int(plot_r - Inches(1.7)), int(ceil_y - Inches(0.26)),
             Inches(1.66), Inches(0.22), limit_label, size=9, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)

    # stroke lines on top of all bands (so curves are never hidden by a later band)
    curve_pts = {}
    for idx in order:
        label, sub, mid, steep, amp, base = curves[idx]
        is_msg = (idx == highlight)
        line_color = color_of(idx)
        thick = Pt(3.0) if is_msg else Pt(1.9)

        ys = [_logistic(t, mid, steep, amp, base) for t in ts]
        pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, ys)]
        curve_pts[idx] = pts
        for j in range(len(pts) - 1):
            x1, y1 = pts[j]
            x2, y2 = pts[j + 1]
            _connector(slide, x1, y1, x2, y2, thick, line_color)

    # ── crossover marker: where the emerging curve overtakes the incumbent ────
    if n >= 2 and highlight < n:
        inc = next((i for i in range(n) if i != highlight), None)
        if inc is not None:
            hp, ip = curve_pts[highlight], curve_pts[inc]
            cross = None
            for k in range(1, len(ts)):        # first sample where new climbs above old
                if hp[k][1] <= ip[k][1] and hp[k - 1][1] > ip[k - 1][1]:
                    cross = k
                    break
            if cross is not None:
                xc, yc = hp[cross]
                add_rect(slide, int(xc - Pt(0.6)), plot_t, Pt(1.2),
                         int(yc - plot_t), fill=Palette.GREY_200)
                mk = int(Inches(0.15))
                add_rect(slide, int(xc - mk / 2), int(yc - mk / 2), mk, mk,
                         fill=Palette.WHITE, line=Palette.ACCENT, line_w=Pt(1.6),
                         shape=MSO_SHAPE.OVAL)
                add_text(slide, int(xc - Inches(0.75)), int(plot_t - Inches(0.04)),
                         Inches(1.5), Inches(0.22), "추월점", size=9, bold=True,
                         color=Palette.ACCENT, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.BOTTOM)

    # ── end markers + curve labels (chip sits at each curve's right-hand end) ──
    for idx in order:
        label, sub, mid, steep, amp, base = curves[idx]
        is_msg = (idx == highlight)
        line_color = color_of(idx)
        pts = curve_pts[idx]
        ex, ey = pts[-1]                       # right-hand end of the curve
        mk = int(Inches(0.17)) if is_msg else int(Inches(0.13))
        add_rect(slide, int(ex - mk / 2), int(ey - mk / 2), mk, mk,
                 fill=line_color, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)

        # chip sits in the right gutter, just past the end marker, centred on the line
        chip_w = int(Inches(1.5))
        lx = int(ex + Inches(0.14))
        ly = int(min(max(ey - Inches(0.22), plot_t), plot_b - Inches(0.46)))
        add_text(slide, lx, ly, chip_w, Inches(0.24), label,
                 size=12.5, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, lx, int(ly + Inches(0.23)), chip_w, Inches(0.22), sub,
                 size=9.5, bold=False,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: effort/time, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: performance, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [f"{c[0]} · {c[1]}" for c in curves]
        cols = [color_of(i) for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "기존 기술이 한계에 다다른 지금, 신규 기술 S-커브로 선제 전환해 추월당하지 말아야 한다",
                     kicker="S-커브 (기술 / 성장)", source="출처: 예시 데이터 · Technology S-Curve")
    # (라벨, 설명, 성장기 중심 0~1, 기울기, 정점 높이 0~1, 시작 바닥)
    curves = [
        ("기존 기술", "성숙·한계 도달", 0.32, 11.0, 0.66, 0.06),
        ("신규 기술", "도약·추월", 0.66, 12.0, 1.00, 0.02),
    ]
    add_s_curve(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                curves, highlight=1)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.4),
                "기존 기술은 이미 한계에 근접해 추가 투입 대비 성능 개선이 둔화된다. "
                "추월점이 오기 전에 신규 기술 S-커브로 R&D와 투자를 옮겨 다음 성능 곡선을 선점하라.")
