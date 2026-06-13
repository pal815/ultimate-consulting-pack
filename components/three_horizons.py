"""Three Horizons — overlapping growth curves for defend / build / create over time.

McKinsey's Three Horizons of Growth: three S-then-bell curves rising and handing
off across a shared time x value plane. H1 (core, defend) is high today and fades;
H2 (emerging, build) peaks mid-term; H3 (new, create) starts small and crests last
and highest — it carries the strategic message, so it is drawn in ACCENT while H1/H2
recede to navy/grey (data-ink discipline). Each curve sits on a faint same-hue band so
the hand-off of growth reads as the dominant visual. python-pptx has no curve or
line-segment primitive, so every curve is a dense polyline of thin rotated rectangles
(the library connector idiom) and each band a run of thin vertical slivers under it.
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


def _bell(t, peak, spread, amp, floor=0.0):
    """A skewed-bell growth pulse in [0,1] time: rises to `amp` near `peak`, decays by
    `spread`. `floor` keeps a tail above zero so a fading horizon never vanishes."""
    z = (t - peak) / spread
    return floor + (amp - floor) * math.exp(-z * z)


# Default three horizons: (label, sub, peak-time 0..1, spread, amplitude 0..1, floor)
# H1 already past its peak and fading; H2 cresting mid; H3 rising last and highest.
_HORIZONS = [
    ("H1", "핵심 사업 방어", -0.05, 0.42, 0.62, 0.10),
    ("H2", "신성장 동력 구축", 0.52, 0.34, 0.78, 0.04),
    ("H3", "미래 사업 창출", 1.18, 0.40, 1.00, 0.02),
]


def add_three_horizons(slide, left, top, width, height, horizons=None,
                       colors=None, highlight=2, samples=64,
                       x_label="시간", y_label="가치 / 성장",
                       now_label="현재", legend=False):
    """Draw the Three Horizons growth curves inside the (left, top, width, height) box.

    horizons: list of (label, sub, peak, spread, amp, floor) — one growth pulse each,
        ordered H1→Hn. `peak` is the crest time (0=left/now, 1=right/future; values
        outside [0,1] just push the crest off-frame), `spread` its width, `amp` its peak
        height (0..1 of the plot), `floor` a non-zero tail so a fading curve keeps a base.
    highlight: index drawn in ACCENT (the message horizon); the rest mute to navy/grey.
    samples: polyline resolution per curve.

    The highlighted horizon sits on an ACCENT-tinted band and a thick ACCENT line with a
    crest marker; the others are quiet navy/grey so the eye lands on the future horizon.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    horizons = horizons or _HORIZONS
    n = len(horizons)

    # Muted palette for the non-message horizons: navy + greys only, never ACCENT —
    # teal is reserved for the single highlighted horizon so all three read apart.
    # (Default SERIES starts with ACCENT, which would clash with the highlight.)
    muted = colors or [Palette.GREY_400, Palette.NAVY, Palette.GREY_600,
                       Palette.GREY_900, Palette.GREY_400, Palette.GREY_600]

    def color_of(i):
        return Palette.ACCENT if i == highlight else muted[i % len(muted)]

    # ── plot box: leave a left gutter for the y-axis caption, a foot for the x-axis ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_b = int(Inches(0.42))                 # foot band for axis + x label
    pad_t = int(Inches(0.30))                 # headroom so the tallest crest never clips
    plot_l = left + pad_l
    plot_r = left + width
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

    # ── "현재" divider: dashed-look vertical guide near the left (today) ───────
    now_x = int(x_of(0.06))
    add_rect(slide, int(now_x - Pt(0.6)), plot_t, Pt(1.2), plot_h,
             fill=Palette.GREY_200)
    add_text(slide, int(now_x - Inches(0.55)), int(plot_t - Inches(0.02)),
             Inches(1.1), Inches(0.24), now_label, size=9, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # pre-sample the shared time axis so we can both shade and stroke each curve
    ts = [i / (samples - 1) for i in range(samples)]

    # ── draw back-to-front: muted horizons first, the ACCENT one on top ───────
    order = sorted(range(n), key=lambda i: 0 if i == highlight else 1, reverse=True)

    for idx in order:
        label, sub, peak, spread, amp, floor = horizons[idx]
        # all bands share one very-light tint; the curve lines carry the color/contrast
        band_fill = Palette.GREY_100

        ys = [_bell(t, peak, spread, amp, floor) for t in ts]
        pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, ys)]

        # shaded band under the curve: thin vertical slivers from baseline up to the line
        sliver_w = max(1, int(plot_w / (samples - 1)) + int(Pt(0.4)))
        for (px, py) in pts:
            h = int(plot_b - py)
            if h <= 0:
                continue
            add_rect(slide, int(px - sliver_w / 2), int(py), sliver_w, h,
                     fill=band_fill)

    # stroke lines on top of all bands (so curves are never hidden by a later band)
    for idx in order:
        label, sub, peak, spread, amp, floor = horizons[idx]
        is_msg = (idx == highlight)
        line_color = color_of(idx)
        thick = Pt(3.0) if is_msg else Pt(1.9)

        ys = [_bell(t, peak, spread, amp, floor) for t in ts]
        pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, ys)]
        for j in range(len(pts) - 1):
            x1, y1 = pts[j]
            x2, y2 = pts[j + 1]
            _connector(slide, x1, y1, x2, y2, thick, line_color)

        # crest marker + on-curve H-label at each curve's visible peak
        # pick the highest sampled point that is inside the frame
        cj = max(range(len(pts)), key=lambda k: -pts[k][1])
        cx, cy = pts[cj]
        cx = min(max(cx, plot_l), plot_r)
        mk = int(Inches(0.17)) if is_msg else int(Inches(0.13))
        add_rect(slide, int(cx - mk / 2), int(cy - mk / 2), mk, mk,
                 fill=line_color, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)

        # label chip floats just above the crest (clamped within the plot)
        chip_w = int(Inches(1.9))
        lx = int(min(max(cx - chip_w / 2, plot_l), plot_r - chip_w))
        ly = int(max(cy - Inches(0.62), plot_t - Inches(0.06)))
        add_text(slide, lx, ly, chip_w, Inches(0.26), label,
                 size=13, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, lx, int(ly + Inches(0.24)), chip_w, Inches(0.24), sub,
                 size=9.5, bold=False,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: time, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: value, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [f"{h[0]} {h[1]}" for h in horizons]
        cols = [color_of(i) for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "핵심 사업이 정점을 지나는 지금, 미래 사업(H3)에 성장 투자를 앞당겨야 한다",
                     kicker="3대 성장 지평", source="출처: 예시 데이터 · McKinsey Three Horizons")
    # (라벨, 설명, 정점 시점 0~1, 폭, 정점 높이 0~1, 잔존 바닥)
    horizons = [
        ("H1", "핵심 사업 방어", -0.05, 0.42, 0.62, 0.10),
        ("H2", "신성장 동력 구축", 0.52, 0.34, 0.80, 0.04),
        ("H3", "미래 사업 창출", 1.16, 0.40, 1.00, 0.02),
    ]
    add_three_horizons(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.25),
                       horizons, highlight=2)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "H1의 수익이 정점을 지나는 동안 H3는 아직 작다. 지금 H3 역량과 "
                "투자를 선제적으로 키워 다음 성장 곡선을 준비하라.")
