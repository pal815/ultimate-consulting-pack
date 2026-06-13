"""Bridges 전환 모델 — three overlapping emotional curves across a transition timeline.

William Bridges' Transition Model separates the external *change* (an event) from the
internal *transition* (the psychological journey people travel). That journey runs through
three overlapping phases on a shared time x intensity plane: 끝맺음·상실·내려놓기(Ending,
Losing, Letting Go) is intense at the start and fades; 중립지대(Neutral Zone) — the
disoriented, in-between middle where old ways are gone but new ones aren't yet habitual —
swells to a peak in the centre; 새로운 시작(New Beginning) starts small and crests last as
people re-engage. The phases overlap (people feel more than one at once), so they read as
three translucent same-baseline bands with the curve lines on top. The Neutral Zone carries
the message — it is the make-or-break middle a change leader must shepherd — so it is drawn
in ACCENT while Ending/Beginning recede to navy/grey (data-ink discipline). python-pptx has
no curve primitive, so each curve is a dense polyline of thin rotated rectangles (the library
connector idiom) and each band a run of thin vertical slivers under it.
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
    """A bell-shaped emotional pulse in [0,1] time: rises to `amp` near `peak`, decays by
    `spread`. `floor` keeps a tail above zero so an overlapping phase never fully vanishes."""
    z = (t - peak) / spread
    return floor + (amp - floor) * math.exp(-z * z)


# Default three phases of the internal transition: the curves overlap on the timeline.
# (label, sub, peak-time 0..1, spread, amplitude 0..1, floor)
# Ending peaks at the start and fades; Neutral Zone swells in the middle (the make-or-break
# phase, highlighted); New Beginning rises last and crests on the right.
_PHASES = [
    ("끝맺음 · 상실", "Ending / Letting Go", 0.02, 0.34, 0.82, 0.05),
    ("중립지대", "Neutral Zone", 0.50, 0.26, 0.92, 0.08),
    ("새로운 시작", "New Beginning", 0.98, 0.34, 0.86, 0.05),
]


def add_bridges_transition(slide, left, top, width, height, phases=None,
                           colors=None, highlight=1, samples=64,
                           x_label="전환의 시간 →", y_label="감정 강도",
                           legend=False):
    """Draw the Bridges transition curves inside the (left, top, width, height) box.

    phases: list of (label, sub, peak, spread, amp, floor) — one emotional pulse per phase,
        ordered Ending→Neutral→Beginning. `peak` is the crest time (0=left/start of the
        transition, 1=right/settled), `spread` its width (wider = more overlap with its
        neighbours), `amp` its peak height (0..1 of the plot), `floor` a non-zero tail so the
        overlapping phases keep a base and read as concurrent, not sequential.
    highlight: index drawn in ACCENT (the message phase — the Neutral Zone, where a change
        leader must actively coach); the rest mute to navy/grey.
    samples: polyline resolution per curve.

    The three curves share one faint baseline and sit on translucent same-hue bands so the
    overlap of feelings reads as the dominant visual; phase-boundary rules and a top label
    strip mark where each phase dominates. The highlighted Neutral Zone gets a teal band and
    a thick ACCENT line so the eye lands on the critical middle.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    phases = phases or _PHASES
    n = len(phases)

    # Muted palette for the non-message phases: navy + greys only, never ACCENT — teal is
    # reserved for the single highlighted phase so all three read apart.
    # (Default SERIES starts with ACCENT, which would clash with the highlight.)
    muted = colors or [Palette.NAVY, Palette.GREY_400, Palette.GREY_600,
                       Palette.GREY_900, Palette.NAVY, Palette.GREY_600]

    def color_of(i):
        return Palette.ACCENT if i == highlight else muted[i % len(muted)]

    # ── plot box: left gutter for the y-axis caption, foot for the x-axis, head for the
    #    phase-label strip so the tallest crest never clips into it ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_b = int(Inches(0.42))                 # foot band for axis + x label
    pad_t = int(Inches(0.55))                 # headroom: phase-label strip + crest gap
                                              # (tall Neutral-Zone crest must clear the chip)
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

    # ── phase boundary rules: where one phase hands the dominant feeling to the next.
    #    Drawn at the equal-slice edges so the timeline reads as three overlapping stages. ──
    edges = [i / n for i in range(n + 1)]
    for i in range(1, n):
        bx = int(x_of(edges[i]))
        add_rect(slide, int(bx - Pt(0.6)), plot_t, Pt(1.2), plot_h,
                 fill=Palette.GREY_200)

    # ── faint baseline + left axis rule (the quiet frame) ─────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # pre-sample the shared time axis so we can both shade and stroke each curve
    ts = [i / (samples - 1) for i in range(samples)]

    # ── draw back-to-front: muted phases' bands first, the ACCENT one's band on top ──
    order = sorted(range(n), key=lambda i: 0 if i == highlight else 1, reverse=True)

    for idx in order:
        label, sub, peak, spread, amp, floor = phases[idx]
        # all bands share one very-light tint; the curve lines carry the color/contrast so
        # the overlapping fills never muddy into each other.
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
        label, sub, peak, spread, amp, floor = phases[idx]
        is_msg = (idx == highlight)
        line_color = color_of(idx)
        thick = Pt(3.0) if is_msg else Pt(1.9)

        ys = [_bell(t, peak, spread, amp, floor) for t in ts]
        pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, ys)]
        for j in range(len(pts) - 1):
            x1, y1 = pts[j]
            x2, y2 = pts[j + 1]
            _connector(slide, x1, y1, x2, y2, thick, line_color)

        # crest marker + on-curve label at each curve's visible peak
        cj = max(range(len(pts)), key=lambda k: -pts[k][1])
        cx, cy = pts[cj]
        cx = min(max(cx, plot_l), plot_r)
        mk = int(Inches(0.17)) if is_msg else int(Inches(0.13))
        add_rect(slide, int(cx - mk / 2), int(cy - mk / 2), mk, mk,
                 fill=line_color, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)

        # label chip floats just above the crest. Anchor its floor to the marker (not a
        # pinned plot_t band) so the two-line chip always clears the dot — the tall
        # highlighted crest + its larger marker would otherwise rise into a pinned band and
        # the sub-label ('Neutral Zone') would collide with the teal dot.
        chip_w = int(Inches(2.1))
        chip_h = int(Inches(0.50))            # bold line + sub line stack height
        lx = int(min(max(cx - chip_w / 2, plot_l), plot_r - chip_w))
        # keep the whole chip above the marker's top edge with a small gap…
        ly = int(cy - mk / 2 - Inches(0.10) - chip_h)
        # …but never let it slide above the headroom strip (off the top of the plot box).
        ly = max(ly, int(top + Inches(0.04)))
        add_text(slide, lx, ly, chip_w, Inches(0.26), label,
                 size=12.5, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, lx, int(ly + Inches(0.24)), chip_w, Inches(0.24), sub,
                 size=9.5, bold=False,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: the time of the transition, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: emotional intensity, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [p[0] for p in phases]
        cols = [color_of(i) for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "변화 자체보다 중립지대를 어떻게 관리하느냐가 전환의 성패를 가른다",
                     kicker="브리지스 전환 모델", source="출처: 예시 데이터 · Bridges Transition Model")
    # (단계, 영문 보조 라벨, 정점 시점 0~1, 폭, 정점 높이 0~1, 잔존 바닥) — 3 구간 시간축
    phases = [
        ("끝맺음 · 상실", "Ending / Letting Go", 0.02, 0.34, 0.82, 0.05),
        ("중립지대", "Neutral Zone", 0.50, 0.26, 0.92, 0.08),
        ("새로운 시작", "New Beginning", 0.98, 0.34, 0.86, 0.05),
    ]
    add_bridges_transition(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.25),
                           phases, highlight=1)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "구성원은 옛 방식을 내려놓는 상실감과 새 시작 사이의 중립지대에서 가장 크게 흔들린다. "
                "이 구간을 방치하면 전환이 좌초하므로, 소통과 단기 성과로 중립지대를 적극 관리하라.")
