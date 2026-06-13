"""변화 곡선(Kübler-Ross) — the emotional U-curve people travel through a change over time.

The Kübler-Ross change curve plots morale/performance (Y) against time (X) as a single
dipping-then-recovering curve through five stages: 충격·부정(Shock/Denial) at a moderate
start, sliding into 분노·저항(Anger/Frustration), bottoming out at 우울·침체(Depression) —
the morale trough — then climbing back up through 수용(Acceptance) to settle above the
starting line at 통합·정착(Integration). The trough is the make-or-break low a change leader
must shepherd people through, so it is drawn in ACCENT while the rest of the curve, the
stage markers and the axes recede to navy/grey (data-ink discipline). The five stages read
as faint vertical bands with a top label strip and on-curve markers. python-pptx has no
curve primitive, so the line is a dense polyline of thin rotated rectangles (the library
connector idiom) and the band fills are plain rectangles behind it.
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


def _morale(t, nodes):
    """Morale level in [0,1] at time t in [0,1], smoothly interpolated through the stage
    nodes. Each stage contributes a node at its centre time; a cosine ease between adjacent
    nodes gives the canonical Kübler-Ross dip-then-recover U without any curve primitive."""
    if t <= nodes[0][0]:
        return nodes[0][1]
    if t >= nodes[-1][0]:
        return nodes[-1][1]
    for k in range(len(nodes) - 1):
        t0, v0 = nodes[k]
        t1, v1 = nodes[k + 1]
        if t0 <= t <= t1:
            u = (t - t0) / (t1 - t0) if t1 > t0 else 0.0
            ease = 0.5 - 0.5 * math.cos(math.pi * u)   # smoothstep via cosine
            return v0 + (v1 - v0) * ease
    return nodes[-1][1]


# Default five stages of the Kübler-Ross change curve, left→right over time.
# (label, sub, centre-time 0..1, morale 0..1) — morale starts moderate, sinks to the
# Depression trough, then recovers above the start at Integration. The trough is the
# highlighted stage (index 2) a change leader must actively coach people through.
_STAGES = [
    ("충격 · 부정", "Shock / Denial", 0.07, 0.62),
    ("분노 · 저항", "Anger", 0.30, 0.40),
    ("우울 · 침체", "Depression", 0.52, 0.12),
    ("수용", "Acceptance", 0.76, 0.55),
    ("통합 · 정착", "Integration", 0.95, 0.86),
]


def add_change_curve(slide, left, top, width, height, stages=None,
                     highlight=2, samples=80, colors=None,
                     x_label="변화 이후 시간 →", y_label="사기 · 성과",
                     curve_label="변화 곡선", legend=False):
    """Draw the Kübler-Ross change curve inside the (left, top, width, height) box.

    stages: list of (label, sub, centre-time 0..1, morale 0..1) — one node per stage,
        ordered Shock→Integration, tiling the time axis in equal slices for the bands.
        `centre-time` places the stage's on-curve marker; `morale` is its height (0..1 of
        the plot), tracing the dip-then-recover U (defaults to the canonical five stages).
    highlight: index of the stage shaded in an ACCENT-tinted band with an ACCENT marker +
        label — the morale trough (우울·침체) where a change leader must intervene; the rest
        mute to grey. The curve is always ACCENT — it carries the message.
    samples: polyline resolution for the curve.

    The morale curve is a single ACCENT polyline; stage boundaries are faint grey rules with
    stage labels in a strip along the top, on-curve markers at each stage, and the highlighted
    trough sits on a faint teal band so the reader sees where the story bottoms out.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or _STAGES
    n = max(1, len(stages))

    # muted band tints for the non-message stages: greys only, never ACCENT — teal is
    # reserved for the highlighted trough + the curve so they read apart.
    muted = colors or [Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
                       Palette.NAVY, Palette.GREY_600]

    # ── plot box: left gutter for the y-axis caption, foot for the x-axis, head for the
    #    stage-label strip so the tallest crest never clips into it ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_b = int(Inches(0.42))                 # foot band for axis + x label
    pad_t = int(Inches(0.40))                 # headroom: stage-label strip + crest gap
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

    # ── stage bands behind everything: faint alternating greys so the five slices read
    #    apart; the highlighted trough gets a slightly stronger band on top ──
    edges = [i / n for i in range(n + 1)]      # equal time slices
    for i in range(n):
        bx0 = int(x_of(edges[i]))
        bx1 = int(x_of(edges[i + 1]))
        add_rect(slide, bx0, plot_t, max(1, bx1 - bx0), plot_h,
                 fill=(Palette.GREY_100 if i % 2 == 0 else Palette.WHITE))
    # highlighted stage: a stronger grey band so the eye lands on the morale trough
    hl_x0 = int(x_of(edges[highlight]))
    hl_x1 = int(x_of(edges[highlight + 1]))
    add_rect(slide, hl_x0, plot_t, max(1, hl_x1 - hl_x0), plot_h,
             fill=Palette.GREY_200)

    # ── faint baseline + left axis rule (the quiet frame) ─────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # ── stage boundary rules + stage-label strip along the top ────────────────
    strip_h = int(Inches(0.26))
    for i in range(1, n):                      # interior boundaries only
        bx = int(x_of(edges[i]))
        add_rect(slide, int(bx - Pt(0.6)), plot_t, Pt(1.2), plot_h,
                 fill=Palette.GREY_400)
    for i in range(n):
        label, sub, _, _ = stages[i]
        cx0 = int(x_of(edges[i]))
        cw = int(x_of(edges[i + 1])) - cx0
        is_msg = (i == highlight)
        add_text(slide, cx0, int(plot_t - Inches(0.36)), cw, strip_h, label,
                 size=11.5, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── the morale curve: a single ACCENT polyline over the bands ─────────────
    nodes = [(s[2], s[3]) for s in stages]     # (centre-time, morale) per stage
    ts = [i / (samples - 1) for i in range(samples)]
    # leave a little vertical breathing room so the crest/trough never touch the frame
    pts = [(x_of(t), y_of(0.04 + 0.92 * _morale(t, nodes))) for t in ts]
    for j in range(len(pts) - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, Pt(3.0), Palette.ACCENT)

    # ── on-curve markers + per-stage value labels ─────────────────────────────
    # labels alternate above/below the curve so neighbouring nodes never collide
    for i, (label, sub, ct, mv) in enumerate(stages):
        is_msg = (i == highlight)
        px = x_of(ct)
        py = y_of(0.04 + 0.92 * mv)
        node_color = Palette.ACCENT if is_msg else Palette.NAVY
        mk = int(Inches(0.17)) if is_msg else int(Inches(0.12))
        add_rect(slide, int(px - mk / 2), int(py - mk / 2), mk, mk,
                 fill=node_color, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)
        # English sub-label tucked beside the marker, above for high nodes / below for low
        chip_w = int(Inches(1.7))
        lx = int(min(max(px - chip_w / 2, plot_l), plot_r - chip_w))
        if mv >= 0.5:                          # high node → label sits above the marker
            ly = int(max(py - Inches(0.42), plot_t))
            anchor = MSO_ANCHOR.BOTTOM
        else:                                  # low node → label sits below the marker
            ly = int(min(py + Inches(0.14), plot_b - Inches(0.26)))
            anchor = MSO_ANCHOR.TOP
        add_text(slide, lx, ly, chip_w, Inches(0.24), sub,
                 size=9.5, bold=is_msg,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=anchor)

    # curve label floats in the open upper-left headroom (the curve starts mid-height and
    # dips away to the right, leaving the top-left corner clear)
    add_text(slide, int(plot_l + Inches(0.06)), int(plot_t + Inches(0.02)),
             int(Inches(1.9)), Inches(0.26), curve_label, size=10.5,
             bold=True, color=Palette.ACCENT, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: time since the change, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: morale / performance, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [s[0] for s in stages]
        cols = [(Palette.ACCENT if i == highlight else muted[i % len(muted)])
                for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "구성원의 사기는 변화 직후 우울·침체기에 바닥을 치므로 이 구간을 적극 관리해야 전환에 성공한다",
                     kicker="변화 곡선 (Kübler-Ross)", source="출처: 예시 데이터 · Kübler-Ross Change Curve")
    # (단계, 영문 보조 라벨, 정점 시점 0~1, 사기 0~1) — 5단계 시간축, 충격→통합
    stages = [
        ("충격 · 부정", "Shock / Denial", 0.07, 0.62),
        ("분노 · 저항", "Anger", 0.30, 0.40),
        ("우울 · 침체", "Depression", 0.52, 0.12),
        ("수용", "Acceptance", 0.76, 0.55),
        ("통합 · 정착", "Integration", 0.95, 0.86),
    ]
    add_change_curve(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.25),
                     stages, highlight=2)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "사람은 변화에 즉시 적응하지 못하고 부정·분노를 거쳐 우울·침체기에서 사기가 최저로 떨어진다. "
                "이 바닥 구간을 방치하면 전환이 좌초하므로, 솔직한 소통과 작은 성공으로 수용·정착을 앞당겨라.")
