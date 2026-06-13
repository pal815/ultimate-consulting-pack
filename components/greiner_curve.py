"""Greiner 성장곡선 — a stepped ascending growth curve through 6 phases, each closed by a crisis.

Greiner's Growth model plots organization size (Y) against organization age (X): a company climbs
through six evolution phases (창의성·지시·위임·조정·협력·제휴 중심 성장) and each calm growth period ends in a
named management crisis at the inflection — 리더십·자율성·통제·관료주의·성장 위기 — that must be resolved before
the next phase begins. The curve is read as a rising staircase of growth segments separated by flatter
crisis kinks; the line carries the message in ACCENT while phase bands, axes and labels recede to
navy/grey (data-ink discipline). python-pptx has no curve primitive, so the line is a dense polyline of
thin rotated rectangles (the library connector idiom) and the phase bands are plain rectangles behind it.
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


def _phase_rise(u):
    """One phase's growth profile for local time u in [0,1], returning a 0..1 climb.

    Each evolution phase is calm, steady growth that decelerates into a plateau as the
    crisis approaches — an ease-out S so the curve flattens just before each kink, which is
    exactly where the crisis label sits. Smoothstep keeps both ends tangent-flat so segment
    hand-offs read as one continuous staircase rather than saw-teeth.
    """
    u = max(0.0, min(1.0, u))
    return u * u * (3.0 - 2.0 * u)


# Default Greiner profile: 6 evolution phases, each closed by a crisis (the 5 interior kinks).
# Each phase: (phase label, "growth through ···" sub) ; each crisis: the crisis name at the kink.
# size_lo/size_hi give the curve's height (0..1) at the phase start and at its crisis plateau —
# a rising staircase where every phase ends a little higher than the last.
_PHASES = [
    ("1단계", "창의성에 의한 성장"),
    ("2단계", "지시에 의한 성장"),
    ("3단계", "위임에 의한 성장"),
    ("4단계", "조정에 의한 성장"),
    ("5단계", "협력에 의한 성장"),
    ("6단계", "제휴에 의한 성장"),
]
_CRISES = ["리더십 위기", "자율성 위기", "통제 위기", "관료주의 위기", "성장 위기"]

# Per-phase curve heights (0..1): the climb each phase makes, start→crisis plateau. Monotonic
# staircase so the whole curve ascends; later phases sit higher and the steps gently compress.
_LEVELS = [(0.06, 0.26), (0.26, 0.44), (0.44, 0.60), (0.60, 0.74),
           (0.74, 0.86), (0.86, 0.97)]


def add_greiner_curve(slide, left, top, width, height, phases=None, crises=None,
                      levels=None, highlight=2, samples=22, colors=None,
                      x_label="조직의 나이 (Age)", y_label="조직의 규모 (Size)",
                      legend=False):
    """Draw the Greiner growth curve inside the (left, top, width, height) box.

    phases: list of (label, sub) — the six evolution phases left→right (defaults to
        1~6단계 with the canonical "···에 의한 성장" themes), tiling the age axis in equal slices.
    crises: list of crisis names dropped at each interior phase boundary (5 by default:
        리더십/자율성/통제/관료주의/성장 위기) — the inflection where each phase's growth stalls.
    levels: list of (start, crisis) heights 0..1 per phase — the rising staircase the curve climbs.
    highlight: index of the phase the eye should land on; it gets an ACCENT-tinted band and an
        ACCENT label, the rest mute to grey (the curve is always ACCENT — it carries the message).
    samples: polyline resolution per phase segment.

    The curve is a single ACCENT staircase: each phase rises and eases into a plateau, then a
    crisis kink (a diamond marker + a navy "···위기" chip) marks the inflection before the next
    phase steps up higher. Phase boundaries are faint grey rules with a stage-label strip on top.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    phases = phases or _PHASES
    crises = crises if crises is not None else _CRISES
    levels = levels or _LEVELS
    n = max(1, len(phases))

    # ── plot box: left gutter for the y-axis caption, foot for the x-axis, head for the
    #    phase-label strip + crisis chips so the tallest crest never clips into them ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_b = int(Inches(0.42))                 # foot band for axis + x label
    pad_t = int(Inches(0.40))                 # headroom: phase-label strip + crest gap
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

    # ── phase bands behind everything: faint alternating greys so the six slices read
    #    apart; the highlighted phase gets a slightly stronger band on top ──
    edges = [i / n for i in range(n + 1)]      # equal age slices
    for i in range(n):
        bx0 = int(x_of(edges[i]))
        bx1 = int(x_of(edges[i + 1]))
        add_rect(slide, bx0, plot_t, max(1, bx1 - bx0), plot_h,
                 fill=(Palette.GREY_100 if i % 2 == 0 else Palette.WHITE))
    if 0 <= highlight < n:                      # stronger grey band on the story phase
        hl_x0 = int(x_of(edges[highlight]))
        hl_x1 = int(x_of(edges[highlight + 1]))
        add_rect(slide, hl_x0, plot_t, max(1, hl_x1 - hl_x0), plot_h,
                 fill=Palette.GREY_200)

    # ── faint baseline + left axis rule (the quiet frame) ─────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # ── phase boundary rules + stage-label strip along the top ────────────────
    strip_h = int(Inches(0.26))
    for i in range(1, n):                      # interior boundaries only
        bx = int(x_of(edges[i]))
        add_rect(slide, int(bx - Pt(0.6)), plot_t, Pt(1.2), plot_h,
                 fill=Palette.GREY_400)
    for i in range(n):
        label, sub = phases[i]
        cx0 = int(x_of(edges[i]))
        cw = int(x_of(edges[i + 1])) - cx0
        is_msg = (i == highlight)
        add_text(slide, cx0, int(plot_t - Inches(0.36)), cw, strip_h, label,
                 size=11.5, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── build the staircase polyline: each phase eases up from its start level to its
    #    crisis plateau within its age slice; segments chain into one continuous climb ──
    ts, vs = [], []
    for i in range(n):
        lo, hi = levels[i] if i < len(levels) else levels[-1]
        for k in range(samples):
            u = k / (samples - 1)
            t = edges[i] + (edges[i + 1] - edges[i]) * u
            ts.append(t)
            vs.append(lo + (hi - lo) * _phase_rise(u))
    pts = [(x_of(t), y_of(min(1.0, v))) for t, v in zip(ts, vs)]
    for j in range(len(pts) - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, Pt(3.0), Palette.ACCENT)

    # ── crisis markers + chips at each interior phase boundary (the inflection kinks) ──
    # The crisis sits where a phase's growth has plateaued — at the boundary's curve height,
    # which is that phase's crisis level. A small diamond + a navy chip name the crisis.
    for i in range(1, n):
        if i - 1 >= len(crises):
            break
        crisis = crises[i - 1]
        bx = x_of(edges[i])
        lo, hi = levels[i - 1] if i - 1 < len(levels) else levels[-1]
        by = y_of(min(1.0, hi))
        mk = int(Inches(0.15))
        add_rect(slide, int(bx - mk / 2), int(by - mk / 2), mk, mk,
                 fill=Palette.NAVY, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.DIAMOND)
        # chip floats just above-left of the kink so it never sits on the rising line
        chip_w = int(Inches(1.55))
        lx = int(min(max(bx - chip_w + Inches(0.10), plot_l), plot_r - chip_w))
        ly = int(max(by - Inches(0.34), plot_t - Inches(0.04)))
        add_text(slide, lx, ly, chip_w, Inches(0.24), crisis, size=9.5, bold=True,
                 color=Palette.NAVY, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)

    # ── on-curve phase theme labels: the "···에 의한 성장" sub sits along each rising
    #    segment, low in its slice so it tracks the curve without crossing the crisis chips ──
    for i in range(n):
        label, sub = phases[i]
        is_msg = (i == highlight)
        cx0 = int(x_of(edges[i]))
        cw = int(x_of(edges[i + 1])) - cx0
        add_text(slide, cx0, int(plot_b - Inches(0.30)), cw, Inches(0.26), sub,
                 size=8.5, bold=is_msg,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: age, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: size, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    if legend:
        names = [p[0] for p in phases]
        cols = [(Palette.ACCENT if i == highlight else Palette.GREY_400)
                for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "조직이 커질수록 각 성장단계는 고유한 관리 위기로 끝나므로, 다음 단계 전에 위기를 선제적으로 해소해야 한다",
                     kicker="Greiner 성장곡선", source="출처: 예시 데이터 · Greiner Growth Model (6단계·5위기)")
    # (단계, "···에 의한 성장" 테마) — 6개 진화 단계
    phases = [
        ("1단계", "창의성에 의한 성장"),
        ("2단계", "지시에 의한 성장"),
        ("3단계", "위임에 의한 성장"),
        ("4단계", "조정에 의한 성장"),
        ("5단계", "협력에 의한 성장"),
        ("6단계", "제휴에 의한 성장"),
    ]
    crises = ["리더십 위기", "자율성 위기", "통제 위기", "관료주의 위기", "성장 위기"]
    add_greiner_curve(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                      phases, crises, highlight=2)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.3),
                "위임에 의한 성장 국면의 끝에서 본사 통제력이 약해지는 '통제 위기'가 닥친다. "
                "공식 조정·관리 체계를 미리 갖춰 다음 성장 단계로의 전환을 준비하라.")
