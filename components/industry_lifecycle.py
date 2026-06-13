"""Industry lifecycle — the S-shaped sales curve across 도입·성장·성숙·쇠퇴 over time.

The classic product/industry life-cycle: cumulative-market sales trace an S-then-rolloff
curve across four phases on a shared time x sales plane. Sales crawl in 도입(introduction),
inflect upward through 성장(growth), flatten at a plateau in 성숙(maturity), then ease down
in 쇠퇴(decline). The four phases are read as faint vertical bands with a label strip along
the top and dashed boundary rules dropped at each transition; the curve itself carries the
message in ACCENT while the bands/axes recede to navy/grey (data-ink discipline). python-pptx
has no curve primitive, so the line is a dense polyline of thin rotated rectangles (the
library connector idiom) and the band fills are plain rectangles behind it.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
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


def _scurve(t):
    """Industry life-cycle sales level in [0,1] for time t in [0,1].

    A logistic rise to a maturity plateau, then a gentle decline — the canonical
    도입→성장→성숙→쇠퇴 profile. Tuned so the inflection lands in 성장 and the
    plateau crest sits inside 성숙 before easing off in 쇠퇴.
    """
    growth = 1.0 / (1.0 + math.exp(-11.0 * (t - 0.42)))   # logistic S up to the plateau
    decline = 1.0 / (1.0 + math.exp(-16.0 * (t - 0.86)))  # late roll-off
    return growth * (1.0 - 0.30 * decline)


# Default four phases: (label, sub) ordered 도입→쇠퇴, with equal time slices.
_PHASES = [
    ("도입", "Introduction"),
    ("성장", "Growth"),
    ("성숙", "Maturity"),
    ("쇠퇴", "Decline"),
]


def add_industry_lifecycle(slide, left, top, width, height, phases=None,
                           highlight=1, samples=72, colors=None,
                           x_label="시간", y_label="매출",
                           curve_label="매출 곡선", legend=False):
    """Draw the industry life-cycle S-curve inside the (left, top, width, height) box.

    phases: list of (label, sub) — the four life-cycle stages, left→right, tiling the
        time axis in equal slices (defaults to 도입/성장/성숙/쇠퇴). The phase the eye
        should land on is `highlight`.
    highlight: index of the phase shaded in an ACCENT-tinted band with an ACCENT label;
        the rest mute to grey (the curve is always ACCENT — it carries the message).
    samples: polyline resolution for the curve.

    The sales curve is a single ACCENT polyline; phase boundaries are dashed-look grey
    rules with stage labels in a strip along the top, and the highlighted stage sits on
    a faint teal band so the reader sees which phase the story is in.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    phases = phases or _PHASES
    n = max(1, len(phases))

    # muted band tints for the non-message phases: greys only, never ACCENT — teal is
    # reserved for the single highlighted phase + the curve so they read apart.
    muted = colors or [Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
                       Palette.NAVY, Palette.GREY_600]

    # ── plot box: left gutter for the y-axis caption, foot for the x-axis, head for
    #    the phase-label strip so the tallest crest never clips into it ──
    pad_l = int(Inches(0.42))                 # gutter for rotated y-axis label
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

    # ── phase bands behind everything: faint alternating greys so the four slices
    #    read apart; the highlighted stage gets a slightly stronger band on top ──
    edges = [i / n for i in range(n + 1)]      # equal time slices
    for i in range(n):
        bx0 = int(x_of(edges[i]))
        bx1 = int(x_of(edges[i + 1]))
        add_rect(slide, bx0, plot_t, max(1, bx1 - bx0), plot_h,
                 fill=(Palette.GREY_100 if i % 2 == 0 else Palette.WHITE))
    # highlighted phase: a stronger grey band so the eye lands on the story stage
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
                 size=12, bold=True,
                 color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── the sales curve: a single ACCENT polyline over the bands ──────────────
    ts = [i / (samples - 1) for i in range(samples)]
    vmax = max(_scurve(t) for t in ts) or 1.0
    pts = [(x_of(t), y_of(min(1.0, _scurve(t) / vmax * 0.94))) for t in ts]
    for j in range(len(pts) - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, Pt(3.0), Palette.ACCENT)

    # curve label sits in the open headroom above the 성장 rise, left of the curve so
    # it never overlaps the line (the rise sweeps up-right, leaving the upper-left clear)
    cj = int(samples * 0.42)
    cx, cy = pts[cj]
    chip_w = int(Inches(1.7))
    lx = int(min(max(cx - chip_w - Inches(0.06), plot_l), plot_r - chip_w))
    ly = int(max(cy - Inches(0.70), plot_t + Inches(0.04)))
    add_text(slide, lx, ly, chip_w, Inches(0.26), curve_label, size=10.5,
             bold=True, color=Palette.ACCENT, align=PP_ALIGN.RIGHT,
             anchor=MSO_ANCHOR.BOTTOM)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: time, centered under the baseline
    add_text(slide, plot_l, int(plot_b + Pt(4)), plot_w, Inches(0.3), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: sales, rotated up the left gutter. The box is built WIDE (the dimension
    # that becomes the vertical extent after rotate 270°) and SHORT (becomes the line
    # width), so the 2-glyph CJK label sits on one clean line instead of wrapping and
    # overprinting itself. Centered on the gutter so it reads as a single vertical '매출'.
    cap_w = int(Inches(1.2))                  # → vertical extent after rotation
    cap_h = int(Inches(0.5))                  # → line width after rotation (room for 2 글자)
    gutter_cx = left + pad_l // 2             # middle of the left gutter
    cap_cy = plot_t + plot_h // 2             # vertical center of the plot
    ycap = add_text(slide, int(gutter_cx - cap_w / 2), int(cap_cy - cap_h / 2),
                    cap_w, cap_h, y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.text_frame.word_wrap = False         # keep '매출' on one line
    ycap.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    ycap.rotation = 270

    if legend:
        names = [p[0] for p in phases]
        cols = [(Palette.ACCENT if i == highlight else muted[i % len(muted)])
                for i in range(n)]
        add_legend(slide, plot_l, int(top + height + Inches(0.10)), names, cols)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "주력 제품이 성숙기에 진입해 매출 성장률이 둔화되므로 차세대 성장축을 지금 준비해야 한다",
                     kicker="산업 수명주기", source="출처: 예시 데이터 · 4단계 제품 수명주기")
    # (단계, 영문 보조 라벨) — 도입→성장→성숙→쇠퇴
    phases = [
        ("도입", "Introduction"),
        ("성장", "Growth"),
        ("성숙", "Maturity"),
        ("쇠퇴", "Decline"),
    ]
    add_industry_lifecycle(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.25),
                           phases, highlight=2)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "주력 제품군 매출이 성숙기 정점에 도달해 성장률이 둔화되고 있다. "
                "쇠퇴기 진입 전에 신제품·신시장으로 다음 성장 곡선을 준비하라.")
