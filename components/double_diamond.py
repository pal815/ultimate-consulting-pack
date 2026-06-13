"""더블 다이아몬드 (디자인 의회 Design Council) — divergent/convergent thinking across two diamonds.

The Design Council's Double Diamond reads left→right along a project timeline: TWO rhombus
outlines sit side by side on a shared centre line. Diamond 1 is the PROBLEM space —
Discover (diverge, fan out to explore) then Define (converge, narrow to the brief);
Diamond 2 is the SOLUTION space — Develop (diverge, generate options) then Deliver
(converge, narrow to what ships). The width of each diamond at any point is the breadth
of thinking, so the two "open then close" silhouettes carry the whole message. The second
diamond (Develop→Deliver) is the build phase and is the ACCENT highlight; the first is
muted navy/grey (data-ink discipline). python-pptx has no polyline primitive, so each
diamond outline is four thin rotated rectangles (the library connector idiom).
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)


def _edge(slide, x1, y1, x2, y2, thick, color):
    """One diamond edge from (x1,y1) to (x2,y2) as a thin rotated rectangle (the
    library's connector idiom, since python-pptx has no polyline primitive)."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


# The four canonical phases, grouped into the two diamonds. Each tuple is
# (phase label, mode label, mode∈{diverge,converge}). Diamond 1 = problem, Diamond 2 = solution.
_PHASES = [
    ("Discover", "발산", "diverge"),     # diamond 1 left  — explore the problem
    ("Define",   "수렴", "converge"),    # diamond 1 right — frame the brief
    ("Develop",  "발산", "diverge"),     # diamond 2 left  — generate solutions
    ("Deliver",  "수렴", "converge"),    # diamond 2 right — ship what works
]

# Korean sub-captions for each phase (the "what happens here" line under the label).
_SUBS = ["문제를 넓게 탐색", "핵심 문제로 좁힘", "해법을 폭넓게 생성", "실행안으로 좁힘"]

# The two diamond band titles (problem space / solution space).
_BANDS = ["문제 정의", "해결안 개발"]


def add_double_diamond(slide, left, top, width, height, phases=None, subs=None,
                       bands=None, colors=None, highlight=1,
                       timeline_label="프로젝트 진행 →"):
    """Draw the Double Diamond inside the (left, top, width, height) box.

    phases: list of (phase_label, mode_label, mode) of length 4 — Discover→Deliver.
        ``mode`` is "diverge" (the diamond widens) or "converge" (it narrows); the four
        phases pair into two diamonds (problem, then solution).
    subs: optional list[str] of 4 one-line captions shown under each phase label.
    bands: optional list[str] of 2 titles for the two diamonds (problem / solution).
    highlight: index of the DIAMOND drawn in ACCENT (0=problem, 1=solution — the build
        phase, the default message); the other diamond is muted navy/grey.

    The two rhombus outlines share a centre line and meet at the mid waist; each diamond's
    silhouette (open at the diverge phase, closed at the converge phase) is the message,
    so phase labels sit inside each half and a left→right timeline runs underneath.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    phases = phases or _PHASES
    subs = subs or _SUBS
    bands = bands or _BANDS

    # ── layout bands: band titles on top, the diamonds in the middle, phase labels +
    #    a timeline underneath. Reserve fixed strips so the diamonds never collide. ──
    band_h = int(Inches(0.30))                     # problem/solution titles over each diamond
    label_h = int(Inches(0.78))                    # phase label + sub-caption strip below
    axis_h = int(Inches(0.34))                     # timeline arrow foot
    pad_x = int(Inches(0.10))                       # tiny side breathing room

    dia_top = top + band_h + int(Inches(0.06))
    dia_bot = top + height - axis_h - label_h
    cy = int((dia_top + dia_bot) / 2.0)             # shared horizontal centre line
    half_h = int((dia_bot - dia_top) / 2.0)         # vertical reach of each diamond apex

    plot_l = left + pad_x
    plot_r = left + width - pad_x
    plot_w = plot_r - plot_l

    # Two diamonds tile the width. Each diamond owns half the span; its four corners are
    # left-tip, top-apex, right-tip, bottom-apex. Adjacent diamonds share the waist point
    # (right tip of #1 == left tip of #2) so the silhouette reads as one continuous flow.
    gap = int(plot_w * 0.012)                        # hairline gap at the shared waist
    dia_w = (plot_w - gap) / 2.0
    x_left1 = plot_l
    x_mid1 = plot_l + dia_w / 2.0
    x_waist = plot_l + dia_w
    x_mid2 = x_waist + gap + dia_w / 2.0
    x_right2 = plot_r

    def color_of(i):
        return Palette.ACCENT if i == highlight else Palette.NAVY

    # corner sets for the two diamonds: (left_tip_x, apex_x, right_tip_x)
    diamonds = [
        (x_left1, x_mid1, x_waist),                  # diamond 0 — problem
        (x_waist + gap, x_mid2, x_right2),           # diamond 1 — solution
    ]

    # ── faint shared centre line spanning both diamonds (the timeline spine) ──
    add_rect(slide, plot_l, int(cy - Pt(0.6)), plot_w, Pt(1.2), fill=Palette.GREY_200)

    # ── each diamond: a tinted fill (very light) under four stroked edges ─────
    # Draw fills first (back), then all edges on top so outlines are never hidden.
    for i, (xl, xa, xr) in enumerate(diamonds):
        is_msg = (i == highlight)
        fill = Palette.GREY_100 if not is_msg else Palette.GREY_100
        # rhombus fill via the native DIAMOND autoshape, sized to its bounding box.
        bb_l = int(xl)
        bb_w = int(xr - xl)
        bb_t = int(cy - half_h)
        bb_h = int(half_h * 2)
        add_rect(slide, bb_l, bb_t, bb_w, bb_h, fill=fill, shape=MSO_SHAPE.DIAMOND)

    for i, (xl, xa, xr) in enumerate(diamonds):
        is_msg = (i == highlight)
        col = color_of(i)
        thick = Pt(2.6) if is_msg else Pt(1.8)
        top_y = int(cy - half_h)
        bot_y = int(cy + half_h)
        # four edges: L→top, top→R, R→bottom, bottom→L
        _edge(slide, int(xl), cy, int(xa), top_y, thick, col)
        _edge(slide, int(xa), top_y, int(xr), cy, thick, col)
        _edge(slide, int(xr), cy, int(xa), bot_y, thick, col)
        _edge(slide, int(xa), bot_y, int(xl), cy, thick, col)

    # ── band titles over each diamond (problem space / solution space) ────────
    for i, (xl, xa, xr) in enumerate(diamonds):
        is_msg = (i == highlight)
        add_text(slide, int(xl), top, int(xr - xl), band_h,
                 bands[i] if i < len(bands) else "", size=11.5, bold=True,
                 color=Palette.ACCENT if is_msg else Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── waist divider: a faint vertical guide where the two diamonds meet ─────
    add_rect(slide, int(x_waist + gap / 2 - Pt(0.6)), int(cy - half_h),
             Pt(1.2), int(half_h * 2), fill=Palette.GREY_200)

    # ── diverge / converge mode tags inside each half, near the apex ──────────
    # Each phase occupies one half of its diamond. The label sits in the half;
    # an arrow glyph hints the widening (diverge) or narrowing (converge) motion.
    phase_centers = [
        (x_left1 + x_mid1) / 2.0,                    # Discover (diamond 0 left half)
        (x_mid1 + x_waist) / 2.0,                    # Define   (diamond 0 right half)
        (diamonds[1][0] + x_mid2) / 2.0,             # Develop  (diamond 1 left half)
        (x_mid2 + x_right2) / 2.0,                    # Deliver  (diamond 1 right half)
    ]
    for k, (pl, mode_lbl, mode) in enumerate(phases):
        pcx = phase_centers[k]
        di = 0 if k < 2 else 1
        is_msg = (di == highlight)
        glyph_col = Palette.ACCENT if is_msg else Palette.GREY_400
        # mode glyph: a right-pointing chevron on the centre line. The whole framework
        # flows left→right along the timeline, so every phase's chevron points forward;
        # the diamond silhouette itself (open at diverge, closed at converge) carries the
        # widen/narrow meaning, and the 발산/수렴 label names it.
        gw = int(Inches(0.15))
        add_rect(slide, int(pcx - gw / 2), int(cy - gw / 2), gw, gw,
                 fill=glyph_col, shape=MSO_SHAPE.CHEVRON)
        # mode label just below the centre line, inside the diamond
        add_text(slide, int(pcx - Inches(0.7)), int(cy + Inches(0.08)),
                 int(Inches(1.4)), int(Inches(0.24)), mode_lbl, size=9, bold=True,
                 color=Palette.ACCENT if is_msg else Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── phase labels + sub-captions, in the strip below the diamonds ──────────
    labels_y = dia_bot + int(Inches(0.06))
    for k, (pl, mode_lbl, mode) in enumerate(phases):
        pcx = phase_centers[k]
        di = 0 if k < 2 else 1
        is_msg = (di == highlight)
        chip_w = int(Inches(1.9))
        lx = int(min(max(pcx - chip_w / 2.0, plot_l - Inches(0.1)),
                     plot_r - chip_w + Inches(0.1)))
        # phase tick dropping from the apex strip to the label
        add_rect(slide, int(pcx - Pt(0.6)), int(dia_bot), Pt(1.2),
                 int(labels_y - dia_bot), fill=Palette.GREY_200)
        add_text(slide, lx, labels_y, chip_w, int(Inches(0.26)), pl,
                 size=12.5, bold=True,
                 color=Palette.ACCENT if is_msg else Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        sub = subs[k] if k < len(subs) else ""
        add_text(slide, lx, int(labels_y + Inches(0.26)), chip_w,
                 int(Inches(0.40)), sub, size=9, bold=False,
                 color=Palette.ACCENT if is_msg else Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── timeline arrow along the foot (left→right project progression) ────────
    axis_y = top + height - axis_h
    rule_cy = int(axis_y + axis_h / 2.0)
    add_rect(slide, plot_l, int(rule_cy - Pt(0.9)), int(plot_w - Inches(0.18)),
             Pt(1.8), fill=Palette.GREY_400)
    # arrowhead at the right end
    ah = int(Inches(0.16))
    add_rect(slide, int(plot_r - Inches(0.18)), int(rule_cy - ah / 2), ah, ah,
             fill=Palette.GREY_400, shape=MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
    add_text(slide, plot_l, int(axis_y), int(plot_w - Inches(0.24)), axis_h,
             timeline_label, size=9.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "문제를 충분히 발산·정의한 뒤 해결안 개발에 집중해야 헛된 개발을 막는다",
                     kicker="더블 다이아몬드", source="출처: 예시 데이터 · Design Council Double Diamond")
    phases = [
        ("Discover", "발산", "diverge"),
        ("Define",   "수렴", "converge"),
        ("Develop",  "발산", "diverge"),
        ("Deliver",  "수렴", "converge"),
    ]
    add_double_diamond(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                       phases,
                       subs=["사용자 조사로 문제 폭넓게 탐색", "핵심 문제·브리프로 좁힘",
                             "프로토타입으로 해법 다수 생성", "검증된 안만 출시"],
                       bands=["문제 정의 (Problem)", "해결안 개발 (Solution)"],
                       highlight=1)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "첫 다이아몬드에서 올바른 문제를 정의하지 못하면 두 번째 다이아몬드의 "
                "개발 노력이 낭비된다. 발산-수렴을 두 번 반복해 '맞는 문제'와 "
                "'맞는 해법'을 차례로 확정하라.")
