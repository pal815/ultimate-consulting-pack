"""기술수용주기(캐즘) — the bell curve of adopter segments split by Moore's chasm.

Rogers' diffusion-of-innovations frame: the population of adopters is a normal (bell) curve
sliced into five segments by their standard-deviation shares — 혁신가(Innovators, 2.5%),
선각수용자(Early Adopters, 13.5%), 전기다수(Early Majority, 34%), 후기다수(Late Majority, 34%),
지각수용자(Laggards, 16%). Moore's insight is the CHASM: a deep adoption gap between the
early market (innovators + early adopters) and the mainstream market (the majorities) that
most new technologies fall into and fail to cross. The curve is read as one bell sliced into
five vertical bands, with a visible break in the curve at the early-adopter / early-majority
boundary where the chasm sits — that gap carries the message in ACCENT, while bands, axes and
labels recede to navy/grey (data-ink discipline). python-pptx has no curve primitive, so the
line is a dense polyline of thin rotated rectangles (the library connector idiom) and the band
fills are plain rectangles behind it.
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


def _bell(z):
    """Standard-normal density (unnormalized) at z standard deviations from the mean.

    A plain Gaussian e^(-z²/2); the curve is plotted in z-space so the five adopter
    segments fall on their canonical standard-deviation cut points and the bell reads as
    the textbook diffusion-of-innovations distribution.
    """
    return math.exp(-0.5 * z * z)


# Default five adopter segments ordered left→right along the bell, each with its canonical
# population share and the standard-deviation band it occupies on a z axis.
# (label, sub, share, z_lo, z_hi) — shares are the textbook 2.5 / 13.5 / 34 / 34 / 16.
_SEGMENTS = [
    ("혁신가",   "Innovators",     "2.5%",  -3.0, -2.0),
    ("선각수용자", "Early Adopters", "13.5%", -2.0, -1.0),
    ("전기다수",  "Early Majority", "34%",   -1.0,  0.0),
    ("후기다수",  "Late Majority",  "34%",    0.0,  1.0),
    ("지각수용자", "Laggards",       "16%",    1.0,  3.0),
]

# The chasm sits between 선각수용자 and 전기다수 — i.e. after segment index 1 (0-based).
_CHASM_AFTER = 1


def add_adoption_chasm(slide, left, top, width, height, segments=None,
                       chasm_after=_CHASM_AFTER, samples=120,
                       x_label="시간 (수용 순서)", y_label="수용자 비율",
                       chasm_label="캐즘", chasm_sub="CHASM"):
    """Draw the technology-adoption bell curve with Moore's chasm inside the box.

    segments: list of (label, sub, share, z_lo, z_hi) — the five adopter groups left→right,
        each tiling a standard-deviation band of the bell (defaults to the canonical
        혁신가/선각수용자/전기다수/후기다수/지각수용자 at 2.5/13.5/34/34/16%).
    chasm_after: index of the segment AFTER which the chasm gap is cut (default 1 = between
        선각수용자 and 전기다수, the early-market / mainstream-market divide Moore named).

    The bell is a single polyline split into two arcs at the chasm so a visible gap opens in
    the curve at that boundary; both arcs are navy (the quiet structural shape), and the chasm
    gap is the sole ACCENT element — a teal band, a teal boundary rule and a "캐즘 (CHASM)" chip
    — so the partner's eye lands on the defining feature of the framework.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    segments = segments or _SEGMENTS
    n = max(1, len(segments))

    # ── plot box: left gutter for the rotated y-axis caption, foot for the x-axis, head for
    #    the segment-label strip + the chasm chip so the crest never clips into them ──
    pad_l = int(Inches(0.30))                 # gutter for rotated y-axis label
    pad_b = int(Inches(0.70))                 # foot band: axis + two-line segment captions
    pad_t = int(Inches(0.46))                 # headroom: chasm chip + crest gap
    plot_l = left + pad_l
    plot_r = left + width
    plot_w = plot_r - plot_l
    plot_t = top + pad_t
    plot_b = top + height - pad_b
    plot_h = plot_b - plot_t

    # segment boundaries in z, then mapped to 0..1 of the plot width so band widths are
    # proportional to each group's standard-deviation span (the textbook bell slicing).
    z_lo = segments[0][3]
    z_hi = segments[-1][4]
    z_span = (z_hi - z_lo) or 1.0
    edges_z = [segments[0][3]] + [s[4] for s in segments]      # n+1 cut points in z
    edges = [(z - z_lo) / z_span for z in edges_z]             # → 0..1 fractions

    def x_of(t):                               # t in 0..1 of plot width
        return plot_l + plot_w * t

    def x_of_z(z):
        return x_of((z - z_lo) / z_span)

    def y_of(v):                               # v in 0..1 of plot height
        return plot_b - plot_h * v

    # the chasm boundary in z / fraction (the cut between early market and mainstream)
    ci = max(0, min(n - 2, chasm_after))       # interior boundary index
    chasm_z = segments[ci][4]
    chasm_t = (chasm_z - z_lo) / z_span

    # ── segment bands behind everything: faint alternating greys so the five slices read
    #    apart; the two early-market bands sit a touch lighter than the mainstream so the
    #    chasm visibly divides "left of chasm" from "right of chasm" ──
    for i in range(n):
        bx0 = int(x_of(edges[i]))
        bx1 = int(x_of(edges[i + 1]))
        add_rect(slide, bx0, plot_t, max(1, bx1 - bx0), plot_h,
                 fill=(Palette.GREY_100 if i % 2 == 0 else Palette.WHITE))

    # ── faint baseline + left axis rule (the quiet frame) ─────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # ── segment boundary rules + label strip along the top ────────────────────
    strip_h = int(Inches(0.24))
    for i in range(1, n):                      # interior boundaries only
        bx = int(x_of(edges[i]))
        # the chasm boundary is drawn later in ACCENT; the rest are faint grey rules
        if i - 1 == ci:
            continue
        add_rect(slide, int(bx - Pt(0.5)), plot_t, Pt(1.0), plot_h,
                 fill=Palette.GREY_400)
    for i in range(n):
        label, sub = segments[i][0], segments[i][1]
        cx0 = int(x_of(edges[i]))
        cw = int(x_of(edges[i + 1])) - cx0
        add_text(slide, cx0, int(plot_t - Inches(0.40)), cw, strip_h, label,
                 size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── the bell curve: one polyline split into two navy arcs at the chasm so a visible
    #    gap opens in the curve exactly at the early-market / mainstream boundary ──
    gap_z = 0.26                               # half-width of the curve break, in z units
    ts = [z_lo + (z_hi - z_lo) * (i / (samples - 1)) for i in range(samples)]
    vmax = _bell(0.0)                          # crest height for normalization
    pts = [(x_of_z(z), y_of(_bell(z) / vmax * 0.94), z) for z in ts]
    for j in range(len(pts) - 1):
        x1, y1, za = pts[j]
        x2, y2, zb = pts[j + 1]
        # skip the short span straddling the chasm so the two arcs read as separated
        if (za < chasm_z + gap_z) and (zb > chasm_z - gap_z) and \
           (abs(za - chasm_z) < gap_z or abs(zb - chasm_z) < gap_z):
            continue
        _connector(slide, x1, y1, x2, y2, Pt(3.0), Palette.NAVY)

    # ── the chasm: the single ACCENT feature. A teal vertical band straddling the gap, a
    #    teal boundary rule, and a "캐즘 (CHASM)" chip in the open headroom above the dip ──
    band_half = int(plot_w * (gap_z / z_span)) # band hugs the curve break width
    cx = int(x_of_z(chasm_z))
    add_rect(slide, cx - band_half, plot_t, max(2, band_half * 2), plot_h,
             fill=Palette.GREY_200)

    # chasm chip geometry — pinned in the open headroom above the gap (two stacked lines,
    # Korean takeaway over the English term). Defined up front so the ACCENT rule can start
    # just below it and never strike through the text.
    chip_ko_h = int(Inches(0.26))
    chip_en_h = int(Inches(0.20))
    chip_t = int(plot_t - Inches(0.04))
    chip_bottom = chip_t + chip_ko_h + chip_en_h

    # the bright ACCENT boundary rule starts just BELOW the chasm chip so the line never
    # crosses the "캐즘 (CHASM)" text, then runs down to the baseline (the bell dips low at
    # the chasm, so dropping the top of the rule costs no curve data)
    rule_top = chip_bottom + int(Inches(0.03))
    add_rect(slide, int(cx - Pt(1.1)), rule_top, Pt(2.2),
             int(plot_b + Pt(0.6) - rule_top), fill=Palette.ACCENT)
    # small teal end-caps on the two broken curve ends, drawing the eye to the break
    cap = int(Inches(0.085))
    for zc in (chasm_z - gap_z, chasm_z + gap_z):
        xc = int(x_of_z(zc))
        yc = int(y_of(_bell(zc) / vmax * 0.94))
        add_rect(slide, int(xc - cap / 2), int(yc - cap / 2), cap, cap,
                 fill=Palette.ACCENT, line=Palette.WHITE, line_w=Pt(1.25),
                 shape=MSO_SHAPE.OVAL)

    # chasm chip text: the two ACCENT lines, using the geometry computed above so the rule
    # below it stays clear of the glyphs.
    chip_w = int(Inches(1.5))
    chip_l = int(min(max(cx - chip_w / 2, plot_l), plot_r - chip_w))
    add_text(slide, chip_l, chip_t, chip_w, chip_ko_h, chasm_label,
             size=12, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    add_text(slide, chip_l, chip_t + chip_ko_h, chip_w, chip_en_h,
             f"({chasm_sub})", size=8.5, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── two-line segment captions in the foot: English sub on row 1, share on row 2 ──
    for i in range(n):
        sub = segments[i][1]
        share = segments[i][2]
        cx0 = int(x_of(edges[i]))
        cw = int(x_of(edges[i + 1])) - cx0
        add_text(slide, cx0, int(plot_b + Pt(3)), cw, Inches(0.20), sub,
                 size=8.5, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        add_text(slide, cx0, int(plot_b + Inches(0.20)), cw, Inches(0.20), share,
                 size=9, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── axis captions ─────────────────────────────────────────────────────────
    # x-axis: time / adoption order, centered under the foot captions
    add_text(slide, plot_l, int(plot_b + Inches(0.44)), plot_w, Inches(0.24), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # y-axis: adopter share, rotated up the left gutter
    ycap = add_text(slide, int(left - Inches(0.30)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "선각수용자에서 전기다수로 넘어가는 '캐즘'을 건너지 못하면 주류시장 확산에 실패한다",
                     kicker="기술수용주기 (캐즘)",
                     source="출처: 예시 데이터 · Rogers 혁신확산 · Moore의 캐즘 (5구간)")
    # (라벨, 영문 보조, 점유율, z_lo, z_hi) — 혁신가→지각수용자, 표준 2.5/13.5/34/34/16%
    segments = [
        ("혁신가",   "Innovators",     "2.5%",  -3.0, -2.0),
        ("선각수용자", "Early Adopters", "13.5%", -2.0, -1.0),
        ("전기다수",  "Early Majority", "34%",   -1.0,  0.0),
        ("후기다수",  "Late Majority",  "34%",    0.0,  1.0),
        ("지각수용자", "Laggards",       "16%",    1.0,  3.0),
    ]
    add_adoption_chasm(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                       segments, chasm_after=1)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.3),
                "초기시장(혁신가·선각수용자)의 성공이 주류시장 확산을 보장하지 않는다. "
                "전기다수가 신뢰할 완결된 제품과 레퍼런스를 갖춰 캐즘을 건너라.")
