"""ABC 분석 (파레토 분류) — rank items by value, split into A/B/C bands by cumulative share.

Items are sorted high→low; the running cumulative share is computed over that order and the
list is cut into three zones (A ≈ top share, then B, then C). Drawn as pure autoshapes: a
ranked bar column where each bar is colored by its zone (A = ACCENT highlight, B = NAVY,
C = GREY), an overlaid cumulative-% line with markers, and the A/B/C cut lines + labels. Use
to focus management attention on the vital few "A" items that drive most of the value.
"""
import math

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN, FONT)


# ── Single source of truth for every colour in this component ──────────────
# The bars, the zone captions AND the legend all read these so a swatch can never
# drift from the bar it labels. Resolved AT CALL TIME (not frozen at import) so the
# theme engine's in-place re-skin of Palette.ACCENT/NAVY/ACCENT2 is honoured — and
# the legend automatically tracks whatever the bars end up using.
#
# Zone fills: the vital few "A" is the accent highlight (teal in neutral), B the
# structural navy, C a muted grey. The cumulative line is deliberately a DIFFERENT
# tone (the secondary accent — warm orange in neutral) from all three grade colours
# so the curve never reads as "another grade". Previously the line shared Palette.NAVY
# with the B band, so the legend swatches for "B등급" and "누적 비율" were indistinguishable
# and the line blended into the B bars.
def _zone_fill():
    """{'A','B','C'} -> fill colour, read live from Palette (theme-safe)."""
    return {"A": Palette.ACCENT, "B": Palette.NAVY, "C": Palette.GREY_400}


def _line_color():
    """Cumulative-line / marker colour. Use the secondary accent so it is clearly
    distinct from A (accent), B (navy) and C (grey). If the active theme has collapsed
    ACCENT2 onto the A or B colour, fall back to a neutral mid-grey-blue so the curve is
    still separable from every grade."""
    line = Palette.ACCENT2
    zf = _zone_fill()
    if _too_close(line, zf["A"]) or _too_close(line, zf["B"]):
        return Palette.GREY_600
    return line


def _too_close(a, b, tol=60):
    """Manhattan RGB distance test — True when two fills would be hard to tell apart."""
    return (abs(a[0] - b[0]) + abs(a[1] - b[1]) + abs(a[2] - b[2])) < tol


def legend_spec():
    """Canonical (names, colors) for an ABC legend, derived from the SAME palette the
    bars and cumulative line use (resolved live). Callers should pass these straight to
    ``add_legend`` instead of hand-typing colours, guaranteeing the legend, the bars and
    the curve stay a single source of truth under any theme."""
    zf = _zone_fill()
    names = ["A 등급", "B 등급", "C 등급", "누적 비율"]
    colors = [zf["A"], zf["B"], zf["C"], _line_color()]
    return names, colors


def add_abc_analysis(slide, left, top, width, height, items,
                     cuts=(0.80, 0.95), num_fmt="#,##0", value_label="매출"):
    """items: list of (label, value). Bars are sorted descending automatically; the
    cumulative share is computed over that sorted order and used to assign A/B/C bands.

        cuts:   two cumulative-share thresholds (0..1). Items up to cuts[0] are "A",
                up to cuts[1] are "B", the rest "C". Default (0.80, 0.95).
        num_fmt: kept for signature parity with sibling components (value text uses
                a thousands separator); '#,##0' is the readable default.
        value_label: y-axis caption naming the ranked metric (e.g. "매출", "건수").
    """
    left, top, width, height = int(left), int(top), int(width), int(height)

    # resolve colours ONCE here so the bars, the cumulative line and the legend
    # (via legend_spec) all read the same live palette — single source of truth.
    zone_fill = _zone_fill()
    line_color = _line_color()

    # ── sort descending + cumulative share + A/B/C assignment ─────────────────
    data = sorted(items, key=lambda kv: kv[1], reverse=True)
    labels = [d[0] for d in data]
    values = [float(d[1]) for d in data]
    total = sum(values) or 1.0
    cum, run = [], 0.0
    for v in values:
        run += v
        cum.append(run / total)                 # 0..1 running share

    lo, hi = cuts
    zones = []
    for c in cum:
        zones.append("A" if c <= lo + 1e-9 else ("B" if c <= hi + 1e-9 else "C"))
    # guarantee at least one A bar even if the first item alone clears the cut
    if zones and zones[0] != "A":
        zones[0] = "A"

    n = len(values)
    vmax = max(values) if values else 1.0

    # ── plot rectangle inside the box (room for axis caption + category labels) ──
    cap_h = int(Inches(0.30))                    # zone caption strip along the top
    px = left + int(Inches(0.05))
    py = top + cap_h
    pw = width
    ph = height - cap_h - int(Inches(0.46))      # bottom band for category labels
    base_y = py + ph                             # baseline (zero)

    slot = pw / n
    bar_w = int(slot * 0.66)
    gap_w = slot - bar_w
    centers = [px + slot * (i + 0.5) for i in range(n)]

    headroom = 1.12                              # keep tallest bar below the cap strip
    def bar_h_of(v):
        return int(ph * (v / (vmax * headroom))) if vmax else 0

    def y_of(share):                             # cumulative share 0..1 → y on the plot
        return base_y - int(ph * share)

    # ── zone background bands + boundary lines + zone captions ────────────────
    # A band spans from the first bar to the last A bar, etc. Drawn as faint tints behind
    # the bars so the three classes read instantly even before looking at the colors.
    _ZONE_TINT = {"A": Palette.GREY_100, "B": Palette.WHITE, "C": Palette.GREY_100}
    bounds = []
    start = 0
    for i in range(1, n + 1):
        if i == n or zones[i] != zones[start]:
            bounds.append((zones[start], start, i - 1))
            start = i
    for z, i0, i1 in bounds:
        x0 = int(centers[i0] - slot / 2.0)
        x1 = int(centers[i1] + slot / 2.0)
        if z in ("A", "C"):                      # tint A and C, leave B clean (white)
            add_rect(slide, x0, py, x1 - x0, ph, fill=_ZONE_TINT[z])
        # zone caption + share-of-value chip in the top strip
        share = (cum[i1] - (cum[i0 - 1] if i0 > 0 else 0.0)) * 100.0
        cnt_pct = 100.0 * (i1 - i0 + 1) / n
        add_text(slide, x0, top, x1 - x0, cap_h,
                 f"{z}  ·  가치 {share:.0f}% / 품목 {cnt_pct:.0f}%",
                 size=10, bold=True,
                 color=zone_fill[z] if z != "C" else Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # thin boundary rules between zones
    for _, i0, _i1 in bounds[1:]:
        bx = int(centers[i0] - slot / 2.0)
        add_rect(slide, bx, py, Pt(1.0), ph, fill=Palette.GREY_400)

    # ── ranked bars, colored by zone ──────────────────────────────────────────
    for i in range(n):
        bh = bar_h_of(values[i])
        bx = int(centers[i] - bar_w / 2.0)
        by = base_y - bh
        add_rect(slide, bx, by, bar_w, bh, fill=zone_fill[zones[i]])
        # value label above each bar
        add_text(slide, int(centers[i] - slot / 2.0), by - int(Inches(0.22)),
                 int(slot), Inches(0.20), f"{values[i]:,.0f}",
                 size=9, bold=True, color=Palette.GREY_900, align=PP_ALIGN.CENTER)
        # category label under the baseline
        add_text(slide, int(centers[i] - slot / 2.0), base_y + int(Inches(0.04)),
                 int(slot), Inches(0.40), labels[i],
                 size=9, color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.TOP)

    # baseline
    add_rect(slide, px, base_y, pw, Pt(1.0), fill=Palette.GREY_400)
    # y-axis caption (rotated metric name at the top-left of the plot)
    add_text(slide, left - int(Inches(0.02)), py - int(Inches(0.02)),
             int(Inches(2.0)), Inches(0.20), value_label,
             size=9, color=Palette.GREY_400, align=PP_ALIGN.LEFT)

    # ── overlay: cumulative-% line with markers (drawn over the bars) ──────────
    seg_t = Pt(1.8)
    for i in range(n - 1):
        _connector(slide, centers[i], y_of(cum[i]),
                   centers[i + 1], y_of(cum[i + 1]), seg_t, line_color)

    mk = int(Inches(0.075))
    for i, c in enumerate(cum):
        cx, cy = int(centers[i]), y_of(c)
        add_rect(slide, cx - mk // 2, cy - mk // 2, mk, mk,
                 fill=Palette.WHITE, line=line_color, line_w=Pt(1.6),
                 shape=MSO_SHAPE.OVAL)
    # label only the cumulative value at each zone boundary (and the last point) to
    # avoid clutter — these are the numbers a partner actually reads off the curve.
    label_idx = {i1 for _, _i0, i1 in bounds} | {n - 1}
    lab_w, lab_h = int(Inches(0.62)), int(Inches(0.22))
    for i in sorted(label_idx):
        cx, cy = int(centers[i]), y_of(cum[i])
        # Place each cumulative-% label in the OPEN inter-bar gap to the right of its
        # marker, sitting just below the marker. This keeps it clear of (a) the bar's
        # own value label, which is centred above the bar, (b) the zone-caption strip
        # above `py`, and (c) the marker dot / ascending curve itself — all of which it
        # used to smear into when drawn centred above the marker.
        ly = cy - lab_h // 2 + int(Inches(0.05))
        if i >= n - 1:                                    # last point hugs the right edge
            lx, align = cx - lab_w - int(Inches(0.10)), PP_ALIGN.RIGHT
        else:
            lx, align = cx + int(Inches(0.13)), PP_ALIGN.LEFT
        # never let a high marker drag the label up into the caption strip
        ly = max(ly, py + int(Inches(0.02)))
        add_text(slide, lx, ly, lab_w, lab_h, f"{cum[i]*100:.0f}%",
                 size=9.5, bold=True, color=line_color, align=align)

    return data


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Draw a straight line segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def demo(slide):
    add_action_title(slide,
                     "전체 매출의 80%가 상위 20% SKU에서 나온다 — A등급에 재고·관리를 집중하라",
                     kicker="SKU 매출 ABC 분류", source="출처: 예시 데이터")
    # realistic SKU revenue (억 원), unsorted — the component ranks them.
    # Tuned so the top 2 SKUs (= 20% of items) carry ~80% of value, matching the
    # 80/20 narrative in the action title and 시사점 callout (A band = 80% / 20%).
    items = [
        ("SKU-08", 580),
        ("SKU-21", 540),
        ("SKU-03", 92),
        ("SKU-17", 62),
        ("SKU-12", 46),
        ("SKU-30", 33),
        ("SKU-25", 22),
        ("SKU-41", 14),
        ("SKU-19", 8),
        ("SKU-37", 5),
    ]
    add_abc_analysis(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     items, cuts=(0.80, 0.95), value_label="매출(억)")
    # Pull legend names+colours from the component itself so the swatches can never
    # drift from the bars / cumulative line (single source of truth).
    _names, _colors = legend_spec()
    add_legend(slide, MARGIN, Inches(6.62), _names, _colors)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "상위 2개 SKU(A등급)가 매출의 80%를 차지한다. 안전재고·진열·영업 리소스를 "
                "A에 집중하고, 긴 꼬리의 C등급은 SKU 합리화를 검토하라.")
