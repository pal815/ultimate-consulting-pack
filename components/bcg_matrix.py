"""BCG growth-share matrix — portfolio across market growth (Y) and relative share (X).

A self-contained 2x2 framework (no native bubble chart): the box is split by a faint
cross into four quadrants — Star (high growth / high share), Question mark (high growth /
low share), Cash cow (low growth / high share), Dog (low growth / low share). Each business
is an OVAL bubble whose AREA encodes revenue. One business is highlighted in ACCENT, the
rest muted in navy/greys so the "where to invest" message reads at presentation size.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Quadrant labels, keyed by (high_growth, high_share)
_QUAD = {
    (True,  True):  ("스타", "Star"),
    (True,  False): ("물음표", "Question mark"),
    (False, True):  ("캐시카우", "Cash cow"),
    (False, False): ("개", "Dog"),
}


def add_bcg_matrix(slide, left, top, width, height, businesses, colors=None,
                   highlight=None, x_split=1.0, y_split=None,
                   x_title="상대적 시장점유율 (높음 ← 낮음)", y_title="시장 성장률 →"):
    """businesses: list of dicts {"label": str, "growth": float, "share": float,
       "revenue": float}. `growth` is the Y axis (%), `share` the X axis (relative
       share, 1.0 = parity with the largest rival), `revenue` sizes the bubble.
       `highlight` (label) is drawn in ACCENT; default = the largest-revenue business.
       `x_split`/`y_split` set the quadrant dividers (y_split defaults to the data mid).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES

    # ── plot frame: leave a gutter for axis titles on the left and below ──────
    pad_l = int(Inches(0.34))      # room for the Y-axis title (rotated text)
    pad_b = int(Inches(0.34))      # room for the X-axis title
    pl = left + pad_l
    pt = top
    pr = left + width
    pb = top + height - pad_b
    pw = pr - pl
    ph = pb - pt

    # ── data ranges, padded so bubbles never clip the frame ───────────────────
    gs = [b["growth"] for b in businesses] or [0.0, 1.0]
    ss = [b["share"] for b in businesses] or [0.0, 1.0]
    gmin, gmax = min(gs), max(gs)
    smin, smax = min(ss), max(ss)
    # quadrant dividers
    ydiv = y_split if y_split is not None else (gmin + gmax) / 2.0
    xdiv = x_split
    # axis scale: span the data AND the divider, then pad generously for bubbles
    g_lo = min(gmin, ydiv); g_hi = max(gmax, ydiv)
    s_lo = min(smin, xdiv); s_hi = max(smax, xdiv)
    gpad = (g_hi - g_lo) * 0.32 or 1.0
    spad = (s_hi - s_lo) * 0.32 or 1.0
    g_lo -= gpad; g_hi += gpad
    s_lo -= spad; s_hi += spad

    def px(x):  # share -> pixel X
        return pl + int(pw * (x - s_lo) / (s_hi - s_lo))

    def py(y):  # growth -> pixel Y (inverted: high growth at top)
        return pt + int(ph * (1 - (y - g_lo) / (g_hi - g_lo)))

    # ── quadrant background tint: the Star cell gets a faint accent wash ──────
    vx = px(xdiv)
    hy = py(ydiv)
    add_rect(slide, pl, pt, vx - pl, hy - pt, fill=Palette.GREY_100)  # Star quadrant

    # ── plot frame + quadrant cross ───────────────────────────────────────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1))
    add_rect(slide, vx, pt, Pt(1.2), ph, fill=Palette.GREY_400)        # vertical divider
    add_rect(slide, pl, hy, pw, Pt(1.2), fill=Palette.GREY_400)        # horizontal divider

    # ── quadrant corner labels (KO bold + EN caption, muted grey) ─────────────
    lab_w = int(min(pw, ph) * 0.62)
    lab_h = int(Inches(0.5))
    inset = int(Inches(0.08))
    for hi_g in (True, False):
        for hi_s in (True, False):
            ko, en = _QUAD[(hi_g, hi_s)]
            lx = pl + inset if hi_s else vx + inset
            # right-half labels hug the right edge so they don't overlap the cross
            if not hi_s:
                lx = pr - lab_w - inset
            ly = pt + inset if hi_g else hy + inset
            # bottom-half labels hug the bottom edge
            if not hi_g:
                ly = pb - lab_h - inset
            al = PP_ALIGN.LEFT if hi_s else PP_ALIGN.RIGHT
            anc = MSO_ANCHOR.TOP if hi_g else MSO_ANCHOR.BOTTOM
            add_text(slide, lx, ly, lab_w, lab_h, f"{ko}\n{en}",
                     size=11, bold=True, color=Palette.GREY_400,
                     align=al, anchor=anc)

    # ── bubble sizing: AREA ∝ revenue, capped to a fraction of the frame ──────
    rmax = max(b["revenue"] for b in businesses) or 1.0
    d_max = max(int(min(pw, ph) * 0.30), int(Inches(0.5)))   # largest diameter
    d_min = int(Inches(0.34))                                 # floor for readability

    # highlight: explicit label, else the largest bubble
    hi_label = highlight
    if hi_label is None and businesses:
        hi_label = max(businesses, key=lambda b: b["revenue"])["label"]

    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.GREY_600]
    # diameter ∝ sqrt(revenue) — precompute so collisions can be resolved before drawing
    diam = [int(d_min + (d_max - d_min) * math.sqrt(b["revenue"] / rmax))
            for b in businesses]
    # bubble centers in pixel space, seeded from the data position
    cxs = [px(b["share"]) for b in businesses]
    cys = [py(b["growth"]) for b in businesses]

    # ── de-collision: push overlapping bubbles apart so neither occludes the other ──
    # Two same-quadrant bubbles (e.g. Star 결제 + 광고) can sit closer than the sum of
    # their radii; nudge their centers symmetrically until a thin gap opens. Bubbles
    # that don't overlap (other quadrants) are left exactly where the data places them.
    gap = int(Inches(0.05))                       # min clear space between rims
    for _ in range(24):                           # relaxation passes (converges fast)
        moved = False
        for a in range(len(businesses)):
            for bnd in range(a + 1, len(businesses)):
                dx = cxs[bnd] - cxs[a]
                dy = cys[bnd] - cys[a]
                dist = math.hypot(dx, dy)
                need = (diam[a] + diam[bnd]) / 2.0 + gap
                if dist >= need:
                    continue
                # overlap: split the correction between the two centers
                if dist < 1:                      # exactly concentric — separate on X
                    dx, dy, dist = 1.0, 0.0, 1.0
                push = (need - dist) / 2.0
                ux, uy = dx / dist, dy / dist
                cxs[a]   -= int(ux * push); cys[a]   -= int(uy * push)
                cxs[bnd] += int(ux * push); cys[bnd] += int(uy * push)
                moved = True
        if not moved:
            break
    # keep every (possibly nudged) bubble inside the plot frame
    for i in range(len(businesses)):
        r = diam[i] / 2
        cxs[i] = int(min(max(cxs[i], pl + r), pr - r))
        cys[i] = int(min(max(cys[i], pt + r), pb - r))

    # draw biggest-first so small bubbles sit on top and stay clickable/visible
    order = sorted(range(len(businesses)), key=lambda i: -businesses[i]["revenue"])
    mi = 0
    for i in order:
        b = businesses[i]
        is_hi = (b["label"] == hi_label)
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = diam[i]
        cx = cxs[i]; cy = cys[i]
        bx = int(cx - d / 2); by = int(cy - d / 2)
        add_rect(slide, bx, by, d, d, fill=col, line=Palette.WHITE,
                 line_w=Pt(1.25), shape=MSO_SHAPE.OVAL)
        # label sits above the bubble, centered on it
        lh = int(Inches(0.24))
        lw = int(Inches(1.6))
        add_text(slide, int(cx - lw / 2), int(by - lh - Inches(0.02)), lw, lh,
                 b["label"], size=10.5, bold=is_hi,
                 color=Palette.ACCENT if is_hi else Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── axis titles: Y rotated up the left gutter, X along the bottom gutter ───
    if y_title:
        yt = add_text(slide, left - int(ph / 2) + int(pad_l / 2),
                      pt + int(ph / 2) - int(Inches(0.14)), ph, int(Inches(0.28)),
                      y_title, size=10.5, bold=True, color=Palette.GREY_600,
                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + int(Inches(0.04)), pw, int(Inches(0.28)),
                 x_title, size=10.5, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "고성장 사업 클라우드(물음표)에 투자를 집중해 스타로 키우고 보안(개)은 정리해야 한다",
                     kicker="사업 포트폴리오", source="출처: 예시 데이터 · 버블 크기 = 매출(억원)")
    # Bubble positions vs. the y_split=10 / x_split=1.0 cross define each quadrant:
    #   클라우드 = 물음표(고성장·저점유), 결제·광고 = 스타(고성장·고점유),
    #   보안 = 개(저성장·저점유), 단말 = 캐시카우(저성장·고점유).
    # 클라우드 stays the ACCENT highlight but is nudged down-left (share 1.8→1.3,
    # growth 24→18) so the bubble clears the top-right "물음표/Question mark" label.
    add_bcg_matrix(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.7),
                   [{"label": "클라우드", "growth": 18, "share": 1.3, "revenue": 920},
                    {"label": "결제",     "growth": 18, "share": 0.7, "revenue": 610},
                    {"label": "보안",     "growth": 7,  "share": 1.6, "revenue": 540},
                    {"label": "광고",     "growth": 15, "share": 0.5, "revenue": 380},
                    {"label": "단말",     "growth": 4,  "share": 0.4, "revenue": 260}],
                   highlight="클라우드", x_split=1.0, y_split=10)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "클라우드(물음표)에 선별 투자해 점유율을 끌어올리고, 단말(캐시카우)이 만든 현금을 "
                "여기에 투입하라. 결제·광고(스타)는 투자를 지속하고, 보안(개)은 철수를 검토한다.")
