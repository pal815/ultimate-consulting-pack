"""Stakeholder map — power (Y) x interest (X) 2x2 with quadrant engagement strategies.

The classic stakeholder-analysis grid: a square plot split into four quadrants by a
faint cross, with each quadrant carrying its engagement strategy — Manage closely
(high power / high interest), Keep satisfied (high power / low interest), Keep informed
(low power / high interest), Monitor (low power / low interest). X/Y axis arrows name
the two dimensions and each actor drops in as a labelled OVAL dot at its (interest, power)
position in 0..1 (origin = bottom-left). One actor is highlighted in ACCENT (the
must-manage stakeholder); the rest are muted navy/grey. The whole framework is
self-contained autoshapes (no native chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from pptx.oxml.ns import qn
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _stack_vertical(box, pct=130000):
    """Stack a (mostly CJK) axis label as one glyph per line with generous,
    even per-character line spacing. PowerPoint will not cleanly rotate Hangul
    glyphs (a rotated CJK line collapses into overlapping characters), so a
    centred vertical stack is the reliable way to read a Y-axis title upright."""
    tf = box.text_frame
    for p in tf.paragraphs:
        pPr = p._p.get_or_add_pPr()
        existing = pPr.find(qn('a:lnSpc'))
        if existing is not None:
            pPr.remove(existing)
        ln = pPr.makeelement(qn('a:lnSpc'), {})
        ln.append(ln.makeelement(qn('a:spcPct'), {'val': str(int(pct))}))
        pPr.insert(0, ln)
    return box


# Quadrant engagement strategies, keyed by (col, row) where row 0 = top.
# KO headline + EN caption, matching the BCG bilingual-label convention.
_QUAD = {
    (0, 0): ("적극 소통", "Keep informed"),    # top-left:  low power / high interest
    (1, 0): ("집중 관리", "Manage closely"),    # top-right: high power / high interest
    (0, 1): ("관망", "Monitor"),               # bottom-left:  low power / low interest
    (1, 1): ("만족 유지", "Keep satisfied"),    # bottom-right: high power / low interest
}


def add_stakeholder_map(slide, left, top, width, height, actors, colors=None,
                        x_title="관심도  →", y_title="영향력  →",
                        highlight=None, dot=Pt(16)):
    """Draw a power x interest stakeholder map inside the (left, top, width, height) box.

    actors: list of dicts {"label": str, "interest": float, "power": float} with
            interest (X) and power (Y) in 0..1 (0 = left/bottom, 1 = right/top).
    highlight: label of the actor to draw in ACCENT; defaults to the actor highest on
               power + interest (the must-manage stakeholder). Others are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    dot = int(dot)

    # ── reserve gutters for the axis labels, leave a square-ish plot area ──
    pad_l = int(Inches(0.42))          # left gutter for the rotated Y-axis label
    pad_b = int(Inches(0.42))          # bottom gutter for the X-axis label
    plot_l = left + pad_l
    plot_t = top
    plot_w = width - pad_l
    plot_h = height - pad_b
    plot_r = plot_l + plot_w
    plot_b = plot_t + plot_h
    xmid = plot_l + plot_w // 2
    ymid = plot_t + plot_h // 2

    # ── four quadrant tiles: faint wash; the must-manage cell gets the accent grey ──
    # order of corners: (col, row) where row 0 = top
    tints = {
        (0, 0): Palette.WHITE,      # top-left
        (1, 0): Palette.GREY_100,   # top-right (Manage closely)
        (0, 1): Palette.WHITE,      # bottom-left
        (1, 1): Palette.WHITE,      # bottom-right
    }
    for (cx_i, ry_i), tint in tints.items():
        qx = plot_l + cx_i * (plot_w // 2)
        qy = plot_t + ry_i * (plot_h // 2)
        add_rect(slide, qx, qy, plot_w // 2, plot_h // 2,
                 fill=tint, line=Palette.GREY_200, line_w=Pt(0.75))

    # ── quadrant strategy labels: top corner of each quadrant ──
    # ALL four quadrant labels are muted grey (never teal) so the single teal
    # ACCENT actor stays the only teal element on the slide — otherwise the
    # accent dot fuses visually with a teal "Manage closely" label beside it.
    qlab_w = plot_w // 2 - int(Inches(0.18))
    qlab_h = int(Inches(0.5))
    inset = int(Inches(0.1))
    qlabel_rects = []                          # collision boxes to keep dots clear of
    for (cx_i, ry_i), (ko, en) in _QUAD.items():
        qx = plot_l + cx_i * (plot_w // 2)
        qy = plot_t + ry_i * (plot_h // 2)
        # right-column labels hug the right edge; left-column hug the left edge
        if cx_i == 0:
            lx = qx + inset
            al = PP_ALIGN.LEFT
        else:
            lx = qx + (plot_w // 2) - qlab_w - inset
            al = PP_ALIGN.RIGHT
        ly = qy + inset
        add_text(slide, lx, ly, qlab_w, qlab_h, f"{ko}\n{en}",
                 size=11, bold=True, color=Palette.GREY_400,
                 align=al, anchor=MSO_ANCHOR.TOP)
        qlabel_rects.append((lx, ly, qlab_w, qlab_h))

    # ── center divider cross (slightly stronger than the tile borders) ──
    add_rect(slide, xmid - int(Pt(0.6)), plot_t, int(Pt(1.2)), plot_h, fill=Palette.GREY_400)
    add_rect(slide, plot_l, ymid - int(Pt(0.6)), plot_w, int(Pt(1.2)), fill=Palette.GREY_400)

    # ── axis arrows: X along the bottom (→), Y up the left side (↑) ──
    ax_th = int(Pt(1.4))
    # X axis arrow
    xa = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, plot_l, plot_b - ax_th // 2,
                                plot_w, ax_th * 2)
    xa.shadow.inherit = False
    xa.fill.solid(); xa.fill.fore_color.rgb = Palette.GREY_600
    xa.line.fill.background()
    # Y axis arrow
    ya = slide.shapes.add_shape(MSO_SHAPE.UP_ARROW, plot_l - ax_th, plot_t,
                                ax_th * 2, plot_h)
    ya.shadow.inherit = False
    ya.fill.solid(); ya.fill.fore_color.rgb = Palette.GREY_600
    ya.line.fill.background()

    # ── axis titles ──
    # X title: centred under the plot
    add_text(slide, plot_l, plot_b + int(Inches(0.06)), plot_w, int(Inches(0.3)),
             x_title, size=11.5, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # Y title: a vertical stack of glyphs parked in the left gutter just OUTSIDE
    # the plot frame and centred on the plot's vertical midline — mirroring the X
    # title and staying well clear of the centre divider. Directional arrows /
    # whitespace from the title string are dropped (an "↑" reads as a separate
    # axis cue, not part of the word); each remaining glyph sits on its own line
    # with generous line spacing so the Hangul never overlaps.
    y_glyphs = [c for c in y_title if not c.isspace() and c not in "→←↑↓➔"]
    y_text = "\n".join(y_glyphs) if y_glyphs else y_title
    ybox_w = int(Inches(0.36))                 # narrow column, sits inside pad_l
    ybox_h = min(plot_h, int(Pt(20)) * max(1, len(y_glyphs)) + int(Inches(0.2)))
    y_cx = left + pad_l // 2                    # gutter centre, left of the frame
    y_cy = plot_t + plot_h // 2                 # plot vertical midline
    yb = add_text(slide, y_cx - ybox_w // 2, y_cy - ybox_h // 2,
                  ybox_w, ybox_h, y_text, size=11.5, bold=True,
                  color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                  anchor=MSO_ANCHOR.MIDDLE)
    _stack_vertical(yb, pct=130000)

    # ── decide the highlight: explicit label, else the actor highest on power+interest ──
    hi_label = highlight
    if hi_label is None and actors:
        hi_label = max(actors,
                       key=lambda a: float(a["interest"]) + float(a["power"]))["label"]

    # ── plot actors as dots, clamped to 0..1 so nothing escapes the frame ──
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
             Palette.GREY_600]
    gap = int(Inches(0.06))                    # breathing room used by every nudge
    mi = 0
    for a in actors:
        fx = max(0.0, min(1.0, float(a["interest"])))
        fy = max(0.0, min(1.0, float(a["power"])))
        cx = plot_l + int(plot_w * fx)
        cy = plot_b - int(plot_h * fy)        # y inverted: 1 = top
        is_hi = (a["label"] == hi_label)
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = int(dot * 1.25) if is_hi else dot
        r = d // 2

        # nudge the dot off the centre divider lines so it never straddles a
        # gridline — push toward the half the data actually belongs to (using
        # fx/fy, robust even when a value lands exactly on 0.5).
        clear = r + gap
        if abs(cx - xmid) < clear:
            cx = xmid + clear if fx >= 0.5 else xmid - clear
        if abs(cy - ymid) < clear:
            cy = ymid - clear if fy >= 0.5 else ymid + clear

        # nudge the dot clear of any quadrant strategy label box: if the dot
        # overlaps a label rect, drop it straight down just past the label's
        # bottom edge. This keeps the ACCENT dot out of the "Manage closely"
        # label (which would otherwise fuse with it in the top-right corner).
        for (rlx, rly, rw, rh) in qlabel_rects:
            if (cx + r > rlx and cx - r < rlx + rw and
                    cy + r > rly and cy - r < rly + rh):
                cy = rly + rh + gap + r

        # keep the dot fully inside the plot frame (after all nudges)
        cx = max(plot_l + r, min(plot_r - r, cx))
        cy = max(plot_t + r, min(plot_b - r, cy))

        add_rect(slide, cx - r, cy - r, d, d,
                 fill=col, line=Palette.WHITE, line_w=Pt(2),
                 shape=MSO_SHAPE.OVAL)
        # label: to the right of the dot by default; flip to the left when a
        # right-placed label would run off the plot edge OR cross the vertical
        # divider gridline (so a left-quadrant label never bleeds across it).
        lab_w = int(Inches(1.5))
        right_end = cx + r + int(Inches(0.05)) + lab_w
        flip_left = right_end > plot_r or (cx < xmid and right_end > xmid)
        if flip_left:
            lx = cx - r - lab_w - int(Inches(0.05))
            align = PP_ALIGN.RIGHT
        else:
            lx = cx + r + int(Inches(0.05))
            align = PP_ALIGN.LEFT
        add_text(slide, lx, cy - int(Inches(0.13)), lab_w, int(Inches(0.26)),
                 a["label"], size=10.5, bold=is_hi,
                 color=(Palette.ACCENT if is_hi else Palette.GREY_900),
                 align=align, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "영향력·관심도가 모두 높은 규제당국을 집중 관리 대상으로 삼아야 한다",
                     kicker="이해관계자 맵", source="출처: 예시 데이터 (이해관계자 6명)")
    add_stakeholder_map(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.5),
                        [{"label": "규제당국",   "interest": 0.82, "power": 0.88},
                         {"label": "핵심 투자자", "interest": 0.40, "power": 0.84},
                         {"label": "노동조합",   "interest": 0.78, "power": 0.52},
                         {"label": "협력업체",   "interest": 0.30, "power": 0.34},
                         {"label": "일반 고객",   "interest": 0.70, "power": 0.22},
                         {"label": "지역 언론",   "interest": 0.22, "power": 0.18}],
                        x_title="관심도  →", y_title="영향력  →",
                        highlight="규제당국")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "규제당국은 영향력·관심도가 모두 높아 집중 관리해야 한다. "
                "핵심 투자자는 영향력은 크나 관심이 낮아 만족도 관리에 집중하라.")
