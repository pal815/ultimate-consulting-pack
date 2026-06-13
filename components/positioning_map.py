"""Brand positioning map — a 2-axis perceptual map with brands scattered as dots.

The classic marketing positioning view: a square plot framed by two perceptual axes
(e.g. price x quality), a faint median cross splitting it into four perceptual zones,
and each brand dropped in as a labelled OVAL dot at its (x, y) position in 0..1
(origin = bottom-left). The own brand is highlighted in ACCENT (teal); competitors are
muted navy/grey. An empty region of the map — the "white space" where no brand sits — is
flagged with a dashed teal marker so the open positioning opportunity reads at a glance.
The whole framework is self-contained autoshapes (no native chart) so it always renders
cleanly.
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


def _dash_line(shape, dash="dash"):
    """Force an autoshape outline to a dashed stroke (python-pptx exposes no
    setter for the dash style, so write the <a:prstDash> element directly)."""
    ln = shape.line._get_or_add_ln()
    for tag in ('a:prstDash',):
        existing = ln.find(qn(tag))
        if existing is not None:
            ln.remove(existing)
    pd = ln.makeelement(qn('a:prstDash'), {'val': dash})
    ln.append(pd)
    return shape


def add_positioning_map(slide, left, top, width, height, brands, colors=None,
                        x_title="가격  →", y_title="품질  →",
                        zone_labels=None, whitespace=None, highlight=None,
                        dot=Pt(16)):
    """Draw a brand positioning (perceptual) map inside the (left, top, width, height) box.

    brands: list of dicts {"label": str, "x": float, "y": float, "own": bool?} with
            x (horizontal axis) and y (vertical axis) in 0..1 (0 = left/bottom,
            1 = right/top). The brand with own=True (or named in `highlight`) is the
            self brand and is drawn in ACCENT.
    zone_labels: optional list[str] of length 4 ordered [BL, BR, TL, TR] naming the
                 four perceptual zones (muted corner captions). None hides them.
    whitespace: optional dict {"x": float, "y": float, "label": str} marking an open
                gap in the map with a dashed teal ring + caption (the positioning
                opportunity). None hides it.
    highlight: label of the brand to draw in ACCENT; defaults to the brand flagged
               own=True, else None. Others are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    dot = int(dot)

    # ── reserve gutters for the axis labels, leave a square-ish plot area ──
    pad_l = int(Inches(0.42))          # left gutter for the vertical Y-axis label
    pad_b = int(Inches(0.42))          # bottom gutter for the X-axis label
    plot_l = left + pad_l
    plot_t = top
    plot_w = width - pad_l
    plot_h = height - pad_b
    plot_r = plot_l + plot_w
    plot_b = plot_t + plot_h
    xmid = plot_l + plot_w // 2
    ymid = plot_t + plot_h // 2

    # ── plot frame: a single clean white field with a faint border ──
    add_rect(slide, plot_l, plot_t, plot_w, plot_h,
             fill=Palette.WHITE, line=Palette.GREY_200, line_w=Pt(0.75))

    # ── faint median cross splitting the field into four perceptual zones ──
    add_rect(slide, xmid - int(Pt(0.6)), plot_t, int(Pt(1.2)), plot_h, fill=Palette.GREY_200)
    add_rect(slide, plot_l, ymid - int(Pt(0.6)), plot_w, int(Pt(1.2)), fill=Palette.GREY_200)

    # ── optional zone captions: faint grey corner labels [BL, BR, TL, TR] ──
    # ALL four are muted grey (never teal) so the single teal own-brand dot stays
    # the only teal data element on the field.
    zlabel_rects = []                          # collision boxes to keep dots clear of
    if zone_labels:
        bl, br, tl, tr = (list(zone_labels) + ["", "", "", ""])[:4]
        zlab_w = plot_w // 2 - int(Inches(0.18))
        zlab_h = int(Inches(0.3))
        inset = int(Inches(0.1))
        # (text, col_i, row_i, align) where row 0 = top
        placements = [
            (tl, 0, 0, PP_ALIGN.LEFT),
            (tr, 1, 0, PP_ALIGN.RIGHT),
            (bl, 0, 1, PP_ALIGN.LEFT),
            (br, 1, 1, PP_ALIGN.RIGHT),
        ]
        for txt, cx_i, ry_i, al in placements:
            if not txt:
                continue
            if cx_i == 0:
                lx = plot_l + inset
            else:
                lx = xmid + (plot_w // 2) - zlab_w - inset
            if ry_i == 0:
                ly = plot_t + inset
                anch = MSO_ANCHOR.TOP
            else:
                ly = plot_b - zlab_h - inset
                anch = MSO_ANCHOR.BOTTOM
            add_text(slide, lx, ly, zlab_w, zlab_h, txt,
                     size=10.5, bold=True, color=Palette.GREY_400,
                     align=al, anchor=anch)
            zlabel_rects.append((lx, ly, zlab_w, zlab_h))

    # ── axis arrows: X along the bottom (→), Y up the left side (↑) ──
    ax_th = int(Pt(1.4))
    xa = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, plot_l, plot_b - ax_th // 2,
                                plot_w, ax_th * 2)
    xa.shadow.inherit = False
    xa.fill.solid(); xa.fill.fore_color.rgb = Palette.GREY_600
    xa.line.fill.background()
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
    # title. Directional arrows / whitespace from the title string are dropped (an
    # "↑" reads as a separate axis cue, not part of the word); each remaining glyph
    # sits on its own line with generous line spacing so the Hangul never overlaps.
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

    # ── white-space marker: a dashed teal ring on an empty patch of the map ──
    # Drawn BEFORE the brand dots so the solid dots always sit on top, and sized
    # larger than a dot so it reads as a region (an opportunity), not a brand.
    if whitespace:
        wfx = max(0.0, min(1.0, float(whitespace.get("x", 0.5))))
        wfy = max(0.0, min(1.0, float(whitespace.get("y", 0.5))))
        wcx = plot_l + int(plot_w * wfx)
        wcy = plot_b - int(plot_h * wfy)
        wd = int(dot * 2.6)
        wr = wd // 2
        wcx = max(plot_l + wr, min(plot_r - wr, wcx))
        wcy = max(plot_t + wr, min(plot_b - wr, wcy))
        ring = add_rect(slide, wcx - wr, wcy - wr, wd, wd,
                        fill=None, line=Palette.ACCENT, line_w=Pt(1.5),
                        shape=MSO_SHAPE.OVAL)
        _dash_line(ring, "dash")
        wlabel = whitespace.get("label", "여백 (기회)")
        # caption centred under the ring, kept inside the frame
        wlab_w = int(Inches(1.6))
        wlx = max(plot_l, min(plot_r - wlab_w, wcx - wlab_w // 2))
        add_text(slide, wlx, wcy + wr + int(Inches(0.02)), wlab_w, int(Inches(0.26)),
                 wlabel, size=10, bold=True, color=Palette.ACCENT,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── decide the highlight: explicit label, else the brand flagged own=True ──
    hi_label = highlight
    if hi_label is None:
        for b in brands:
            if b.get("own"):
                hi_label = b["label"]
                break

    # ── plot brands as dots, clamped to 0..1 so nothing escapes the frame ──
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
             Palette.GREY_600]
    gap = int(Inches(0.06))                    # breathing room used by every nudge
    mi = 0
    for b in brands:
        fx = max(0.0, min(1.0, float(b["x"])))
        fy = max(0.0, min(1.0, float(b["y"])))
        cx = plot_l + int(plot_w * fx)
        cy = plot_b - int(plot_h * fy)        # y inverted: 1 = top
        is_hi = (b["label"] == hi_label) or (hi_label is None and b.get("own"))
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = int(dot * 1.25) if is_hi else dot
        r = d // 2

        # nudge the dot off the centre median lines so it never straddles a
        # gridline — push toward the half the data actually belongs to (using
        # fx/fy, robust even when a value lands exactly on 0.5).
        clear = r + gap
        if abs(cx - xmid) < clear:
            cx = xmid + clear if fx >= 0.5 else xmid - clear
        if abs(cy - ymid) < clear:
            cy = ymid - clear if fy >= 0.5 else ymid + clear

        # nudge the dot clear of any zone caption box: if the dot overlaps a
        # caption rect, drop it straight down just past the caption's bottom edge.
        for (rlx, rly, rw, rh) in zlabel_rects:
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
        # right-placed label would run off the plot edge.
        lab_w = int(Inches(1.5))
        right_end = cx + r + int(Inches(0.05)) + lab_w
        flip_left = right_end > plot_r
        if flip_left:
            lx = cx - r - lab_w - int(Inches(0.05))
            align = PP_ALIGN.RIGHT
        else:
            lx = cx + r + int(Inches(0.05))
            align = PP_ALIGN.LEFT
        add_text(slide, lx, cy - int(Inches(0.13)), lab_w, int(Inches(0.26)),
                 b["label"], size=10.5, bold=is_hi,
                 color=(Palette.ACCENT if is_hi else Palette.GREY_900),
                 align=align, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "고가·고품질 영역은 비어 있어, 프리미엄 포지션으로 이동할 여백이 크다",
                     kicker="브랜드 포지셔닝 맵", source="출처: 예시 데이터 (브랜드 6개)")
    add_positioning_map(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        [{"label": "자사 브랜드", "x": 0.46, "y": 0.52, "own": True},
                         {"label": "A사",       "x": 0.24, "y": 0.30},
                         {"label": "B사",       "x": 0.34, "y": 0.66},
                         {"label": "C사",       "x": 0.62, "y": 0.40},
                         {"label": "D사",       "x": 0.18, "y": 0.74},
                         {"label": "E사",       "x": 0.70, "y": 0.24}],
                        x_title="가격  →", y_title="품질  →",
                        zone_labels=["저가·저품질", "고가·저품질",
                                     "저가·고품질", "고가·고품질"],
                        whitespace={"x": 0.82, "y": 0.82, "label": "여백 (기회)"},
                        highlight="자사 브랜드")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.3),
                "고가·고품질 사분면에 진입한 경쟁사가 없어 프리미엄 포지션이 비어 있다. "
                "자사 브랜드를 이 여백으로 이동시켜 차별적 입지를 선점하라.")
