"""2x2 matrix — four quadrants on two axes, items placed as dots by (x, y).

The classic consulting prioritization view: a square plot split into four quadrants
with corner labels, X/Y axis arrows naming the two dimensions, and each item dropped
as a labelled dot at its (x, y) position in 0..1 (origin = bottom-left). One item is
highlighted in ACCENT (the "act-now" pick); the rest are muted navy/grey. The whole
framework is self-contained autoshapes (no native chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_matrix_2x2(slide, left, top, width, height, items, colors=None,
                   x_title="실행 용이성", y_title="영향도",
                   quadrant_labels=None, highlight=None, dot=Pt(15)):
    """Draw a 2x2 prioritization matrix inside the (left, top, width, height) box.

    items: list of dicts {"label": str, "x": float, "y": float} with x, y in 0..1
           (0 = left/bottom, 1 = right/top).
    quadrant_labels: list[str] of length 4, ordered [BL, BR, TL, TR]
                     (bottom-left, bottom-right, top-left, top-right).
    highlight: label of the item to draw in ACCENT; defaults to the top-right-most item
               (high on both axes). Others are muted.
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

    # ── four quadrant tiles: faint checkerboard so the grid reads without noise ──
    # order of corners: (col, row) where row 0 = top
    tints = {
        (0, 0): Palette.GREY_100,   # top-left
        (1, 0): Palette.WHITE,      # top-right
        (0, 1): Palette.WHITE,      # bottom-left
        (1, 1): Palette.GREY_100,   # bottom-right
    }
    for (cx_i, ry_i), tint in tints.items():
        qx = plot_l + cx_i * (plot_w // 2)
        qy = plot_t + ry_i * (plot_h // 2)
        add_rect(slide, qx, qy, plot_w // 2, plot_h // 2,
                 fill=tint, line=Palette.GREY_200, line_w=Pt(0.75))

    # ── quadrant corner labels: [BL, BR, TL, TR] ──
    if quadrant_labels is None:
        quadrant_labels = ["검토", "빠른 성과", "장기 과제", "최우선"]
    bl, br, tl, tr = (quadrant_labels + ["", "", "", ""])[:4]
    qlab_w = plot_w // 2 - int(Inches(0.18))
    qlab_h = int(Inches(0.3))
    inset = int(Inches(0.1))
    # top row labels sit at the top of each top quadrant
    add_text(slide, plot_l + inset, plot_t + inset, qlab_w, qlab_h, tl,
             size=11, bold=True, color=Palette.GREY_400,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, xmid + inset, plot_t + inset, qlab_w, qlab_h, tr,
             size=11, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    # bottom row labels sit at the bottom of each bottom quadrant
    add_text(slide, plot_l + inset, ymid + (plot_h // 2) - qlab_h - inset, qlab_w, qlab_h, bl,
             size=11, bold=True, color=Palette.GREY_400,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, xmid + inset, ymid + (plot_h // 2) - qlab_h - inset, qlab_w, qlab_h, br,
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)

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
    # Y title: rotated 270° in the left gutter, vertically centred on the plot,
    # mirroring the X title. PowerPoint rotates a shape about its own centre, so the
    # *unrotated* box (a wide, short strip plot_h long) must be placed so its centre
    # lands in the middle of the left gutter — that keeps the rotated text outside the
    # plot frame instead of stacking on the centreline.
    ybox_w = plot_h                    # long edge → becomes the vertical run after rotate
    ybox_h = int(Inches(0.3))          # short edge → horizontal width in the gutter
    gutter_cx = left + pad_l // 2      # horizontal middle of the left gutter
    plot_cy = plot_t + plot_h // 2     # vertical middle of the plot
    yb = add_text(slide, gutter_cx - (ybox_w // 2),
                  plot_cy - (ybox_h // 2),
                  ybox_w, ybox_h, y_title, size=11.5, bold=True,
                  color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                  anchor=MSO_ANCHOR.MIDDLE)
    yb.text_frame.word_wrap = False    # keep the short title on one line, never stacked
    yb.rotation = 270

    # ── decide the highlight: explicit label, else the item highest on x+y ──
    hi_label = highlight
    if hi_label is None and items:
        hi_label = max(items, key=lambda p: float(p["x"]) + float(p["y"]))["label"]

    # ── plot items as dots, clamped to 0..1 so nothing escapes the frame ──
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
             Palette.GREY_600]
    mi = 0
    for it in items:
        fx = max(0.0, min(1.0, float(it["x"])))
        fy = max(0.0, min(1.0, float(it["y"])))
        cx = plot_l + int(plot_w * fx)
        cy = plot_b - int(plot_h * fy)        # y inverted: 1 = top
        # keep the dot fully inside the plot frame
        cx = max(plot_l + dot // 2, min(plot_r - dot // 2, cx))
        cy = max(plot_t + dot // 2, min(plot_b - dot // 2, cy))
        is_hi = (it["label"] == hi_label)
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = int(dot * 1.25) if is_hi else dot
        add_rect(slide, cx - d // 2, cy - d // 2, d, d,
                 fill=col, line=Palette.WHITE, line_w=Pt(1.25),
                 shape=MSO_SHAPE.OVAL)
        # label: to the right of the dot, nudged left near the right edge
        lab_w = int(Inches(1.5))
        near_right = cx + d // 2 + lab_w > plot_r
        if near_right:
            lx = cx - d // 2 - lab_w - int(Inches(0.05))
            align = PP_ALIGN.RIGHT
        else:
            lx = cx + d // 2 + int(Inches(0.05))
            align = PP_ALIGN.LEFT
        add_text(slide, lx, cy - int(Inches(0.13)), lab_w, int(Inches(0.26)),
                 it["label"], size=10.5, bold=is_hi,
                 color=(Palette.ACCENT if is_hi else Palette.GREY_900),
                 align=align, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "영향도와 실행 용이성이 모두 높은 '가격 개편'을 최우선으로 실행하라",
                     kicker="과제 우선순위", source="출처: 예시 데이터 (과제 6개)")
    add_matrix_2x2(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.5),
                   [{"label": "가격 개편",   "x": 0.82, "y": 0.88},
                    {"label": "구독 전환",   "x": 0.34, "y": 0.80},
                    {"label": "추천 알고리즘", "x": 0.28, "y": 0.58},
                    {"label": "배송 단축",   "x": 0.78, "y": 0.40},
                    {"label": "리뷰 개선",   "x": 0.66, "y": 0.24},
                    {"label": "오프라인 매장", "x": 0.22, "y": 0.18}],
                   x_title="실행 용이성  →", y_title="영향도  →",
                   quadrant_labels=["선택 검토", "빠른 성과", "장기 과제", "최우선"],
                   highlight="가격 개편")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "'가격 개편'은 영향도·실행 용이성이 모두 높아 즉시 착수 대상이다. "
                "'구독 전환'은 영향은 크나 실행이 어려워 단계적 추진이 필요하다.")
