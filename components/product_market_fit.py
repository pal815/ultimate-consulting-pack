"""제품-시장 적합성 피라미드 (Rachleff/Olsen Product-Market Fit Pyramid).

A five-layer pyramid that frames product-market fit as a stack: the bottom three layers
describe the MARKET (Target Customer → Underserved Needs → Value Proposition) and the top
two describe the PRODUCT (Feature Set → UX) built to serve that market. Fit is achieved
bottom-up — you cannot pick features before you know the underserved need, and you cannot
name the need before you know the customer — so the layers stack from a wide base
(Target Customer) up to a narrow apex (UX), tracing one clean triangle. The hinge layer,
Value Proposition, is where market meets product and is the heart of fit; it carries the
message in ACCENT while the other layers recede to navy/greys (data-ink discipline). A thin
left bracket splits the stack into its two halves — MARKET (bottom three) and PRODUCT (top
two) — the signature that makes the framework instantly recognizable. Layers are TRAPEZOID
autoshapes (the base a RECTANGLE), centered and stacked with a hairline gap; an optional
per-layer note sits in the right gutter, joined by a thin leader rule.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)

# Canonical PMF layers, ordered BASE→APEX (bottom→top): (Korean label, English caption).
# Bottom three = MARKET, top two = PRODUCT. Index 2 (Value Proposition) is the hinge.
_LAYERS = [
    ("목표 고객", "Target Customer"),
    ("충족되지 않은 니즈", "Underserved Needs"),
    ("가치 제안", "Value Proposition"),
    ("기능 집합", "Feature Set"),
    ("사용자 경험", "UX"),
]
_HINGE = 2          # Value Proposition — where market meets product (the heart of fit)
_MARKET_TOP = 2     # layers 0..2 (inclusive) are MARKET; layers 3.. are PRODUCT


def _layer_text(sp, title, sub=None, title_size=13, color=None, sub_color=None):
    """Center a bold layer title (and optional muted sub-line) inside an autoshape."""
    color = color or Palette.WHITE
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(3)); tf.margin_right = int(Pt(3))
    tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(9.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color or Palette.GREY_200
    return sp


def _bracket(slide, x, y_top, y_bot, label, color):
    """A thin left-side bracket spanning [y_top, y_bot] with a rotated label.

    The bracket is a hairline vertical rule with short inward ticks at top and bottom (drawn
    as thin rects); the label sits to its left, rotated 270° to read bottom-up so it hugs the
    stack without stealing horizontal room. The text box is sized so that — after rotation —
    it spans the full bracket height and is comfortably tall enough that the label never wraps.
    """
    y_top, y_bot = int(y_top), int(y_bot)
    arm = int(Inches(0.1))              # length of the top/bottom inward ticks
    bar_w = int(Pt(1.4))
    # vertical spine
    add_rect(slide, x, y_top, bar_w, y_bot - y_top, fill=color)
    # top + bottom ticks pointing toward the pyramid (to the right)
    add_rect(slide, x, y_top, arm, bar_w, fill=color)
    add_rect(slide, x, int(y_bot - bar_w), arm, bar_w, fill=color)
    # rotated label to the LEFT of the spine. Pre-rotation the box is wide (becomes the
    # bracket's vertical span) and short (becomes the horizontal room); a 270° rotation about
    # the box center then lays the text vertically, centered on the span. Width = span height,
    # height = label band; both anchors centered so a single short word sits clean and centred.
    span = y_bot - y_top
    band = int(Inches(0.30))            # rotated → horizontal thickness of the label
    cx = int(x - Inches(0.04) - band // 2)
    cy = (y_top + y_bot) // 2
    box = add_text(slide, int(cx - span // 2), int(cy - band // 2),
                   span, band, label, size=12, bold=True, color=color,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    box.text_frame.word_wrap = False
    box.rotation = 270


def add_pmf_pyramid(slide, left, top, width, height, layers=None, colors=None,
                    highlight=None, apex_frac=0.30, gap=Pt(4), notes=True,
                    brackets=True):
    """Draw the product-market fit pyramid inside the (left, top, width, height) box.

    layers: list ordered BASE→APEX (bottom→top, i.e. Target Customer → … → UX). Each item
        is either a str (title) or a tuple of (title, sub) or (title, sub, note):
          title — the layer label drawn inside the shape (bold)
          sub   — optional muted second line inside the shape (English caption)
          note  — optional descriptive text shown in the right gutter
        Defaults to the canonical five PMF layers with English sub-labels.
    highlight: index (in BASE→APEX order) of the layer drawn in ACCENT (default the hinge
        layer, Value Proposition — where market meets product); the rest mute to navy/greys.
    apex_frac: width of the apex's flat top edge as a fraction of the base width; sets how
        sharp the taper is (smaller = pointier). The whole stack sits on one linear slope so
        the layer edges line up into a single clean triangle.
    gap: vertical hairline gap between layers.
    notes: if True, render each layer's note in the right gutter with a leader rule.
    brackets: if True, draw the MARKET (bottom three) / PRODUCT (top two) split brackets on
        the left — the signature of the PMF pyramid.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    layers = layers or _LAYERS
    colors = colors or SERIES
    gap = int(gap)
    n = max(1, len(layers))
    if highlight is None:
        highlight = min(_HINGE, n - 1)          # Value Proposition — the hinge of fit

    # ── normalize layers to (title, sub, note) triples ────────────────────────
    norm = []
    have_notes = False
    for ly in layers:
        if isinstance(ly, (tuple, list)):
            title = ly[0]
            sub = ly[1] if len(ly) > 1 else None
            note = ly[2] if len(ly) > 2 else None
        else:
            title, sub, note = ly, None, None
        if note:
            have_notes = True
        norm.append((title, sub, note))
    show_notes = notes and have_notes

    # ── carve a LEFT gutter for the market/product brackets and a RIGHT gutter for
    # the per-layer notes (each only when needed) ─────────────────────────────
    show_brackets = brackets and n >= 2
    brk_w = int(Inches(0.62)) if show_brackets else 0
    note_w = int(min(width * 0.32, Inches(3.5))) if show_notes else 0
    note_gap = int(Inches(0.18)) if show_notes else 0
    pyr_w = width - brk_w - note_w - note_gap   # width the triangle itself spans
    pyr_left = left + brk_w                      # triangle starts right of the bracket
    base_cx = pyr_left + pyr_w // 2              # the triangle's vertical centerline

    # ── each layer gets an equal-height band; widths sit on ONE linear ramp so the outer
    # edges form a single continuous slope. The pyramid points UP, so the BASE (layer 0,
    # Target Customer) is widest and the APEX (last layer, UX) is narrowest. Width at
    # vertical depth d measured FROM THE APEX (0 = apex top edge … n = base bottom edge):
    # w(d) = top_w + (base_w - top_w) * d/n. Layer i (base→apex) is drawn at depth
    # (n-1-i) from the apex, spanning top edge → bottom edge; adjacent layers share an edge
    # exactly, so there is no ledge. The apex keeps a small flat top (apex_frac of the base)
    # so the UX label stays readable.
    row = (height - gap * (n - 1)) // n
    base_w = pyr_w
    top_w = int(base_w * max(0.12, min(0.9, apex_frac)))

    def w_at(depth):
        return int(top_w + (base_w - top_w) * depth / n)

    # muted ramp for the supporting layers (navy/greys); the hinge layer gets ACCENT
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
           Palette.GREY_600, Palette.GREY_400]

    # remember each layer's vertical band so the brackets can span the right rows
    bands = [None] * n

    for i, (title, sub, note) in enumerate(norm):
        depth = n - 1 - i            # 0 = apex (last layer) … n-1 = base (first layer)
        w_top = w_at(depth)          # this layer's upper edge (narrower)
        w_bot = w_at(depth + 1)      # this layer's lower edge (wider)
        # rows are laid out top→bottom on screen: apex (i = n-1) at the top row.
        y = top + (n - 1 - i) * (row + gap)
        x = base_cx - w_bot // 2     # position by the wider (bottom) edge, then center
        bands[i] = (y, y + row)

        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[depth % len(mut)]

        # pick a sub-line colour that actually contrasts with THIS layer's fill: on the
        # dark layers (navy / dark-grey / accent) a light grey reads as crisp white-on-dark,
        # but on a light layer (e.g. GREY_400) that same light grey washes out — there it
        # must flip to a mid/dark navy-grey so its contrast matches the other layers.
        lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
        sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200

        if depth == n - 1:
            # base: a plain rectangle (the market foundation — Target Customer)
            sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w_bot, row)
        else:
            # apex + middle layers: a trapezoid widening downward. TRAPEZOID narrows toward
            # the TOP; adjustments[0] is the top-edge inset as a fraction of width — set it
            # to this layer's (w_bot - w_top) gap so the slope is exact and continuous.
            sp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w_bot, row)
            try:
                inset = max(0.0, min(0.5, (w_bot - w_top) / (2.0 * w_bot)))
                sp.adjustments[0] = inset
            except (IndexError, ValueError):
                pass

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # label centered inside the shape (the trapezoid's bottom width gives room)
        ts = 13 if is_msg else 12
        _layer_text(sp, title, sub, title_size=ts, color=Palette.WHITE,
                    sub_color=sub_c)

        # ── right-gutter note + leader rule from the layer's right edge ────────
        if show_notes and note:
            cy = int(y + row / 2)
            # leader leaves the layer's right edge at its vertical mid-height; the layer
            # tapers, so the edge x at mid-height is the average of top/bottom edges.
            edge_x = int(base_cx + (w_top + w_bot) / 4.0)
            note_x = pyr_left + pyr_w + note_gap
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), note_x - edge_x), Pt(1.2),
                     fill=Palette.ACCENT if is_msg else Palette.GREY_400)
            add_text(slide, note_x, y, note_w, row, note,
                     size=10.5, color=Palette.ACCENT if is_msg else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── MARKET / PRODUCT split brackets on the left ───────────────────────────
    if show_brackets:
        spine_x = int(left + brk_w - Inches(0.12))
        mkt_top = min(_MARKET_TOP, n - 1)        # highest MARKET layer index (base→apex)
        # MARKET spans layers 0..mkt_top → screen rows from that layer's top down to the base
        mk_y_top = bands[mkt_top][0]
        mk_y_bot = bands[0][1]
        _bracket(slide, spine_x, mk_y_top, mk_y_bot, "시장", Palette.GREY_600)
        # PRODUCT spans layers mkt_top+1..n-1 (top of the stack), only if any exist
        if mkt_top + 1 <= n - 1:
            pr_y_top = bands[n - 1][0]
            pr_y_bot = bands[mkt_top + 1][1]
            _bracket(slide, spine_x, pr_y_top, pr_y_bot, "제품", Palette.NAVY)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "고객·니즈·가치 제안의 시장 토대 위에 제품을 쌓아야 제품-시장 적합성에 이른다",
                     kicker="제품-시장 적합성 피라미드",
                     source="출처: 예시 데이터 · Rachleff/Olsen Product-Market Fit Pyramid")
    # BASE → APEX (아래 → 위): (한글 라벨, 영문 캡션, 우측 설명) — 5개 층
    layers = [
        ("목표 고객", "Target Customer",
         "제품이 겨냥하는 핵심 고객군 — 모든 의사결정의 출발점"),
        ("충족되지 않은 니즈", "Underserved Needs",
         "기존 대안이 풀지 못한, 고객이 절실히 원하는 미충족 과제"),
        ("가치 제안", "Value Proposition",
         "시장과 제품이 만나는 지점 — 미충족 니즈를 푸는 우리만의 약속"),
        ("기능 집합", "Feature Set",
         "가치 제안을 실현하는 핵심 기능과 우선순위"),
        ("사용자 경험", "UX",
         "기능을 고객이 실제로 체감하는 방식 — 적합성의 최종 검증면"),
    ]
    add_pmf_pyramid(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                    layers, highlight=2)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "적합성은 아래에서 위로 만들어진다. 고객과 미충족 니즈를 먼저 검증해 "
                "가치 제안을 못박은 뒤에야 기능과 UX를 설계하라. 순서를 뒤집으면 "
                "잘 만든 제품도 시장을 비껴간다.")
