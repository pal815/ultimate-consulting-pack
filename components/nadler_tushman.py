"""Nadler-Tushman Congruence Model — Inputs → Transformation → Outputs.

The classic organizational-fit framework: an open-system model where Inputs flow into a
Transformation process and out as Outputs. The heart is the Transformation block — four
components (Work/Task, People, Formal Structure, Informal/Culture) arranged in a 2x2 grid
and fully interconnected (four edges + two diagonals) with double-headed connectors, so
every component must "fit" every other. A small ACCENT (teal) hub at the crossing names the
single thing the model is about — 적합성(Congruence/Fit) — the one element the eye lands on;
the four components are equal peers in muted navy. Inputs and Outputs are quiet grey
pentagons feeding into and out of the transformation block (left→right open-system flow).
Self-contained autoshapes + connectors (no native chart) so it always renders.
"""
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical four transformation components: (key, Korean label, English caption). Placed in
# the 2x2 grid by add_nadler_tushman (see the layout block there): work top-left, people
# top-right, structure bottom-left, culture bottom-right.
_COMPONENTS = [
    ("work",      "과업",       "Work / Task"),               # top-left
    ("people",    "인력",       "People"),                    # top-right
    ("structure", "공식 조직",   "Formal Structure"),          # bottom-left
    ("culture",   "비공식 조직", "Informal / Culture"),         # bottom-right
]


def _comp_box(slide, left, top, width, height, ko, en, body, fill, ko_color,
              en_color, body_color):
    """One transformation component box: Korean label (bold) over an English caption,
    with an optional one-line summary underneath. Vertically centered, word-wrapped."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    sp = add_rect(slide, left, top, width, height, fill=fill)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ko
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = ko_color
    pe = tf.add_paragraph()
    pe.alignment = PP_ALIGN.CENTER
    re = pe.add_run()
    re.text = en
    re.font.size = Pt(9)
    re.font.name = FONT
    re.font.color.rgb = en_color
    if body:
        pb = tf.add_paragraph()
        pb.alignment = PP_ALIGN.CENTER
        pb.space_before = Pt(2)
        rb = pb.add_run()
        rb.text = body
        rb.font.size = Pt(9)
        rb.font.name = FONT
        rb.font.color.rgb = body_color
    return sp


def _both_arrows(connector):
    """Turn a straight connector into a double-headed link (arrowheads at both ends), so
    each component link reads as a two-way 'must fit' relationship. Built straight on the
    line element's XML — python-pptx exposes no head/tail-end setter for connectors."""
    ln = connector.line._get_or_add_ln()
    nsmap = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag in ("headEnd", "tailEnd"):
        el = ln.makeelement(nsmap + tag,
                            {"type": "triangle", "w": "med", "len": "med"})
        ln.append(el)


def _link(slide, x1, y1, x2, y2, color, weight, both=True):
    """A straight connector between two points, drawn behind the boxes. Double-headed
    (both=True) for the reinforcing 'fit' links inside the transformation block."""
    sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    int(x1), int(y1), int(x2), int(y2))
    sp.shadow.inherit = False
    sp.line.color.rgb = color
    sp.line.width = weight
    if both:
        _both_arrows(sp)
    return sp


def _flow(slide, x, y, w, h, ko, en, fill, ko_color, en_color):
    """A right-pointing pentagon (Inputs / Outputs) with a centered two-line label
    overlaid on its straight body so the arrowhead never clips the caption."""
    x, y, w, h = int(x), int(y), int(w), int(h)
    sp = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, x, y, w, h)
    sp.shadow.inherit = False
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1)
    adj = 0.5
    if len(sp.adjustments):
        sp.adjustments[0] = adj
    # Center the label on the straight body (left of the arrowhead), not the bbox.
    head = int(w * adj)
    body_w = max(int(Inches(0.4)), w - head)
    box = slide.shapes.add_textbox(x, y, body_w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = ko
    r.font.size = Pt(12); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = ko_color
    pe = tf.add_paragraph(); pe.alignment = PP_ALIGN.CENTER
    re = pe.add_run(); re.text = en
    re.font.size = Pt(8); re.font.name = FONT
    re.font.color.rgb = en_color
    return sp


def add_nadler_tushman(slide, left, top, width, height, components=None,
                       inputs=None, outputs=None, hub=None, colors=None):
    """Draw the Nadler-Tushman Congruence Model inside the (left, top, width, height) box.

    components: dict keyed by "work", "people", "structure", "culture"; each value is
        (ko_label, en_caption, one_line_summary). Placed in the 2x2 transformation grid
        (work TL, people TR, structure BL, culture BR) and fully interconnected.
    inputs: (ko_label, en_caption) for the left Inputs pentagon. Defaults to 투입 / Inputs.
    outputs: (ko_label, en_caption) for the right Outputs pentagon. Defaults to 산출 / Outputs.
    hub: (ko_label, en_caption) for the small central node naming what the four components
        must achieve. Defaults to 적합성 / Congruence. ACCENT — the lone highlight.

    Layout — three open-system stages flow left→right: Inputs pentagon, a framed
    Transformation block (four navy components in a 2x2 grid, fully interconnected with
    double-headed 'fit' links + a central ACCENT congruence hub), then an Outputs pentagon.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    components = components or {}
    inputs = inputs or ("투입", "Inputs")
    outputs = outputs or ("산출", "Outputs")
    hub = hub or ("적합성", "Congruence")

    # ── carve the box into three columns: Inputs | Transformation | Outputs ──
    # The two flow pentagons get narrow side columns; the transformation block takes the
    # wide center. Gaps let the chevron arrows breathe between stages.
    flow_w = int(min(width * 0.155, Inches(1.45)))
    gap = int(Inches(0.32))                       # gutter between each stage
    trans_l = left + flow_w + gap
    trans_w = width - 2 * (flow_w + gap)
    trans_r = trans_l + trans_w

    # ── stage labels along the top, so the three stages read as a process ──
    cap_h = int(Inches(0.3))
    add_text(slide, left, top, flow_w, cap_h, "투입", size=9, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.CENTER)
    add_text(slide, trans_l, top, trans_w, cap_h, "변환 과정  Transformation Process",
             size=9, bold=True, color=Palette.ACCENT, align=PP_ALIGN.CENTER)
    add_text(slide, trans_r + gap, top, flow_w, cap_h, "산출", size=9, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.CENTER)

    body_top = top + cap_h + int(Inches(0.08))
    body_h = top + height - body_top
    cy = int(body_top + body_h / 2)

    # ── transformation frame: a quiet enclosure that groups the four components ──
    fr_pad = int(Inches(0.16))
    add_rect(slide, trans_l, body_top, trans_w, body_h,
             fill=Palette.GREY_100, line=Palette.GREY_200, line_w=Pt(0.75))

    # ── 2x2 grid geometry for the four component boxes inside the frame ──
    inner_l = trans_l + fr_pad
    inner_t = body_top + fr_pad
    inner_w = trans_w - 2 * fr_pad
    inner_h = body_h - 2 * fr_pad
    col_gap = int(inner_w * 0.19)                 # central horizontal channel (for hub)
    row_gap = int(inner_h * 0.16)                 # central vertical channel
    bw = (inner_w - col_gap) // 2
    bh = (inner_h - row_gap) // 2
    cxc = int(inner_l + inner_w / 2)              # grid center x
    cyc = int(inner_t + inner_h / 2)              # grid center y

    # box top-left corners: TL, TR, BL, BR
    tl = (inner_l, inner_t)
    tr = (inner_l + bw + col_gap, inner_t)
    bl = (inner_l, inner_t + bh + row_gap)
    br = (inner_l + bw + col_gap, inner_t + bh + row_gap)

    # edge-midpoints where the 'fit' connectors attach, on the box borders.
    tl_r = (tl[0] + bw, tl[1] + bh // 2)          # right-center of TL
    tr_l = (tr[0], tr[1] + bh // 2)               # left-center of TR
    bl_r = (bl[0] + bw, bl[1] + bh // 2)          # right-center of BL
    br_l = (br[0], br[1] + bh // 2)               # left-center of BR
    tl_b = (tl[0] + bw // 2, tl[1] + bh)          # bottom-center of TL
    bl_t = (bl[0] + bw // 2, bl[1])               # top-center of BL
    tr_b = (tr[0] + bw // 2, tr[1] + bh)          # bottom-center of TR
    br_t = (br[0] + bw // 2, br[1])               # top-center of BR
    tl_br = (tl[0] + bw, tl[1] + bh)              # bottom-right corner of TL
    br_tl = (br[0], br[1])                        # top-left corner of BR
    tr_bl = (tr[0], tr[1] + bh)                   # bottom-left corner of TR
    bl_tr = (bl[0] + bw, bl[1])                   # top-right corner of BL

    # ── 'fit' edge connectors first, behind the boxes ──
    # Four edges (top, bottom, left, right pairs) at full weight. The two diagonals are
    # NOT drawn here: a full corner-to-corner diagonal would be occluded by the opaque navy
    # boxes and the central hub (QA: it read as 4 links, not 6). Instead the diagonals are
    # rendered AFTER the boxes/hub as short double-headed stubs in the four exposed corner
    # channels (each box corner ↔ the congruence hub), so all six 'fit' links read clearly.
    edge_clr = Palette.GREY_400
    edge_w = Pt(1.5)
    _link(slide, tl_r[0], tl_r[1], tr_l[0], tr_l[1], edge_clr, edge_w)       # TL↔TR (top)
    _link(slide, bl_r[0], bl_r[1], br_l[0], br_l[1], edge_clr, edge_w)       # BL↔BR (bottom)
    _link(slide, tl_b[0], tl_b[1], bl_t[0], bl_t[1], edge_clr, edge_w)       # TL↔BL (left)
    _link(slide, tr_b[0], tr_b[1], br_t[0], br_t[1], edge_clr, edge_w)       # TR↔BR (right)

    # ── four component boxes (muted navy peers) ──
    defaults = {k: (ko, en, "") for k, ko, en in _COMPONENTS}
    layout = [
        ("work",      tl[0], tl[1]),
        ("people",    tr[0], tr[1]),
        ("structure", bl[0], bl[1]),
        ("culture",   br[0], br[1]),
    ]
    for key, bx, by in layout:
        ko, en, body = components.get(key, defaults[key])
        _comp_box(slide, bx, by, bw, bh, ko, en, body,
                  fill=Palette.NAVY, ko_color=Palette.WHITE,
                  en_color=Palette.GREY_200, body_color=Palette.GREY_200)

    # ── central congruence hub (the lone ACCENT) — what the four must collectively achieve ──
    hub_w = int(min(col_gap + int(Inches(0.34)), Inches(1.4)))
    hub_h = int(min(row_gap + int(Inches(0.16)), Inches(1.0)))
    hub_l = int(cxc - hub_w / 2)
    hub_t = int(cyc - hub_h / 2)
    hsp = add_rect(slide, hub_l, hub_t, hub_w, hub_h, fill=Palette.ACCENT,
                   line=Palette.WHITE, line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
    tf = hsp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = hub[0]
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = Palette.WHITE
    pe = tf.add_paragraph()
    pe.alignment = PP_ALIGN.CENTER
    re = pe.add_run()
    re.text = hub[1]
    re.font.size = Pt(8)
    re.font.name = FONT
    re.font.color.rgb = Palette.GREY_100

    # ── the two diagonal 'fit' links, drawn ON TOP of the boxes/hub so they read ──
    # Each diagonal (TL↔BR, TR↔BL) is rendered as two short double-headed stubs sitting in
    # the exposed corner channels: from each box's inner corner to the congruence hub's edge.
    # The full diagonal is completed visually THROUGH the hub, so all six links read while
    # nothing is drawn across the opaque navy boxes (avoids chartjunk).
    diag_clr = Palette.GREY_400              # same weight/colour family as the edges
    diag_w = Pt(1.5)
    a = max(1, hub_w / 2)
    b = max(1, hub_h / 2)
    edge_margin = int(Inches(0.05))          # keep arrowheads off the white hub outline
    for corner in (tl_br, br_tl, tr_bl, bl_tr):
        dx = corner[0] - cxc
        dy = corner[1] - cyc
        denom = ((dx / a) ** 2 + (dy / b) ** 2) ** 0.5
        if denom <= 0:
            continue
        t = 1.0 / denom
        hx = cxc + dx * t                    # point on the hub ellipse toward this corner
        hy = cyc + dy * t
        dist = (dx * dx + dy * dy) ** 0.5    # nudge the hub end outward off the outline
        if dist > 0:
            hx += (dx / dist) * edge_margin
            hy += (dy / dist) * edge_margin
        _link(slide, corner[0], corner[1], hx, hy, diag_clr, diag_w)

    # ── Inputs / Outputs flow pentagons (quiet grey, feeding the open system) ──
    fl_h = int(body_h * 0.5)
    fl_t = int(cy - fl_h / 2)
    _flow(slide, left, fl_t, flow_w, fl_h, inputs[0], inputs[1],
          fill=Palette.GREY_600, ko_color=Palette.WHITE, en_color=Palette.GREY_100)
    _flow(slide, trans_r + gap, fl_t, flow_w, fl_h, outputs[0], outputs[1],
          fill=Palette.GREY_600, ko_color=Palette.WHITE, en_color=Palette.GREY_100)

    # ── flow arrows between the three stages (one-way: open-system throughput) ──
    arr_clr = Palette.GREY_400
    arr_w = Pt(2.0)
    _link(slide, left + flow_w, cy, trans_l, cy, arr_clr, arr_w, both=False)   # in → trans
    _link(slide, trans_r, cy, trans_r + gap, cy, arr_clr, arr_w, both=False)   # trans → out
    # the right-edge arrow needs a single head pointing into Outputs
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "네 조직 요소가 서로 맞아떨어질 때 비로소 전략이 성과로 전환된다",
                     kicker="내들러-터시먼 일치 모델", source="출처: 예시 데이터 · 4개 구성요소")
    add_nadler_tushman(
        slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
        components={
            "work":      ("과업", "Work / Task", "디지털 전환 핵심 업무"),
            "people":    ("인력", "People", "데이터 역량 보유 인재"),
            "structure": ("공식 조직", "Formal Structure", "애자일 조직·KPI 체계"),
            "culture":   ("비공식 조직", "Informal / Culture", "실험·학습 지향 문화"),
        },
        inputs=("투입", "Inputs"),
        outputs=("산출", "Outputs"),
        hub=("적합성", "Congruence"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "전략·조직구조만 바꿔선 성과가 따라오지 않는다. 과업·인력·공식 조직·문화가 "
                "서로 정합성을 이룰 때 투입이 비로소 기대한 산출로 전환된다.")
