"""Porter's Diamond (national / firm competitive advantage) — custom shapes.

Four determinants sit at the points of a diamond (rhombus): firm strategy, structure
& rivalry (top), factor conditions (left), demand conditions (right), and related &
supporting industries (bottom). Every determinant reinforces every other, so the four
are joined by double-headed connectors — the diamond edges plus the two diagonals — that
make the system mutually reinforcing. A small ACCENT (teal) hub in the middle names what
the system produces (national competitive advantage), the single thing the eye lands on;
the four determinants are equal peers in muted navy. Government and Chance hang off the
side as the two external influences that shift the whole diamond. Self-contained
autoshapes (no native chart) so it always renders.
"""
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical four determinants: (key, Korean label, English caption). Placed at the
# diamond points by add_porter_diamond (see the layout block there).
_DETERMINANTS = [
    ("strategy", "기업 전략·구조·경쟁", "Firm Strategy, Structure & Rivalry"),  # top
    ("factor",   "요소 조건",          "Factor Conditions"),                     # left
    ("demand",   "수요 조건",          "Demand Conditions"),                     # right
    ("related",  "연관·지원 산업",      "Related & Supporting Industries"),       # bottom
]


def _det_box(slide, left, top, width, height, ko, en, body, fill, ko_color,
             en_color, body_color):
    """One determinant box: Korean label (bold) over an English caption, with an
    optional one-line summary underneath. Vertically centered, word-wrapped."""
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
    re.font.size = Pt(8)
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
    """Turn a straight connector into a double-headed link (arrowheads at both ends),
    so each diamond edge reads as a two-way 'reinforces' relationship. Built straight on
    the line element's XML — python-pptx exposes no head/tail-end setter for connectors."""
    ln = connector.line._get_or_add_ln()
    nsmap = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag in ("headEnd", "tailEnd"):
        el = ln.makeelement(nsmap + tag,
                            {"type": "triangle", "w": "med", "len": "med"})
        ln.append(el)


def _link(slide, x1, y1, x2, y2, color, weight):
    """A double-headed straight connector between two points, drawn behind the boxes."""
    sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    int(x1), int(y1), int(x2), int(y2))
    sp.shadow.inherit = False
    sp.line.color.rgb = color
    sp.line.width = weight
    _both_arrows(sp)
    return sp


def add_porter_diamond(slide, left, top, width, height, determinants=None,
                       hub=None, government=None, chance=None, colors=None):
    """Draw Porter's Diamond inside the (left, top, width, height) box.

    determinants: dict keyed by "strategy", "factor", "demand", "related"; each value
        is (ko_label, en_caption, one_line_summary). Placed at the top / left / right /
        bottom points of the diamond respectively.
    hub: (ko_label, en_caption) for the small central node naming what the system
        produces. Defaults to 국가경쟁우위 / National Competitive Advantage. ACCENT.
    government: ko label for the Government side factor (left of the diamond). Set to
        None / "" to omit. chance: ko label for the Chance side factor (right). Both are
        external influences and read as muted grey pills wired into the system.

    Layout — the four determinants sit at the points of a diamond and are fully
    interconnected (four edges + two diagonals) with double-headed connectors, so every
    determinant reinforces every other. The lone ACCENT is the central hub.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    determinants = determinants or {}
    hub = hub or ("국가경쟁우위", "National Competitive Advantage")
    if government is None:
        government = "정부\nGovernment"
    if chance is None:
        chance = "기회\nChance"

    # Reserve side gutters for the Government / Chance external-factor pills so the
    # diamond itself stays centered in the remaining core width.
    has_gov = bool(government)
    has_chance = bool(chance)
    side_w = int(Inches(1.05))            # external-pill width
    gutter = int(side_w + Inches(0.18)) if (has_gov or has_chance) else 0
    core_l = left + (gutter if has_gov else 0)
    core_r = left + width - (gutter if has_chance else 0)
    core_w = core_r - core_l
    cx = int(core_l + core_w / 2)
    cy = int(top + height / 2)

    # Determinant box footprint. Top/bottom boxes are wider (they carry the longest
    # English captions); left/right a touch narrower so the diamond reads as wide as tall.
    tb_w = int(core_w * 0.46)             # top/bottom box width
    tb_h = int(height * 0.235)            # top/bottom box height
    lr_w = int(core_w * 0.40)             # left/right box width
    lr_h = int(height * 0.255)            # left/right box height

    # Diamond-point box positions (each centered on its axis).
    top_l = int(cx - tb_w / 2)
    top_t = top
    bot_l = int(cx - tb_w / 2)
    bot_t = int(top + height - tb_h)
    left_l = core_l
    left_t = int(cy - lr_h / 2)
    right_l = int(core_r - lr_w)
    right_t = int(cy - lr_h / 2)

    # Center hub (small — it is the label for the produced advantage, not a fifth force).
    hub_w = int(core_w * 0.235)
    hub_h = int(height * 0.155)
    hub_l = int(cx - hub_w / 2)
    hub_t = int(cy - hub_h / 2)

    # Edge-midpoints of each determinant box (where connectors attach), so links land on
    # the box borders instead of disappearing under the boxes.
    top_b = (cx, top_t + tb_h)                       # bottom-center of top box
    bot_tp = (cx, bot_t)                             # top-center of bottom box
    left_r = (left_l + lr_w, cy)                     # right-center of left box
    right_lf = (right_l, cy)                         # left-center of right box

    # ── connectors first, behind the boxes ──
    # Four diamond edges (strategy↔factor, strategy↔demand, factor↔related,
    # demand↔related) at full weight, plus the two diagonals (strategy↔related and
    # factor↔demand) lighter — together every determinant reinforces every other.
    edge_clr = Palette.GREY_400
    edge_w = Pt(1.5)
    diag_clr = Palette.GREY_200
    diag_w = Pt(1.25)

    # diagonals first (lighter, behind), so the heavier edges read on top
    _link(slide, top_b[0], top_b[1], bot_tp[0], bot_tp[1], diag_clr, diag_w)   # vertical
    _link(slide, left_r[0], left_r[1], right_lf[0], right_lf[1], diag_clr, diag_w)  # horiz

    _link(slide, top_b[0], top_b[1], left_r[0], left_r[1], edge_clr, edge_w)        # top–left
    _link(slide, top_b[0], top_b[1], right_lf[0], right_lf[1], edge_clr, edge_w)    # top–right
    _link(slide, bot_tp[0], bot_tp[1], left_r[0], left_r[1], edge_clr, edge_w)      # bottom–left
    _link(slide, bot_tp[0], bot_tp[1], right_lf[0], right_lf[1], edge_clr, edge_w)  # bottom–right

    # ── external side factors (drawn before determinant boxes so connectors sit behind) ──
    # Government and Chance are external influences on the whole diamond: muted grey pills
    # wired to the center hub with a single double-headed link each.
    pill_h = int(Inches(0.62))
    if has_gov:
        gl = left
        gt = int(cy - pill_h / 2)
        _link(slide, gl + side_w, cy, hub_l, cy, Palette.GREY_400, Pt(1.25))
        gsp = add_rect(slide, gl, gt, side_w, pill_h, fill=Palette.GREY_100,
                       line=Palette.GREY_400, line_w=Pt(0.75),
                       shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _fill_pill(gsp, government)
    if has_chance:
        cl = int(left + width - side_w)
        ct = int(cy - pill_h / 2)
        _link(slide, cl, cy, hub_l + hub_w, cy, Palette.GREY_400, Pt(1.25))
        csp = add_rect(slide, cl, ct, side_w, pill_h, fill=Palette.GREY_100,
                       line=Palette.GREY_400, line_w=Pt(0.75),
                       shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _fill_pill(csp, chance)

    # ── four determinant boxes (muted navy peers) ──
    defaults = {k: (ko, en, "") for k, ko, en in _DETERMINANTS}
    layout = [
        ("strategy", top_l, top_t, tb_w, tb_h),
        ("factor",   left_l, left_t, lr_w, lr_h),
        ("demand",   right_l, right_t, lr_w, lr_h),
        ("related",  bot_l, bot_t, tb_w, tb_h),
    ]
    for key, bl, bt, bw, bh in layout:
        ko, en, body = determinants.get(key, defaults[key])
        _det_box(slide, bl, bt, bw, bh, ko, en, body,
                 fill=Palette.NAVY, ko_color=Palette.WHITE,
                 en_color=Palette.GREY_200, body_color=Palette.GREY_200)

    # ── center hub (the lone ACCENT) — what the diamond collectively produces ──
    hub_ko, hub_en = hub
    hsp = add_rect(slide, hub_l, hub_t, hub_w, hub_h, fill=Palette.ACCENT,
                   line=Palette.WHITE, line_w=Pt(1.5))
    tf = hsp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = hub_ko
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = Palette.WHITE
    pe = tf.add_paragraph()
    pe.alignment = PP_ALIGN.CENTER
    re = pe.add_run()
    re.text = hub_en
    re.font.size = Pt(7.5)
    re.font.name = FONT
    re.font.color.rgb = Palette.GREY_100

    return left, top, width, height


def _fill_pill(shape, text):
    """Center a (possibly two-line) label inside an external-factor pill."""
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = line
        r.font.size = Pt(10 if i == 0 else 7.5)
        r.font.bold = (i == 0)
        r.font.name = FONT
        r.font.color.rgb = Palette.GREY_900 if i == 0 else Palette.GREY_600


def demo(slide):
    add_action_title(slide, "네 결정요인이 서로를 강화할 때 비로소 지속 가능한 국가경쟁우위가 만들어진다",
                     kicker="포터의 다이아몬드", source="출처: 예시 데이터 · 4개 결정요인")
    add_porter_diamond(
        slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
        determinants={
            "strategy": ("기업 전략·구조·경쟁", "Firm Strategy, Structure & Rivalry",
                         "치열한 내수 경쟁이 혁신 견인"),
            "factor": ("요소 조건", "Factor Conditions",
                       "고급 R&D 인력·인프라 강점"),
            "demand": ("수요 조건", "Demand Conditions",
                       "까다로운 선도 수요가 품질 압박"),
            "related": ("연관·지원 산업", "Related & Supporting Industries",
                        "부품·장비 클러스터 집적"),
        },
        hub=("국가경쟁우위", "National Competitive Advantage"),
        government="정부\nGovernment",
        chance="기회\nChance")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "한 요소만 뛰어나선 우위가 지속되지 않는다. 까다로운 내수 수요와 치열한 경쟁이 "
                "기업의 혁신을 압박하고, 연관 산업·요소 조건이 이를 뒷받침하는 선순환을 만들어야 한다.")
