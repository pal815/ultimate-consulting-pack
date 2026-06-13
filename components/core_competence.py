"""Core-competence tree (Hamel & Prahalad) — roots → trunk → branches, built bottom-up.

Hamel & Prahalad's metaphor of the corporation as a tree: the ROOT SYSTEM is the firm's
core competencies — the few hard-to-imitate skill bundles that nourish everything above.
They feed up through the TRUNK of CORE PRODUCTS (the platforms/components those skills
yield), which in turn branch into the END PRODUCTS / business units that customers actually
see. Competitive advantage is grown from the roots up, so the diagram is read bottom→top:
sustainable strength lives underground, not in the visible canopy.

The core competencies carry the message in ACCENT (the source of advantage); the trunk and
branches recede to navy/greys so the eye is pulled down to the roots (data-ink discipline).
Connectors are thin rectangles (no native connectors) so the tree stays self-contained and
clean; the soil line is a single hairline rule separating the visible firm from its roots.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _node(slide, x, y, w, h, title, sub, fill, title_color, sub_color,
          title_size=11.5, sub_size=9, line=None, line_w=Pt(1),
          shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    """One tree node: bold title centered, optional muted sub-line beneath it.

    A ROUNDED_RECTANGLE reads as an organic leaf/cell, distinct from the hard-edged
    bars of the chart components; the corner radius is dialled small so it stays crisp.
    """
    sp = slide.shapes.add_shape(shape, int(x), int(y), int(w), int(h))
    sp.shadow.inherit = False
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = line_w
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE and len(sp.adjustments):
        try:
            sp.adjustments[0] = 0.14
        except (IndexError, ValueError):
            pass
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(3)); tf.margin_right = int(Pt(3))
    tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = title_color
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = sub
        r2.font.size = Pt(sub_size); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return sp


def _norm(item):
    """Normalize a node spec to a (title, sub) pair."""
    if isinstance(item, (tuple, list)):
        return item[0], (item[1] if len(item) > 1 else None)
    return item, None


def add_core_competence(slide, left, top, width, height, competencies,
                        core_products, businesses, colors=None,
                        soil_label="핵심역량 = 경쟁우위의 뿌리",
                        gap=Pt(6)):
    """Draw a Hamel-Prahalad core-competence tree inside the (left, top, width, height) box.

    The three layers are stacked bottom→top to mirror the tree metaphor:
        competencies  — ROOTS (bottom band): the firm's core competencies, the ACCENT message.
        core_products — TRUNK (middle band): platforms/components grown from the competencies.
        businesses    — BRANCHES (top band): the end products / business units customers see.

    Each layer is a list of str or (title, sub) pairs. The bands are joined by thin rectangle
    connectors: roots fan up into a single trunk gutter, the trunk fans up into the branches —
    so advantage visibly flows from the roots through the platforms into the businesses.
    soil_label: caption on the hairline "soil line" dividing the visible firm from its roots.
    gap: horizontal hairline gap between sibling nodes within a band.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)

    comp = [_norm(c) for c in competencies]
    core = [_norm(c) for c in core_products]
    biz = [_norm(b) for b in businesses]

    # ── vertical split (top→bottom): branches band · trunk band · roots band ──────
    # Branches get the most room (the visible canopy holds the most boxes); the trunk
    # is a slim platform strip; the roots band anchors the foot and carries the message.
    band_gap = int(height * 0.085)                 # vertical gutter that holds the connectors
    branch_h = int(height * 0.30)
    root_h = int(height * 0.26)
    trunk_h = int(height * 0.18)
    # distribute the two connector gutters between the three bands
    branch_top = top
    trunk_top = branch_top + branch_h + band_gap
    root_top = trunk_top + trunk_h + band_gap
    # if rounding overshoots the box, pin the roots band to the bottom edge
    root_top = min(root_top, top + height - root_h)

    cx_mid = left + width // 2                       # the tree's vertical centerline
    lw = max(1, int(Pt(1.6)))                        # connector thickness

    def _row(items, y, h, fill, title_c, sub_c, line, max_w=None):
        """Lay `items` as an evenly spaced, centered row; return list of node centers (x)."""
        n = max(1, len(items))
        cell = (width - gap * (n - 1)) // n
        if max_w:
            cell = min(cell, int(max_w))
        block_w = cell * n + gap * (n - 1)
        x0 = left + (width - block_w) // 2           # center the row in the box
        centers = []
        for i, (title, sub) in enumerate(items):
            x = x0 + i * (cell + gap)
            _node(slide, x, y, cell, h, title, sub, fill, title_c, sub_c, line=line)
            centers.append(int(x + cell / 2))
        return centers

    # ── trunk: a single central CORE-PRODUCTS platform spanning the middle band ──
    # The trunk is the conduit; it stays navy (structural), never the accent. One wide
    # node reads as the literal trunk even when several core products are listed.
    multi_core = len(core) > 1
    # Multi-node trunks need a wider column so longest Korean names (e.g. 6-char
    # "초정밀 액추에이터") fit on one line; single-node trunk stays compact.
    trunk_cap = 0.46 if multi_core else 0.5
    trunk_floor = Inches(3.4) if multi_core else Inches(2.6)
    trunk_w = int(min(width * trunk_cap, max(trunk_floor, width * 0.34)))
    trunk_x = cx_mid - trunk_w // 2
    if len(core) <= 1:
        title, sub = core[0] if core else ("핵심제품", None)
        _node(slide, trunk_x, trunk_top, trunk_w, trunk_h, title, sub,
              Palette.NAVY, Palette.WHITE, Palette.GREY_200, title_size=12, line=Palette.WHITE)
        trunk_tops = trunk_bots = [cx_mid]
    else:
        # multiple core products sit side by side, packed into the trunk column
        nc = len(core)
        sub_gap = int(Pt(4))
        sub_cell = (trunk_w - sub_gap * (nc - 1)) // nc
        trunk_tops = []
        for i, (title, sub) in enumerate(core):
            x = trunk_x + i * (sub_cell + sub_gap)
            _node(slide, x, trunk_top, sub_cell, trunk_h, title, sub,
                  Palette.NAVY, Palette.WHITE, Palette.GREY_200, title_size=10, line=Palette.WHITE)
            trunk_tops.append(int(x + sub_cell / 2))
        trunk_bots = trunk_tops

    # ── branches (top): end products / business units — muted grey leaves ─────────
    branch_cx = _row(biz, branch_top, branch_h, Palette.GREY_600,
                     Palette.WHITE, Palette.GREY_100, line=Palette.WHITE)

    # ── roots (bottom): core competencies — the ACCENT message, the source band ──
    root_cx = _row(comp, root_top, root_h, Palette.ACCENT,
                   Palette.WHITE, Palette.WHITE, line=Palette.WHITE,
                   max_w=Inches(3.2))

    # ── connectors: roots → trunk (up the stem), trunk → branches (fan to leaves) ─
    # Drawn before nothing else overlaps; nodes already sit on top since they were
    # created first. We add the rules last so their square ends tuck under the boxes.
    def _vrule(x, y0, y1):
        if y1 > y0:
            add_rect(slide, int(x - lw / 2), int(y0), lw, int(y1 - y0), fill=Palette.GREY_400)

    def _hrule(x0, x1, y):
        a, b = (x0, x1) if x1 >= x0 else (x1, x0)
        add_rect(slide, int(a), int(y - lw / 2), max(lw, int(b - a)), lw, fill=Palette.GREY_400)

    # roots → trunk: each root stem rises to a collector bus just below the trunk,
    # then a single stem climbs into the trunk centerline (the taproot into the trunk).
    root_bus_y = trunk_top + trunk_h + int(band_gap * 0.5)
    for rx in root_cx:
        _vrule(rx, root_top, root_bus_y)
    if root_cx:
        _hrule(min(root_cx), max(root_cx), root_bus_y)
    _vrule(cx_mid, trunk_top + trunk_h, root_bus_y)     # taproot into trunk base

    # trunk → branches: a collector bus just above the trunk feeds each branch leaf.
    branch_bus_y = branch_top + branch_h + int(band_gap * 0.5)
    _vrule(cx_mid, branch_bus_y, trunk_top)             # stem from trunk top up to the bus
    if branch_cx:
        _hrule(min(branch_cx + [cx_mid]), max(branch_cx + [cx_mid]), branch_bus_y)
        for bx in branch_cx:
            _vrule(bx, branch_bus_y, branch_top + branch_h)

    # ── soil line: a hairline rule + caption dividing the visible firm from its roots ─
    soil_y = root_top - int(band_gap * 0.42)
    add_rect(slide, left, int(soil_y - Pt(0.6)), width, Pt(1.2), fill=Palette.GREY_400)
    if soil_label:
        add_text(slide, left, int(soil_y + Pt(2)), width, int(Inches(0.22)), soil_label,
                 size=9, bold=True, color=Palette.ACCENT, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "두 개의 핵심역량이 모든 사업의 경쟁우위를 떠받치고 있다",
                     kicker="핵심역량", source="출처: 예시 데이터 · Hamel & Prahalad")
    # ROOTS(역량) → TRUNK(핵심제품) → BRANCHES(사업): 2 → 2 → 4
    competencies = [
        ("정밀 광학 설계", "Optics"),
        ("초소형 정밀 제어", "Micro-control"),
    ]
    core_products = [
        ("고해상 렌즈 모듈", "Lens Module"),
        ("초정밀 액추에이터", "Actuator"),
    ]
    businesses = [
        ("스마트폰 카메라", "Mobile"),
        ("의료 내시경", "Medical"),
        ("차량 센서", "Automotive"),
        ("산업용 검사기", "Industrial"),
    ]
    add_core_competence(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        competencies, core_products, businesses)
    add_legend(slide, MARGIN, Inches(6.55),
               ["핵심역량 (뿌리)", "핵심제품 (줄기)", "사업 (가지)"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_600])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "눈에 보이는 사업이 아니라 그 아래 두 핵심역량이 경쟁우위의 원천이다. "
                "역량에 우선 투자해 신규 사업으로 가지를 뻗어라.")
