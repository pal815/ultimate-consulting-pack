"""Decision tree — a choice evaluated under uncertainty by expected value.

The canonical decision-analysis idiom, laid out left→right: a DECISION node (a square) on
the left splits into the alternatives under consideration; each alternative leads to a CHANCE
node (a circle) whose probability-weighted branches fan out to the OUTCOME payoffs at the
leaves. Probabilities ride on the chance branches and payoffs sit in the leaf boxes, so the
expected-value arithmetic is explicit. The recommended alternative — the branch with the
highest expected value — carries the message in teal ACCENT (square edge, chance circle, and
its outcome leaves); the rival alternatives are muted navy/greys (data-ink discipline).
Connectors are thin rectangles (no native connectors) so the tree stays self-contained.

Alternative spec (list of dicts), top→bottom:
    {"label": str, "ev": str?, "outcomes": [{"label": str, "payoff": str?, "p": str?}, ...]}
  - ``ev`` is a pre-formatted expected-value caption shown under the chance circle (e.g. "₩4.2억").
  - each outcome's ``p`` is a pre-formatted probability shown on its branch (e.g. "60%").
  - ``payoff`` is the outcome's value, shown under its label in the leaf box.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _branch(slide, x1, y1, x2, y2, thick, color, p=None):
    """A straight diagonal branch from (x1, y1) to (x2, y2), drawn as a native connector
    (the library connector idiom for non-axis-aligned links). An optional probability
    caption ``p`` rides just above the branch's midpoint."""
    x1, y1, x2, y2 = int(x1), int(y1), int(x2), int(y2)
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    cn.shadow.inherit = False
    cn.line.color.rgb = color
    cn.line.width = int(thick)
    if p:
        # probability label hugging the upper side of the branch midpoint
        cx = int((x1 + x2) / 2)
        cy = int((y1 + y2) / 2)
        lw = int(Inches(0.62))
        add_text(slide, int(cx - lw / 2), int(cy - Inches(0.26)), lw, int(Inches(0.22)),
                 p, size=9, bold=True, color=color,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _decision(slide, x, y, s, label, fill, line=None):
    """The decision node: a square (the choice the manager controls), centered label."""
    add_rect(slide, x, y, s, s, fill=fill, line=line, line_w=Pt(1.25),
             shape=MSO_SHAPE.RECTANGLE)
    add_text(slide, int(x - Inches(0.05)), int(y + s + Pt(2)),
             int(s + Inches(0.1)), int(Inches(0.3)), label, size=10, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def _chance(slide, cx, cy, d, label, ev, fill, ev_color):
    """A chance node: a circle (an event outside the manager's control) centered on
    (cx, cy), with the alternative's name to its left-top and its expected value beneath."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=Palette.WHITE, line_w=Pt(1.25),
             shape=MSO_SHAPE.OVAL)
    # alternative label above the circle; expected value caption below it
    add_text(slide, int(cx - Inches(0.95)), int(y - Inches(0.30)),
             int(Inches(1.9)), int(Inches(0.26)), label, size=11, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    if ev:
        add_text(slide, int(cx - Inches(0.95)), int(y + d + Pt(1)),
                 int(Inches(1.9)), int(Inches(0.26)), ev, size=10, bold=True,
                 color=ev_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def _leaf(slide, x, y, w, h, label, payoff, fill, line, label_color, payoff_color):
    """An outcome payoff leaf: a small box with the outcome name and its payoff value."""
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1))
    if payoff:
        lh = int(h * 0.54)
        add_text(slide, int(x + Inches(0.06)), int(y + h * 0.12), int(w - Inches(0.12)), lh,
                 label, size=10, bold=True, color=label_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, int(x + Inches(0.06)), int(y + h * 0.12) + lh,
                 int(w - Inches(0.12)), int(h * 0.34), payoff, size=11, bold=True,
                 color=payoff_color, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    else:
        add_text(slide, int(x + Inches(0.06)), y, int(w - Inches(0.12)), h, label,
                 size=10, bold=True, color=label_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def add_decision_tree(slide, left, top, width, height, decision, alternatives,
                      highlight=0, colors=None, row_gap=Inches(0.14)):
    """Draw a left→right decision tree inside the (left, top, width, height) box.

    decision: str — the label under the decision square (the choice being made).
    alternatives: list of alternative dicts (see module docstring), laid top→bottom. Each
        alternative is a chance node whose outcome branches fan to the payoff leaves.
    highlight: index into ``alternatives`` drawn in ACCENT (the recommended branch — the
        decision square's edge, that chance circle, its branches and leaves); the rivals are
        muted navy/greys. row_gap: vertical gap between sibling outcome leaves.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    row_gap = int(row_gap)
    na = len(alternatives)
    total_leaves = sum(max(1, len(a.get("outcomes", []))) for a in alternatives) or 1

    # ── three columns: decision square | chance circles | outcome leaves ──────────
    sq_s = int(min(Inches(0.62), height * 0.16))          # decision square side
    circ_d = int(min(Inches(0.56), height * 0.15))        # chance circle diameter
    leaf_w = int(min(width * 0.30, Inches(2.6)))          # outcome leaf width
    # x anchors: square at the far left (vertically centered), circles in a mid band,
    # leaves flush right. Generous gutters carry the diagonal branches + probabilities.
    x_sq = left
    x_circ = int(left + width * 0.34)                     # center-x of the chance circles
    x_leaf = left + width - leaf_w

    # ── outcome leaves drive all vertical layout: equal slots down the full height ──
    leaf_h = (height - row_gap * (total_leaves - 1)) // total_leaves
    leaf_h = min(leaf_h, int(Inches(0.72)))               # keep leaves from ballooning
    row = leaf_h + row_gap

    # muted palette for the rival alternatives (navy/greys); ACCENT for the recommendation
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_900, Palette.NAVY, Palette.GREY_600]
    thick = int(Pt(1.4))
    line_grey = Palette.GREY_400

    # chance-circle centers, one per alternative, centered on each alt's block of leaves
    alt_cys = []
    leaf_idx = 0
    for a in alternatives:
        k = max(1, len(a.get("outcomes", [])))
        block_top = top + leaf_idx * row
        block_bot = block_top + k * row - row_gap
        alt_cys.append(int((block_top + block_bot) / 2))
        leaf_idx += k

    # decision square: vertically centered across all alternatives
    dec_cy = int((min(alt_cys) + max(alt_cys)) / 2)
    sq_y = int(dec_cy - sq_s / 2)
    hi_color = Palette.ACCENT

    # ── 1) branches first, so nodes sit cleanly on top of the line ends ────────────
    # decision → chance: from the square's right edge to each chance circle's left edge
    for ai, a_cy in enumerate(alt_cys):
        is_hi = (ai == highlight)
        _branch(slide, x_sq + sq_s, dec_cy, int(x_circ - circ_d / 2), a_cy,
                thick, hi_color if is_hi else line_grey)

    # chance → outcomes: from each circle's right edge to each outcome leaf's left edge
    leaf_idx = 0
    for ai, a in enumerate(alternatives):
        is_hi = (ai == highlight)
        outs = a.get("outcomes", [])
        k = max(1, len(outs))
        a_cy = alt_cys[ai]
        for oi in range(k):
            o = outs[oi] if oi < len(outs) else {}
            l_y = top + (leaf_idx + oi) * row
            l_cy = int(l_y + leaf_h / 2)
            _branch(slide, int(x_circ + circ_d / 2), a_cy, x_leaf, l_cy,
                    thick, hi_color if is_hi else line_grey,
                    p=o.get("p") if isinstance(o, dict) else None)
        leaf_idx += k

    # ── 2) outcome leaves on top of their branches ─────────────────────────────────
    leaf_idx = 0
    for ai, a in enumerate(alternatives):
        is_hi = (ai == highlight)
        outs = a.get("outcomes", [])
        k = max(1, len(outs))
        for oi in range(k):
            o = outs[oi] if oi < len(outs) else {}
            o_label = o.get("label", "") if isinstance(o, dict) else str(o)
            o_payoff = o.get("payoff") if isinstance(o, dict) else None
            l_y = top + (leaf_idx + oi) * row
            # recommended leaves: ACCENT outline; rivals: quiet grey outline
            _leaf(slide, x_leaf, l_y, leaf_w, leaf_h, o_label, o_payoff,
                  fill=Palette.GREY_100, line=hi_color if is_hi else Palette.GREY_200,
                  label_color=Palette.GREY_900,
                  payoff_color=hi_color if is_hi else Palette.GREY_600)
        leaf_idx += k

    # ── 3) chance circles on top, then the decision square ─────────────────────────
    for ai, a in enumerate(alternatives):
        is_hi = (ai == highlight)
        a_fill = hi_color if is_hi else mut[ai % len(mut)]
        _chance(slide, x_circ, alt_cys[ai], circ_d, a.get("label", ""), a.get("ev"),
                fill=a_fill, ev_color=hi_color if is_hi else Palette.GREY_600)

    _decision(slide, x_sq, sq_y, sq_s, decision,
              fill=Palette.INK, line=hi_color)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "신공장 직접 투자가 위탁생산 대비 기대수익이 높아 우선 추진해야 한다",
                     kicker="의사결정 트리 · 생산능력 확충", source="출처: 예시 데이터 · 기대값 분석")
    decision = "생산능력\n확충"
    alternatives = [
        {"label": "신공장 직접 투자", "ev": "기대값 ₩4.2억",
         "outcomes": [{"label": "수요 강세", "payoff": "₩9.0억", "p": "60%"},
                      {"label": "수요 부진", "payoff": "−₩3.0억", "p": "40%"}]},
        {"label": "위탁생산(OEM)", "ev": "기대값 ₩2.6억",
         "outcomes": [{"label": "수요 강세", "payoff": "₩4.0억", "p": "60%"},
                      {"label": "수요 부진", "payoff": "₩0.5억", "p": "40%"}]},
    ]
    add_decision_tree(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                      decision, alternatives, highlight=0)
    add_legend(slide, MARGIN, Inches(6.55),
               ["추천 대안", "기타 대안", "결과 노드"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_200])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "직접 투자의 기대값(₩4.2억)이 위탁생산(₩2.6억)을 상회한다. "
                "수요 부진 시 손실 위험은 있으나, 기대수익 우위가 분명해 직접 투자를 권고한다.")
