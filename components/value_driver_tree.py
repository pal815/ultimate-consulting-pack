"""Value-driver tree — an output metric decomposed into its drivers via +/x operators.

A left→right hierarchy: the OUTPUT metric (e.g. ROIC) sits on the left and breaks down,
level by level, into the drivers that move it. The operator JOINING each parent to its
children (× for a product, + for a sum) rides on the elbow between the two levels, so the
arithmetic of the decomposition is explicit. The root carries the message in ACCENT; the
intermediate and leaf drivers are muted navy/greys (data-ink discipline). Connectors are
thin rectangles (no native connectors) so the tree stays self-contained and clean.

Node spec (nested dict):
    {"label": str, "value": str?, "op": "x"|"+"|"-"|None, "children": [node, ...]?}
  - ``value`` is a pre-formatted caption shown under the label (e.g. "12.4%", "1.8x").
  - ``op`` is the operator that combines THIS node's children; drawn on the elbow to its
    right. None/omitted on leaves.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# Operator glyphs: map shorthand to the symbol drawn in the badge.
_OP_GLYPH = {"x": "×", "*": "×", "+": "+", "-": "−", "/": "÷"}


def _leaf_count(node):
    """Number of leaves under `node` — drives how much vertical room its subtree needs."""
    kids = node.get("children")
    if not kids:
        return 1
    return sum(_leaf_count(c) for c in kids)


def _node_box(slide, x, y, w, h, label, value, fill, label_color, value_color,
              line=None, label_size=12, value_size=11):
    """One driver box: bold label centered, optional value caption beneath it."""
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1))
    if value:
        # stack label + value as a centered block inside the box
        lh = int(h * 0.54)
        add_text(slide, x, int(y + h * 0.16), w, lh, label, size=label_size, bold=True,
                 color=label_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, x, int(y + h * 0.16) + lh, w, int(h * 0.34), value,
                 size=value_size, bold=True, color=value_color,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    else:
        add_text(slide, x, y, w, h, label, size=label_size, bold=True,
                 color=label_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _op_badge(slide, cx, cy, d, glyph):
    """A small muted charcoal-grey circle carrying an operator glyph, centered on (cx, cy).

    The operator is structural, not the message — so it stays a recessive neutral grey
    (white glyph) and never competes with the single teal ACCENT highlight on the root.
    Charcoal also keeps it distinct from the navy primary-driver and mid-grey detail boxes."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=Palette.GREY_900, line=Palette.WHITE, line_w=Pt(1),
             shape=MSO_SHAPE.OVAL)
    add_text(slide, x, int(y - Pt(1)), d, d, glyph, size=12, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_value_driver_tree(slide, left, top, width, height, root, colors=None,
                          level_gap=Inches(0.55), node_h=Inches(0.78),
                          row_gap=Inches(0.12)):
    """Draw a value-driver tree inside the (left, top, width, height) box.

    root: a nested node dict (see module docstring). The tree grows left→right; depth
        sets the column, leaf-count sets the vertical share of each subtree. The root is
        the ACCENT output metric (the message); deeper drivers are muted navy/greys, and
        each parent's operator (``op``) is drawn on the elbow joining it to its children.
    level_gap: horizontal gutter between a level's boxes and the next (holds the elbow
        and operator badge). node_h: box height. row_gap: vertical gap between sibling
        leaves.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    level_gap, node_h, row_gap = int(level_gap), int(node_h), int(row_gap)

    # tree depth (number of columns) — root is depth 0.
    def depth(node):
        kids = node.get("children")
        return 1 + max((depth(c) for c in kids), default=0) if kids else 1
    n_levels = depth(root)

    total_leaves = _leaf_count(root)
    # box width per column: remaining width after the inter-level gutters, split evenly.
    col_w = int((width - level_gap * (n_levels - 1)) / n_levels) if n_levels else width
    # each leaf gets an equal vertical slot; a node centers on the span of its leaves.
    slot_h = (height - row_gap * (total_leaves - 1)) / total_leaves if total_leaves else height

    # muted palette for the driver levels (root is ACCENT, handled separately)
    level_fill = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.GREY_600]

    # First pass: assign each node a center-y by laying leaves top→down, then bubbling
    # parents to the midpoint of their children. We carry a running leaf cursor.
    placements = []  # (node, depth, cx, cy, top_y) collected for a second draw pass

    def layout(node, d, leaf0):
        """Place `node` at column `d`; its subtree spans leaves [leaf0, leaf0+span).
        Returns (center_y, leaves_consumed)."""
        x = left + d * (col_w + level_gap)
        kids = node.get("children")
        if not kids:
            cy = int(top + leaf0 * (slot_h + row_gap) + slot_h / 2)
            placements.append((node, d, x, cy))
            return cy, 1
        # place children first, accumulate their span, then center this node on them.
        consumed = 0
        child_cys = []
        for c in kids:
            ccy, cspan = layout(c, d + 1, leaf0 + consumed)
            child_cys.append(ccy)
            consumed += cspan
        cy = int((child_cys[0] + child_cys[-1]) / 2)
        placements.append((node, d, x, cy))
        return cy, consumed

    layout(root, 0, 0)

    # index placements by id for quick parent→child connector lookup
    pos = {id(node): (d, x, cy) for (node, d, x, cy) in placements}

    elbow_w = max(int(Pt(2)), int(level_gap * 0.42))   # length of horizontal stubs
    lw = max(1, int(Pt(1.4)))                          # connector thickness

    # ── connectors first, so node boxes sit cleanly on top of the line ends ──────
    for (node, d, x, cy) in placements:
        kids = node.get("children")
        if not kids:
            continue
        px_right = x + col_w
        gutter_mid = px_right + (level_gap - elbow_w) // 2  # x of the vertical trunk
        # short stub out of the parent's right edge into the gutter
        add_rect(slide, px_right, int(cy - lw / 2), gutter_mid - px_right, lw,
                 fill=Palette.GREY_400)
        # vertical trunk spanning the children's centers (skip if a single child)
        child_cys = [pos[id(c)][2] for c in kids]
        y_top, y_bot = min(child_cys), max(child_cys)
        if y_bot > y_top:
            add_rect(slide, int(gutter_mid - lw / 2), y_top, lw, y_bot - y_top,
                     fill=Palette.GREY_400)
        # stub from the trunk into each child's left edge
        for c in kids:
            _, cx_c, ccy = pos[id(c)]
            add_rect(slide, gutter_mid, int(ccy - lw / 2), cx_c - gutter_mid, lw,
                     fill=Palette.GREY_400)
        # operator badge on the elbow: the symbol that combines the children
        op = node.get("op")
        glyph = _OP_GLYPH.get(op) if op else None
        if glyph:
            bd = min(int(Inches(0.36)), int(node_h * 0.5), int(level_gap * 0.62))
            _op_badge(slide, gutter_mid, cy, bd, glyph)

    # ── nodes on top: root = ACCENT message, deeper levels muted navy/greys ──────
    for (node, d, x, cy) in placements:
        y = int(cy - node_h / 2)
        if d == 0:
            fill, lab_c, val_c = Palette.ACCENT, Palette.WHITE, Palette.WHITE
        else:
            fill = level_fill[(d - 1) % len(level_fill)]
            lab_c, val_c = Palette.WHITE, Palette.GREY_200
        _node_box(slide, x, y, col_w, node_h, node.get("label", ""), node.get("value"),
                  fill, lab_c, val_c, line=Palette.WHITE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "ROIC 개선의 핵심 레버는 회전율이며, 자산 효율화가 최대 기회다",
                     kicker="가치동인 트리", source="출처: 예시 데이터 · ROIC 분해")
    # ROIC = 영업이익률 × 자본회전율;  each leg breaks down one more level.
    root = {
        "label": "ROIC", "value": "12.4%", "op": "x",
        "children": [
            {"label": "영업이익률", "value": "9.2%", "op": "+",
             "children": [
                 {"label": "매출총이익률", "value": "38%"},
                 {"label": "판관비율", "value": "-29%"},
             ]},
            {"label": "투하자본회전율", "value": "1.35x", "op": "+",
             "children": [
                 {"label": "운전자본 회전", "value": "0.6x"},
                 {"label": "고정자산 회전", "value": "0.75x"},
             ]},
        ],
    }
    add_value_driver_tree(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.45), root)
    add_legend(slide, MARGIN, Inches(6.6),
               ["산출 지표", "1차 동인", "세부 동인", "연산자"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_600, Palette.GREY_900])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "마진은 업계 평균 수준이나 자본회전율이 0.2x 낮다. 운전자본 축소로 "
                "회전율을 끌어올리는 것이 ROIC 개선의 최대 레버다.")
