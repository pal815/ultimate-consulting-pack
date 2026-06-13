"""Issue tree — MECE decomposition of a question into drivers (custom shapes).

A left-to-right logic tree: a ROOT node on the left splits into level-2 branches, each of
which splits into level-3 leaf boxes. Parents and children are joined by clean elbow
connectors (horizontal stub → vertical spine → horizontal stub), the standard issue-tree
idiom. One level-2 branch carries the message in ACCENT (the driver to pursue); the rest are
muted navy/greys, and leaves inherit a quiet tint of their parent (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _node(slide, x, y, w, h, title, sub=None, fill=Palette.NAVY,
          title_color=Palette.WHITE, sub_color=Palette.GREY_200, title_size=12):
    """A rounded box with a centered bold title and an optional muted sub-line."""
    sp = add_rect(slide, x, y, w, h, fill=fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(4)); tf.margin_right = int(Pt(4))
    tf.margin_top = int(Pt(2)); tf.margin_bottom = int(Pt(2))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = title_color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(9); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return sp


def _elbow(slide, x1, ymid, x2, y_child, thick, color):
    """Elbow connector from a parent's right edge (x1, ymid) to a child's left edge
    (x2, y_child): a horizontal stub, a vertical spine at the midpoint, then a horizontal
    stub into the child. Drawn as axis-aligned thin rects (the library connector idiom)."""
    t = int(thick)
    xmid = int((x1 + x2) / 2)
    x1, x2 = int(x1), int(x2)
    ymid, y_child = int(ymid), int(y_child)
    # horizontal stub out of the parent
    add_rect(slide, x1, int(ymid - t / 2), max(1, xmid - x1) + t, t, fill=color)
    # vertical spine connecting parent level to child level
    ytop, ybot = min(ymid, y_child), max(ymid, y_child)
    add_rect(slide, int(xmid - t / 2), ytop, t, max(1, ybot - ytop), fill=color)
    # horizontal stub into the child
    add_rect(slide, xmid, int(y_child - t / 2), max(1, x2 - xmid), t, fill=color)


def add_issue_tree(slide, left, top, width, height, root, branches,
                   colors=None, highlight=0, col_gap=Inches(0.55)):
    """Draw a left→right issue tree inside the (left, top, width, height) box.

    root: str or (title, sub) — the question/metric being decomposed (level-1 node).
    branches: list of level-2 nodes, each a dict:
        {"label": str, "sub": str?, "children": [str | (label, sub), ...]}
      Level-3 children are the MECE leaves under that branch.
    highlight: index into `branches` drawn in ACCENT (the driver to pursue); the rest are
      muted navy/greys, and each branch's leaves inherit a quiet tint of the parent.
    col_gap: horizontal gap reserved between the three columns for the elbow connectors.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    col_gap = int(col_gap)
    nb = len(branches)
    total_leaves = sum(max(1, len(b.get("children", []))) for b in branches) or 1

    # ── three columns: root | level-2 | level-3, with gaps for the connectors ──
    root_w = int(min(width * 0.22, Inches(2.25)))
    lvl3_w = int(min(width * 0.30, Inches(2.85)))
    lvl2_w = width - root_w - lvl3_w - 2 * col_gap
    x_root = left
    x_l2 = left + root_w + col_gap
    x_l3 = x_l2 + lvl2_w + col_gap

    # ── level-3 leaves: evenly spaced down the full height (drives all vertical layout) ──
    leaf_gap = int(Inches(0.12))
    leaf_h = (height - leaf_gap * (total_leaves - 1)) // total_leaves
    leaf_h = min(leaf_h, int(Inches(0.78)))            # keep boxes from ballooning
    row = leaf_h + leaf_gap

    # muted palette for the non-highlighted branches (navy/greys), accent for the message
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_900, Palette.NAVY, Palette.GREY_600]
    thick = int(Pt(1.4))
    line_grey = Palette.GREY_400

    branch_centers = []
    leaf_idx = 0
    for bi, b in enumerate(branches):
        kids = b.get("children", [])
        k = max(1, len(kids))
        # this branch's leaves occupy a contiguous vertical block
        block_top = top + leaf_idx * row
        block_bot = block_top + k * row - leaf_gap
        b_color = Palette.ACCENT if bi == highlight else mut[bi % len(mut)]

        # level-2 node, vertically centered on its block of leaves
        b_cy = int((block_top + block_bot) / 2)
        b_h = int(min(Inches(0.92), max(Inches(0.6), leaf_h * 1.15)))
        b_y = int(b_cy - b_h / 2)
        if isinstance(b, dict):
            b_title, b_sub = b["label"], b.get("sub")
        else:
            b_title, b_sub = b[0], (b[1] if len(b) > 1 else None)
        branch_centers.append(b_cy)

        # leaves under this branch + elbows level-2 → level-3
        for ki in range(k):
            leaf = kids[ki] if ki < len(kids) else ""
            l_y = top + (leaf_idx + ki) * row
            l_cy = int(l_y + leaf_h / 2)
            _elbow(slide, x_l2 + lvl2_w, b_cy, x_l3, l_cy, thick,
                   b_color if bi == highlight else line_grey)
            l_title, l_sub = (leaf, None) if isinstance(leaf, str) else \
                (leaf[0], leaf[1] if len(leaf) > 1 else None)
            # leaf box: light fill, dark text; the highlighted branch's leaves are
            # outlined in ACCENT so the message path reads top-to-bottom.
            sp = _node(slide, x_l3, l_y, lvl3_w, leaf_h, l_title, l_sub,
                       fill=Palette.GREY_100, title_color=Palette.GREY_900,
                       sub_color=Palette.GREY_600, title_size=11)
            sp.line.color.rgb = b_color if bi == highlight else Palette.GREY_200
            sp.line.width = Pt(1.5) if bi == highlight else Pt(0.75)

        # the level-2 node itself, on top of its connectors
        _node(slide, x_l2, b_y, lvl2_w, b_h, b_title, b_sub, fill=b_color,
              title_color=Palette.WHITE,
              sub_color=Palette.GREY_200, title_size=12)
        leaf_idx += k

    # ── root node, vertically centered across all branches, + elbows to level-2 ──
    root_cy = int((min(branch_centers) + max(branch_centers)) / 2)
    root_h = int(min(Inches(1.5), max(Inches(0.9), height * 0.34)))
    root_y = int(root_cy - root_h / 2)
    r_title, r_sub = (root, None) if isinstance(root, str) else \
        (root[0], root[1] if len(root) > 1 else None)
    for bi, b_cy in enumerate(branch_centers):
        _elbow(slide, x_root + root_w, root_cy, x_l2, b_cy, thick,
               Palette.ACCENT if bi == highlight else line_grey)
    _node(slide, x_root, root_y, root_w, root_h, r_title, r_sub,
          fill=Palette.INK, title_color=Palette.WHITE,
          sub_color=Palette.GREY_200, title_size=13)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "수익성 둔화의 핵심은 매출이 아니라 변동비 상승에 있다",
                     kicker="이슈 트리 · 수익성 분해", source="출처: 예시 데이터 · MECE 분해")
    root = ("수익성", "영업이익")
    branches = [
        {"label": "매출", "sub": "Revenue",
         "children": [("판매량", "Volume"), ("판매가격", "ASP"), ("제품 믹스", "Mix")]},
        {"label": "변동비", "sub": "Variable cost",
         "children": [("원재료비", "Material"), ("물류비", "Logistics"),
                      ("판매수수료", "Commission")]},
        {"label": "고정비", "sub": "Fixed cost",
         "children": [("인건비", "Labor"), ("감가상각", "D&A")]},
    ]
    add_issue_tree(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.5),
                   root, branches, highlight=1)
    add_legend(slide, MARGIN, Inches(6.65),
               ["핵심 동인", "기타 동인", "세부 항목"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_200])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.6),
                "원재료비·물류비 상승이 변동비를 끌어올려 마진을 잠식했다. "
                "매출 방어보다 변동비 구조 개선에 우선순위를 두라.")
