"""Organization chart — a reporting hierarchy of boxes joined by elbow connectors.

The classic org/structure slide: a root node on top, child nodes in a row beneath it, and
optional grandchildren under each child. Unlike the issue/decision/value trees (which decompose
a question or a number), this draws a *reporting* hierarchy — people/units and who reports to
whom. One node can carry the so-what and is filled in ACCENT. Self-contained autoshapes (no
native diagram) so it always renders and every box stays editable in PowerPoint.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _count_leaves(node):
    kids = node.get("children") or []
    if not kids:
        return 1
    return sum(_count_leaves(k) for k in kids)


def _node_box(slide, x, y, w, h, node, highlight_label):
    is_key = (highlight_label is not None and node.get("label") == highlight_label)
    fill = Palette.ACCENT if is_key else Palette.WHITE
    line = None if is_key else Palette.GREY_400
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1),
             shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    label = node.get("label", "")
    sub = node.get("subtitle", "")
    lbl_color = Palette.WHITE if is_key else Palette.INK
    sub_color = Palette.GREY_200 if is_key else Palette.GREY_600
    if sub:
        # two non-overlapping bands, each MIDDLE-anchored so label and subtitle never collide
        add_text(slide, x, y, w, int(h * 0.52), label, size=11.5, bold=True,
                 color=lbl_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x, y + int(h * 0.5), w, int(h * 0.5), sub, size=9,
                 color=sub_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    else:
        add_text(slide, x, y, w, h, label, size=11.5, bold=True, color=lbl_color,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_org_chart(slide, left, top, width, height, root, node_h=Inches(0.78),
                  v_gap=Inches(0.5), h_gap=Inches(0.22), highlight=None):
    """root: nested dict {"label": str, "subtitle"?: str, "children"?: [node, ...]}.
       Renders up to 3 levels cleanly. highlight: a node label to fill in ACCENT.
       Returns the bounding box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    node_h = int(node_h); v_gap = int(v_gap); h_gap = int(h_gap)

    def depth(node):
        kids = node.get("children") or []
        return 1 + (max(depth(k) for k in kids) if kids else 0)

    levels = depth(root)
    # vertical slot per level = node + connector gap
    row_pitch = node_h + v_gap

    def layout(node, x, w, y):
        """Place node centered in [x, x+w] at row y; recurse for children below."""
        kids = node.get("children") or []
        # node box width: cap so wide single nodes don't sprawl
        nw = min(w, int(Inches(2.6)))
        nx = x + (w - nw) // 2
        _node_box(slide, nx, y, nw, node_h, node, highlight)
        if not kids:
            return nx + nw // 2  # return center x for connector
        # distribute children by leaf weight
        total_leaves = sum(_count_leaves(k) for k in kids)
        cy = y + node_h + v_gap
        cx = x
        parent_cx = nx + nw // 2
        child_centers = []
        n = len(kids)
        avail = w - h_gap * (n - 1)
        for k in kids:
            kw = int(avail * (_count_leaves(k) / total_leaves))
            ccx = layout(k, cx, kw, cy)
            child_centers.append(ccx)
            cx += kw + h_gap
        # elbow connectors: parent bottom -> bus line -> each child top
        bus_y = y + node_h + v_gap // 2
        add_rect(slide, parent_cx, y + node_h, Pt(1.2), bus_y - (y + node_h),
                 fill=Palette.GREY_400)
        x0, x1 = min(child_centers + [parent_cx]), max(child_centers + [parent_cx])
        add_rect(slide, x0, bus_y, x1 - x0, Pt(1.2), fill=Palette.GREY_400)
        for ccx in child_centers:
            add_rect(slide, ccx, bus_y, Pt(1.2), cy - bus_y, fill=Palette.GREY_400)
        return parent_cx

    layout(root, left, width, top)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "전환 전담 조직은 CEO 직속의 3개 본부로 단순화한다",
                     kicker="조직 구조", source="출처: 조직 설계안 (예시)")
    root = {
        "label": "CEO", "subtitle": "전환 총괄",
        "children": [
            {"label": "프리미엄 본부", "subtitle": "성장 엔진",
             "children": [{"label": "제품"}, {"label": "브랜드"}]},
            {"label": "운영 본부", "subtitle": "원가·물류",
             "children": [{"label": "물류"}, {"label": "구매"}]},
            {"label": "전환 PMO", "subtitle": "18개월 한시"},
        ],
    }
    add_org_chart(slide, MARGIN, Inches(2.2), Inches(12.23), Inches(4.2),
                  root, highlight="전환 PMO")
    add_callout(slide, MARGIN, Inches(6.3), Inches(12.23), Inches(0.9),
                "전환기에는 한시 조직 PMO를 CEO 직속에 두어 본부 간 자원 이동을 빠르게 의사결정한다.")
