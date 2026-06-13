"""Sankey (flow) — how a set of sources splits across a set of uses.

A simple 2-stage flow: left source nodes -> right use nodes. Node HEIGHT is proportional to
that node's total throughput; each source->use ribbon's THICKNESS is proportional to its flow
value. Best-effort in python-pptx: nodes are rectangles, ribbons are flat-edged quad freeforms
(vertical edge at each node) so the band stays clean at presentation size. One source is the
ACCENT highlight; the rest are muted greys/navy (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, add_text, add_rect


def _ribbon(slide, x0, y0a, y0b, x1, y1a, y1b, fill):
    """A 4-point quad band: left edge (x0: y0a..y0b) to right edge (x1: y1a..y1b)."""
    fb = slide.shapes.build_freeform(int(x0), int(y0a), scale=1.0)
    fb.add_line_segments(
        [(int(x1), int(y1a)), (int(x1), int(y1b)), (int(x0), int(y0b))],
        close=True)
    sp = fb.convert_to_shape()
    sp.shadow.inherit = False
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    sp.line.fill.background()
    return sp


def add_sankey(slide, left, top, width, height, sources, uses, flows,
               colors=None, node_frac=0.13, gap_frac=0.04, highlight=0,
               value_fmt="{:,.0f}"):
    """sources: list[str] (left nodes); uses: list[str] (right nodes).
       flows: matrix flows[i][j] = value routed from sources[i] to uses[j].
       One source row (``highlight``) is drawn in ACCENT; the others are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    ns, nu = len(sources), len(uses)

    # totals per node (height-driving) and the grand total (scaling)
    src_tot = [sum(flows[i]) for i in range(ns)]
    use_tot = [sum(flows[i][j] for i in range(ns)) for j in range(nu)]
    grand = sum(src_tot) or 1.0

    node_w = int(width * node_frac)
    gap = int(height * gap_frac)
    x_left = left
    x_right = left + width - node_w

    # vertical scale: total stack height = content height minus inter-node gaps.
    col_h = height - gap * (max(ns, nu) - 1)
    scale = col_h / grand

    def col_geometry(totals):
        n = len(totals)
        hs = [max(int(Pt(3)), int(t * scale)) for t in totals]
        occupied = sum(hs) + gap * (n - 1)
        # center the (possibly shorter) column vertically in the content box
        y = top + max(0, (height - occupied) // 2)
        geo = []
        for h in hs:
            geo.append((y, h))
            y += h + gap
        return geo

    src_geo = col_geometry(src_tot)   # [(y, h), ...] for each source node
    use_geo = col_geometry(use_tot)

    # per-node running offsets where the next ribbon attaches
    src_off = [src_geo[i][0] for i in range(ns)]
    use_off = [use_geo[j][0] for j in range(nu)]

    # ribbons, drawn use-by-use so each target's slices stack in source order
    # (draw before nodes so the node rectangles sit cleanly on top of the edges)
    def ribbon_color(i):
        if i == highlight:
            return Palette.ACCENT
        muted = [Palette.NAVY, Palette.GREY_400, Palette.GREY_600, Palette.GREY_200]
        return muted[i % len(muted)]

    for i in range(ns):
        for j in range(nu):
            v = flows[i][j]
            if v <= 0:
                continue
            t = max(int(Pt(2)), int(v * scale))
            y0a = src_off[i]
            y0b = src_off[i] + t
            y1a = use_off[j]
            y1b = use_off[j] + t
            _ribbon(slide, x_left + node_w, y0a, y0b,
                    x_right, y1a, y1b, ribbon_color(i))
            src_off[i] += t
            use_off[j] += t

    # nodes on top: sources (left) + uses (right). The node rectangles cover the
    # ribbon edges for a clean join; labels sit outside the band.
    lab_w = int(Inches(1.55))

    def node_label(x, y, h, label, tot, align):
        add_text(slide, x, y, lab_w, max(int(Inches(0.2)), h // 2),
                 label, size=10.5, bold=True, color=Palette.GREY_900,
                 align=align, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, x, y + h // 2, lab_w, max(int(Inches(0.2)), h - h // 2),
                 value_fmt.format(tot), size=9.5, color=Palette.GREY_600,
                 align=align, anchor=MSO_ANCHOR.TOP)

    for i, (label, (y, h)) in enumerate(zip(sources, src_geo)):
        c = Palette.ACCENT if i == highlight else Palette.NAVY
        add_rect(slide, x_left, y, node_w, h, fill=c)
        node_label(x_left - lab_w - int(Inches(0.12)), y, h, label,
                   src_tot[i], PP_ALIGN.RIGHT)

    for j, (label, (y, h)) in enumerate(zip(uses, use_geo)):
        add_rect(slide, x_right, y, node_w, h, fill=Palette.GREY_600)
        node_label(x_right + node_w + int(Inches(0.12)), y, h, label,
                   use_tot[j], PP_ALIGN.LEFT)

    return left, top, width, height


def demo(slide):
    from .theme import add_action_title, add_callout, MARGIN
    add_action_title(slide, "확보한 자원의 절반이 단일 용도에 집중돼 배분이 편중됐다",
                     kicker="자원 배분 흐름", source="출처: 예시 데이터")
    sources = ["인력", "예산", "설비"]
    uses = ["신제품 개발", "기존 운영", "신규 시장"]
    #            개발  운영  시장
    flows = [
        [38, 14, 12],   # 인력
        [30, 26, 10],   # 예산
        [10, 22,  6],   # 설비
    ]
    add_sankey(slide, MARGIN + Inches(1.7), Inches(2.15), Inches(6.0), Inches(4.1),
               sources, uses, flows, highlight=0)
    add_callout(slide, Inches(9.5), Inches(2.15), Inches(3.3), Inches(3.4),
                "인력·예산이 모두 신제품 개발로 쏠려 있다. 신규 시장 배분은 "
                "전체의 17%에 그쳐 성장 축이 취약하다.")
