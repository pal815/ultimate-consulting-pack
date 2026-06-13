"""RACE 디지털 마케팅 — a customer-lifecycle loop of Reach → Act → Convert → Engage around Plan.

Smart Insights' RACE planning framework: digital marketing activity is organised as a continuous
customer lifecycle. A central PLAN hub (situation review, goals, strategy) drives four sequential
stages that run clockwise and feed back on themselves — Reach (build awareness, drive visits),
Act (encourage interaction and leads), Convert (turn prospects into sales), Engage (build loyalty
and advocacy). Because Engage loops back to Reach, the canonical depiction is a CYCLE: four
numbered stage nodes sit at the compass points around the teal PLAN hub, joined by clockwise
arrows so the lifecycle reads as the dominant visual.

PLAN is the strategic anchor and takes the one teal ACCENT; the four stages recede to navy/grey
(data-ink discipline). python-pptx arc adjustments do not survive the PowerPoint render path, so
the loop is built from proven primitives only — oval nodes, straight arrowhead connectors between
node edges, and overlaid centered textboxes (never the shapes' own text frames) so a Korean+English
caption is never clipped.
"""
import math
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# Canonical RACE stages, clockwise from the top: (number, Korean name, English, one-line note).
# Order is the lifecycle sequence Reach → Act → Convert → Engage; placing them at
# top / right / bottom / left makes the clockwise arrows read as the lifecycle loop.
_STAGES = [
    ("1", "도달", "Reach",   "인지 형성·방문 유입"),   # top
    ("2", "참여", "Act",     "상호작용·리드 확보"),     # right
    ("3", "전환", "Convert", "구매·매출 전환"),         # bottom
    ("4", "관계", "Engage",  "재구매·충성·옹호"),       # left
]


def _arrow(slide, x1, y1, x2, y2, color, width=Pt(2.2)):
    """A straight connector from (x1,y1)->(x2,y2) with a triangle arrowhead at the tail.

    Connectors have no add_text path here; the arrowhead is added by appending an explicit
    <a:tailEnd> to the line so the clockwise lifecycle direction is unmistakable. Shadow off
    to match the library's flat look.
    """
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                    int(x1), int(y1), int(x2), int(y2))
    cn.shadow.inherit = False
    cn.line.color.rgb = color
    cn.line.width = width
    ln = cn.line._get_or_add_ln()
    ln.append(ln.makeelement(qn('a:headEnd'), {'type': 'none'}))
    ln.append(ln.makeelement(qn('a:tailEnd'),
                             {'type': 'triangle', 'w': 'med', 'len': 'med'}))
    return cn


def _node_label(slide, x, y, w, h, num, title, sub, num_color, title_color, sub_color):
    """A centered three-line node caption overlaid on a circular stage node:
    a small step number, the bold Korean stage name, and a muted English gloss."""
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run()
    r0.text = num
    r0.font.size = Pt(10)
    r0.font.bold = True
    r0.font.name = FONT
    r0.font.color.rgb = num_color
    p1 = tf.add_paragraph()
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = title
    r1.font.size = Pt(14)
    r1.font.bold = True
    r1.font.name = FONT
    r1.font.color.rgb = title_color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(9.5)
        r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return box


def add_race(slide, left, top, width, height, stages=None, hub=None,
             colors=None, highlight=None):
    """Draw the RACE digital-marketing lifecycle inside the (left, top, width, height) box.

    stages: list of 4 items, in lifecycle order Reach → Act → Convert → Engage, placed
        clockwise at top / right / bottom / left. Each item is a str (title) or a tuple
        (num, title, sub) or (num, title, sub, note):
          num   — the stage number/badge text (defaults to its 1-based position)
          title — the Korean stage name drawn inside the node
          sub   — optional English gloss under the title
          note  — optional one-line descriptor shown in the gutter just outside the node
        Defaults to the canonical 도달/참여/전환/관계 four when None.
    hub: (ko_label, en_label) for the central PLAN anchor that drives the cycle.
        Defaults to 계획 / Plan. The lone ACCENT.
    highlight: optional index (0..3) of one stage to draw in ACCENT as well (e.g. the stage
        the recommendation targets); by default only the PLAN hub is accented and all four
        stages stay navy so the hub reads as the anchor.

    Layout — the PLAN hub sits at the center; the four stages land at the compass points and
    clockwise arrows (top→right→bottom→left→top) join consecutive node edges, so the picture
    reads as one continuous lifecycle that loops Engage back to Reach.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    stages = list(stages) if stages else list(_STAGES)
    hub = hub or ("계획", "Plan")

    cx = left + width // 2
    cy = top + height // 2

    # ── geometry: nodes ride a ring centered in the box; reserve a gutter at the
    # outer edge for each node's descriptor caption so the ring stays roomy ──────
    node_d = int(min(width, height) * 0.30)        # stage-node diameter
    hub_d = int(min(width, height) * 0.265)        # central PLAN hub diameter
    # ring radius: push nodes out enough to clear the hub, but pull the horizontal
    # arms in a touch so the side nodes don't kiss the box edge — that leaves room to
    # center each node's descriptor caption beneath it without clipping at the margin.
    ring_x = int((width - node_d) * 0.5 - Inches(0.45))
    ring_y = int((height - node_d) * 0.5 - Inches(0.12))
    # caption band height that sits just outside each node along its compass axis
    cap_h = int(Inches(0.30))

    # compass points clockwise from the top: top, right, bottom, left, with the
    # outward unit direction used to place each descriptor caption beyond the node.
    dirs = [(0, -1), (1, 0), (0, 1), (-1, 0)]
    centers = []
    for ux, uy in dirs:
        ncx = cx + int(ux * ring_x)
        ncy = cy + int(uy * ring_y)
        centers.append((ncx, ncy))

    # ── normalize stages to (num, title, sub, note) ──────────────────────────────
    norm = []
    for i, st in enumerate(stages):
        if isinstance(st, (tuple, list)):
            num = st[0] if len(st) > 0 and st[0] is not None else str(i + 1)
            title = st[1] if len(st) > 1 else ""
            sub = st[2] if len(st) > 2 else None
            note = st[3] if len(st) > 3 else None
        else:
            num, title, sub, note = str(i + 1), st, None, None
        norm.append((str(num), title, sub, note))

    # ── clockwise lifecycle arrows between consecutive node edges (drawn first so
    # the nodes sit cleanly on top of the arrow ends) ─────────────────────────────
    r_edge = node_d / 2.0 + int(Inches(0.05))      # start/stop just off the node rim
    for i in range(4):
        x1, y1 = centers[i]
        x2, y2 = centers[(i + 1) % 4]
        dx, dy = x2 - x1, y2 - y1
        L = math.hypot(dx, dy) or 1.0
        ux, uy = dx / L, dy / L
        sx, sy = x1 + ux * r_edge, y1 + uy * r_edge
        ex, ey = x2 - ux * r_edge, y2 - uy * r_edge
        _arrow(slide, sx, sy, ex, ey, Palette.GREY_400, width=Pt(2.4))

    # ── stage nodes: navy ovals with a number/KO/EN caption; one optional highlight ──
    for i, (ncx, ncy) in enumerate(centers):
        num, title, sub, note = norm[i]
        is_msg = (highlight is not None and i == highlight)
        fill = Palette.ACCENT if is_msg else Palette.NAVY
        nx = int(ncx - node_d / 2)
        ny = int(ncy - node_d / 2)
        add_rect(slide, nx, ny, node_d, node_d, fill=fill, line=Palette.WHITE,
                 line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
        _node_label(slide, nx, ny, node_d, node_d, num, title, sub,
                    Palette.GREY_200, Palette.WHITE, Palette.GREY_200)

        # descriptor caption centered just outside the node, clamped inside the box.
        # The top node's caption sits above it; every other node's sits just below its
        # rim. Side nodes use the below position (not a squeezed side gutter) so the
        # caption always clears the node's own centered text and never collides with the
        # bottom node, which lives on a different row.
        if note:
            _, uy = dirs[i]
            cap_w = int(node_d + Inches(1.5))
            capx = int(ncx - cap_w / 2)
            capx = max(left, min(capx, left + width - cap_w))   # keep inside the box
            if uy < 0:          # top node → caption above its rim
                capy = int(ny - cap_h - Inches(0.02))
                anch = MSO_ANCHOR.BOTTOM
            else:               # right / bottom / left nodes → caption below the rim
                capy = int(ny + node_d + Inches(0.03))
                anch = MSO_ANCHOR.TOP
            add_text(slide, capx, capy, cap_w, cap_h, note, size=10,
                     color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=anch)

    # ── central PLAN hub: the lone ACCENT anchor that drives the lifecycle ────────
    hub_ko, hub_en = hub
    hx = int(cx - hub_d / 2)
    hy = int(cy - hub_d / 2)
    add_rect(slide, hx, hy, hub_d, hub_d, fill=Palette.ACCENT, line=Palette.WHITE,
             line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
    th = int(hub_d * 0.56)
    ty = int(cy - th / 2)
    add_text(slide, hx, ty, hub_d, int(th * 0.6), hub_ko, size=13, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, hx, ty + int(th * 0.6), hub_d, int(th * 0.4), hub_en, size=9,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "계획을 축으로 도달·참여·전환·관계가 순환해야 디지털 마케팅 성과가 누적된다",
                     kicker="RACE 디지털 마케팅",
                     source="출처: 예시 데이터 · Smart Insights RACE")
    # 4단계 라이프사이클: 도달 → 참여 → 전환 → 관계 (계획이 중심)
    stages = [
        ("1", "도달", "Reach",   "인지 형성·방문 유입"),
        ("2", "참여", "Act",     "상호작용·리드 확보"),
        ("3", "전환", "Convert", "구매·매출 전환"),
        ("4", "관계", "Engage",  "재구매·충성·옹호"),
    ]
    add_race(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages,
             hub=("계획", "Plan"))
    add_legend(slide, MARGIN, Inches(6.5),
               ["계획(중심 전략)", "라이프사이클 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "단계별로 따로 운영하면 성과가 새어 나간다. 계획을 축으로 도달→참여→전환→"
                "관계를 하나의 순환으로 연결해 고객 생애주기 전반에서 가치를 키워라.")
