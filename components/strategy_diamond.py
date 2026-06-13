"""전략 다이아몬드 (Hambrick-Fredrickson) — the five facets of a coherent strategy.

A self-contained hub-and-spoke framework (no native chart): "Arenas" is the central
question — where will we be active — and the other four facets (Vehicles, Differentiators,
Staging, Economic Logic) sit at the four diamond points (N/E/S/W) around it, each linked
to the hub by a thin spoke. Arenas is the ACCENT highlight that the other four orbit and
must align with; the outer four are muted navy/grey (data-ink discipline). The radial
layout makes the point that the five facets form ONE integrated strategy, not a checklist.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical five facets: (Korean label, English caption, one-line guiding question).
# Index 0 is the hub (center); the other four are the diamond points, clockwise from top.
_FIVE = [
    ("활동 영역", "Arenas", "어디에서 경쟁할 것인가"),            # 0 — hub (center, ACCENT)
    ("진입 수단", "Vehicles", "어떻게 진입·확장할 것인가"),
    ("차별화 요소", "Differentiators", "어떻게 이길 것인가"),
    ("실행 순서", "Staging", "어떤 속도·순서로 추진할 것인가"),
    ("경제 논리", "Economic Logic", "어떻게 수익을 낼 것인가"),
]


def _node(slide, cx, cy, w, h, fill, line, ko, en, q, ko_size, en_size, q_size,
          ko_color, q_color):
    """One rounded facet node centered on (cx, cy): KO label (bold), EN caption, then
    the guiding question. The three lines stack as one vertically-centered block."""
    x = int(cx - w / 2)
    y = int(cy - h / 2)
    sp = add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1.5),
                  shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ko
    r.font.size = Pt(ko_size)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = ko_color
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = en
    r2.font.size = Pt(en_size)
    r2.font.name = FONT
    r2.font.color.rgb = ko_color
    if q:
        p3 = tf.add_paragraph()
        p3.alignment = PP_ALIGN.CENTER
        r3 = p3.add_run()
        r3.text = q
        r3.font.size = Pt(q_size)
        r3.font.name = FONT
        r3.font.color.rgb = q_color
    return sp


def add_strategy_diamond(slide, left, top, width, height, facets=None, colors=None,
                         highlight=0):
    """Draw the Strategy Diamond hub-and-spoke inside (left, top, width, height).

    facets: list of (ko_label, en_caption, guiding_question) of length 5; index
        `highlight` is the central hub (ACCENT). Defaults to the canonical five with
        "Arenas" at the center. The other four sit at the diamond points (top, right,
        bottom, left) and each is joined to the hub by a thin radial spoke.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    fs = list(facets) if facets else list(_FIVE)

    cx = left + width // 2
    cy = top + height // 2

    # Split into hub + the four diamond points (everything except the hub).
    hub = fs[highlight]
    ring = [f for i, f in enumerate(fs) if i != highlight]

    # Sizing: node boxes and the diamond reach scale to the box so the layout always
    # fits and stays balanced. The hub is the largest — it is the message.
    hub_w = int(width * 0.225)
    hub_h = int(height * 0.235)
    out_w = int(width * 0.215)
    out_h = int(height * 0.205)

    # Diamond points: top, right, bottom, left. Horizontal reach is stretched a touch
    # (slides are wider than tall) so the four nodes ring the hub without crowding it.
    reach_x = int(width * 0.345)
    reach_y = int(height * 0.345)
    pts = [
        (cx, cy - reach_y),   # top
        (cx + reach_x, cy),   # right
        (cx, cy + reach_y),   # bottom
        (cx - reach_x, cy),   # left
    ]

    # Spokes first, so the node boxes sit cleanly on top of the line ends. Exactly ONE
    # straight connector per outer node. Each runs from the hub's edge to the outer
    # node's edge: walk the real center-to-center vector and offset both ends by half
    # the box extent along that axis so endpoints land on the box edges, not inside.
    for (ox, oy) in pts:
        dx = ox - cx
        dy = oy - cy
        if dx == 0:                       # vertical spoke (top / bottom)
            sy = int(cy + math.copysign(hub_h / 2, dy))
            ey = int(oy - math.copysign(out_h / 2, dy))
            sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, cx, sy, cx, ey)
        else:                             # horizontal spoke (left / right)
            sx = int(cx + math.copysign(hub_w / 2, dx))
            ex = int(ox - math.copysign(out_w / 2, dx))
            sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, sx, cy, ex, cy)
        sp.shadow.inherit = False
        sp.line.color.rgb = Palette.GREY_400
        sp.line.width = Pt(1.5)

    # Outer nodes: muted navy/grey so the hub reads as the anchor.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]
    for k, (ox, oy) in enumerate(pts):
        ko, en, q = ring[k]
        _node(slide, ox, oy, out_w, out_h, fill=muted[k % len(muted)],
              line=Palette.WHITE, ko=ko, en=en, q=q,
              ko_size=11, en_size=8.5, q_size=8, ko_color=Palette.WHITE,
              q_color=Palette.GREY_200)

    # Hub last, on top: the ACCENT highlight — the core question every facet aligns to.
    hub_ko, hub_en, hub_q = hub
    _node(slide, cx, cy, hub_w, hub_h, fill=Palette.ACCENT, line=Palette.WHITE,
          ko=hub_ko, en=hub_en, q=hub_q,
          ko_size=12.5, en_size=9, q_size=8.5, ko_color=Palette.WHITE,
          q_color=Palette.GREY_100)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "활동 영역을 중심으로 다섯 요소를 정렬해야 전략이 하나로 작동한다",
                     kicker="전략 다이아몬드", source="출처: 예시 데이터 · Hambrick-Fredrickson 5요소")
    add_strategy_diamond(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                         [("활동 영역", "Arenas", "국내 B2B 클라우드 시장 집중"),
                          ("진입 수단", "Vehicles", "자체 개발 + 파트너 M&A 병행"),
                          ("차별화 요소", "Differentiators", "산업 특화 + 빠른 구축"),
                          ("실행 순서", "Staging", "3년 내 핵심 3개 산업 선점"),
                          ("경제 논리", "Economic Logic", "구독 매출로 규모의 경제 확보")])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "다섯 요소가 서로 맞물려야 전략이 성립한다. 활동 영역(어디서 경쟁할지)을 "
                "축으로 수단·차별화·순서·경제 논리가 한 방향을 가리키는지 점검하라.")
