"""서비스 마케팅 믹스 7P — the seven controllable levers of a service marketing mix.

The extended marketing mix: the classic 4P (Product, Price, Place, Promotion) plus the
three service-specific Ps (People, Process, Physical Evidence). Here the seven levers sit
evenly around a central hub in a radial wheel (no native chart): the hub is the ACCENT
(teal) highlight — the service offering the seven levers collectively shape — and each
lever is a muted navy/grey node tied back to the hub by a thin spoke. Every node carries
its KO label, EN caption, and a one-line note. The radial layout makes the model's point
that the seven levers are one mutually reinforcing system: move one and the rest must be
re-balanced. All self-contained autoshapes so it always renders cleanly inside its box.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical seven service-marketing levers, clockwise from the top: (KO label,
# EN caption). 4P first (Product, Price, Place, Promotion), then the three service Ps
# (People, Process, Physical Evidence).
_SEVEN = [
    ("제품",   "Product"),
    ("가격",   "Price"),
    ("유통",   "Place"),
    ("촉진",   "Promotion"),
    ("사람",   "People"),
    ("프로세스", "Process"),
    ("물리적 근거", "Physical Evidence"),
]


def _node(slide, cx, cy, d, fill, line, ko, en, note):
    """One circular lever-node centered on (cx, cy): KO label (bold) over EN caption
    over a one-line note, stacked and vertically centered inside the circle."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=line, line_w=Pt(1.5),
             shape=MSO_SHAPE.OVAL)
    # Stack KO / EN / note as one vertically centered block. The KO/EN lines may run a
    # touch past the circle edge so a longer caption ("Physical Evidence") stays on one
    # line, but the note is constrained to the circle's inscribed chord and allowed to
    # wrap so it never spills past the curved left/right edges or below the circle.
    tw = int(d * 1.12)
    tx = int(cx - tw / 2)
    th = int(d * 0.62)
    ty = int(cy - th / 2)
    ko_tb = add_text(slide, tx, ty, tw, int(th * 0.40), ko, size=11, bold=True,
                     color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    ko_tb.text_frame.word_wrap = False
    en_tb = add_text(slide, tx, ty + int(th * 0.40), tw, int(th * 0.26), en, size=8,
                     bold=True, color=Palette.WHITE, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
    en_tb.text_frame.word_wrap = False
    # Note: inscribed-chord width + word wrap so long notes fold to a clean 2nd line
    # inside the circle body (MIDDLE-anchored over the lower midriff, not the edge).
    tw_note = int(d * 0.74)
    tx_note = int(cx - tw_note / 2)
    note_tb = add_text(slide, tx_note, ty + int(th * 0.66), tw_note, int(th * 0.40), note,
                       size=7, color=Palette.WHITE, align=PP_ALIGN.CENTER,
                       anchor=MSO_ANCHOR.MIDDLE)
    note_tb.text_frame.word_wrap = True


def add_marketing_7p(slide, left, top, width, height, notes, levers=None, hub=None,
                     colors=None):
    """Draw the service marketing mix 7P wheel inside the (left, top, width, height) box.

    notes: list[str] of length 7 — one short note per lever, in canonical 7P order
        (Product, Price, Place, Promotion, People, Process, Physical Evidence).
    levers: list of (ko_label, en_caption) of length 7, clockwise from the top.
        Defaults to the canonical seven. Each is placed evenly around the hub and tied
        to it by a thin radial spoke.
    hub: (ko_label, en_caption) for the central node naming the offering the seven
        levers shape. Defaults to 서비스 마케팅 / Marketing Mix. The lone ACCENT.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    levs = list(levers) if levers else list(_SEVEN)
    hub = hub or ("서비스\n마케팅", "Marketing Mix")
    notes = list(notes) + [""] * (len(levs) - len(notes))

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the smaller box dimension so the wheel always fits and stays
    # balanced. orbit = distance from the hub center to each outer lever-node center.
    span = min(width, height)
    orbit = int(span * 0.385)          # hub center → outer node center
    d_out = int(span * 0.235)          # lever-node diameter
    d_hub = int(span * 0.265)          # central-hub diameter (the lone ACCENT)

    # Outer-node centers: start at the top (-90°) and step clockwise. The horizontal
    # radius is stretched on wide boxes so the ring stays visually round and centered.
    rx = orbit + int((width - height) * 0.20) if width > height else orbit
    ry = orbit
    n = len(levs)
    outer = []
    for k in range(n):
        ang = -math.pi / 2 + 2 * math.pi * k / n
        ox = int(cx + rx * math.cos(ang))
        oy = int(cy + ry * math.sin(ang))
        outer.append((ox, oy))

    # Spokes first, so the node circles sit cleanly on top of the line ends. Exactly ONE
    # straight connector per node (spoke count == node count). Each runs from the hub
    # circle's edge to that node circle's edge: walk the real center-to-center vector and
    # offset both ends by the respective radii so endpoints land on the circumferences.
    r_hub = d_hub / 2
    r_out = d_out / 2
    for (ox, oy) in outer:
        dx = ox - cx
        dy = oy - cy
        dist = math.hypot(dx, dy)
        if dist <= r_hub + r_out:        # circles touch/overlap: no visible spoke
            continue
        ux, uy = dx / dist, dy / dist    # unit vector hub → node
        bx = int(cx + ux * r_hub)        # start on hub circumference
        by = int(cy + uy * r_hub)
        ex = int(ox - ux * r_out)        # end on node circumference
        ey = int(oy - uy * r_out)
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, bx, by, ex, ey)
        sp.shadow.inherit = False
        sp.line.color.rgb = Palette.GREY_400
        sp.line.width = Pt(1.5)

    # Lever-nodes: muted navy/greys so the central hub reads as the anchor.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600, Palette.NAVY]
    for k, (ox, oy) in enumerate(outer):
        ko, en = levs[k]
        _node(slide, ox, oy, d_out, fill=muted[k % len(muted)], line=Palette.WHITE,
              ko=ko, en=en, note=notes[k])

    # Hub last, on top: the ACCENT highlight — the offering the seven levers shape.
    hub_ko, hub_en = hub
    hx = int(cx - d_hub / 2)
    hy = int(cy - d_hub / 2)
    add_rect(slide, hx, hy, d_hub, d_hub, fill=Palette.ACCENT, line=Palette.WHITE,
             line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
    th = int(d_hub * 0.60)
    ty = int(cy - th / 2)
    add_text(slide, hx, ty, d_hub, int(th * 0.62), hub_ko, size=12, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, hx, ty + int(th * 0.62), d_hub, int(th * 0.38), hub_en, size=8.5,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "7P를 하나의 시스템으로 정렬해야 차별화된 서비스 경험이 완성된다",
                     kicker="서비스 마케팅 믹스 (7P)", source="출처: 예시 데이터 · 7개 요소")
    add_marketing_7p(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     ["프리미엄 멤버십 패키지",
                      "구독형 가치 기반 가격",
                      "앱·매장 옴니채널",
                      "타깃 디지털 캠페인",
                      "전문 상담 인력 육성",
                      "표준화된 응대 프로세스",
                      "매장·앱 UX 일관성"],
                     levers=[("제품",   "Product"),
                             ("가격",   "Price"),
                             ("유통",   "Place"),
                             ("촉진",   "Promotion"),
                             ("사람",   "People"),
                             ("프로세스", "Process"),
                             ("물리적 근거", "Physical Evidence")],
                     hub=("서비스\n마케팅", "Marketing Mix"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.6),
                "제품·가격 같은 전통 4P만으로는 서비스 차별화가 어렵다. 사람·프로세스·물리적 "
                "근거 3P까지 일관되게 설계해야 고객이 체감하는 경험이 완성된다.")
