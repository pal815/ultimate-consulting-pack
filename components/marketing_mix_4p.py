"""Marketing Mix 4P — the four controllable levers a firm sets to reach its market.

McCarthy's premise: a marketing program is the bundle of decisions across four mutually
reinforcing levers — Product, Price, Place, Promotion — and these must be tuned together
around a single target market. Here the four P's sit at the four compass points around a
small ACCENT (teal) hub that names the market/offer the levers serve; a thin spoke ties
each P back to the hub, so the picture says what the model says: change one P and the
other three must be re-tuned to keep the mix coherent. Each P is a labeled box (bold
heading over one descriptive line), the hub is the lone teal highlight, and the four
P-boxes are muted navy/greys — data-ink discipline. All self-contained autoshapes (no
native chart) so it always renders cleanly inside its box.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical four P's, clockwise from the top: (ko_label, en_caption, one-line note).
# Order matches McCarthy's standard 4P — Product at the top, then clockwise.
_FOUR_P = [
    ("제품", "Product",   "품질·기능·디자인·브랜드"),   # top
    ("가격", "Price",     "정가·할인·결제·마진"),       # right
    ("유통", "Place",     "채널·매장·재고·물류"),       # bottom
    ("촉진", "Promotion", "광고·판촉·PR·디지털"),       # left
]


def _pbox(slide, cx, cy, w, h, fill, line, ko, en, note, ko_color, note_color):
    """One labeled P-box centered on (cx, cy): KO+EN heading over a one-line note."""
    x = int(cx - w / 2)
    y = int(cy - h / 2)
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1.5),
             shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    # Stack heading (KO bold + EN caption) over the descriptive note as one block.
    pad = int(w * 0.07)
    head_h = int(h * 0.34)
    add_text(slide, x + pad, y + int(h * 0.13), w - 2 * pad, head_h,
             ko + "  " + en, size=12, bold=True, color=ko_color,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, x + pad, y + int(h * 0.49), w - 2 * pad, int(h * 0.40), note,
             size=9.5, color=note_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_marketing_4p(slide, left, top, width, height, elements=None, hub=None,
                     colors=None):
    """Draw the Marketing Mix 4P inside the (left, top, width, height) box.

    elements: list of (ko_label, en_caption, note) of length 4, clockwise from the top
        — Product, Price, Place, Promotion. Each is placed at a compass point around the
        center hub and tied to it by a thin spoke. `note` is a one-line description.
    hub: (ko_label, en_caption) for the small central node naming the target market / offer
        the four levers serve. Defaults to 목표 시장 / Target Market. The lone ACCENT.

    Layout — the hub sits at the center; the four P-boxes land at top/right/bottom/left
    and each connects back to the ACCENT hub, so the picture reads as one coordinated mix.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    els = list(elements) if elements else list(_FOUR_P)
    hub = hub or ("목표 시장", "Target Market")

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the box so the cross of four boxes always fits and stays balanced.
    bw = int(width * 0.255)            # P-box width
    bh = int(height * 0.255)           # P-box height
    d_hub = int(min(width, height) * 0.30)   # center-hub diameter (the lone ACCENT)

    # Offsets from the hub center to each P-box center. Horizontal arms are longer than
    # vertical ones because slides are wider than tall — this keeps the cross balanced and
    # the spokes a similar visible length in all four directions.
    arm_x = int(width * 0.345)
    arm_y = int(height * 0.345)
    # Compass points clockwise from the top: top, right, bottom, left.
    offsets = [(0, -arm_y), (arm_x, 0), (0, arm_y), (-arm_x, 0)]
    centers = [(cx + ox, cy + oy) for (ox, oy) in offsets]

    # Spokes first, so the boxes/hub sit cleanly on top of the line ends. Exactly ONE
    # straight connector per P (spoke count == box count). Each runs from the hub circle's
    # edge to the box edge: walk the center-to-center vector, start on the hub circumference,
    # and stop at the box's near edge (offset by half the box extent along that axis).
    r_hub = d_hub / 2
    for (bx_c, by_c), (ox, oy) in zip(centers, offsets):
        dist = math.hypot(ox, oy)
        if dist == 0:
            continue
        ux, uy = ox / dist, oy / dist        # unit vector hub → box
        sx = int(cx + ux * r_hub)            # start on hub circumference
        sy = int(cy + uy * r_hub)
        # Stop at the box's near edge: vertical arms meet the top/bottom edge (bh/2),
        # horizontal arms meet the left/right edge (bw/2).
        if ux == 0:                          # vertical arm
            ex = bx_c
            ey = int(by_c - uy * (bh / 2))
        else:                                # horizontal arm
            ex = int(bx_c - ux * (bw / 2))
            ey = by_c
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, sx, sy, ex, ey)
        sp.shadow.inherit = False
        sp.line.color.rgb = Palette.GREY_400
        sp.line.width = Pt(1.5)

    # P-boxes: muted navy/greys so the center hub reads as the anchor. White heading on
    # the dark fills; the note sits a step lighter so the heading leads.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]
    for k, (bx_c, by_c) in enumerate(centers):
        ko, en, note = els[k]
        _pbox(slide, bx_c, by_c, bw, bh, fill=muted[k % len(muted)],
              line=Palette.WHITE, ko=ko, en=en, note=note,
              ko_color=Palette.WHITE, note_color=Palette.GREY_200)

    # Hub last, on top: the ACCENT highlight — the target market the four P's serve.
    hub_ko, hub_en = hub
    hx = int(cx - d_hub / 2)
    hy = int(cy - d_hub / 2)
    add_rect(slide, hx, hy, d_hub, d_hub, fill=Palette.ACCENT, line=Palette.WHITE,
             line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
    th = int(d_hub * 0.60)
    ty = int(cy - th / 2)
    add_text(slide, hx, ty, d_hub, int(th * 0.58), hub_ko, size=12, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, hx, ty + int(th * 0.58), d_hub, int(th * 0.42), hub_en, size=8.5,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "목표 시장을 중심으로 제품·가격·유통·촉진을 함께 설계해야 마케팅이 일관된다",
                     kicker="마케팅 믹스 4P", source="출처: 예시 데이터 · 4개 요소")
    add_marketing_4p(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     elements=[("제품", "Product",   "프리미엄 품질·신규 라인업"),
                               ("가격", "Price",     "구독형 가격·초기 할인"),
                               ("유통", "Place",     "자사몰·핵심 리테일 채널"),
                               ("촉진", "Promotion", "디지털 광고·인플루언서")],
                     hub=("목표 시장", "Target Market"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "네 가지 P를 따로 정하면 메시지가 흐트러진다. 목표 시장을 기점으로 제품·가격·"
                "유통·촉진을 한 번에 맞춰야 일관된 가치 제안이 고객에게 전달된다.")
