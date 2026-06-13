"""McKinsey Influence Model — the four levers that shift mindsets and behaviors.

McKinsey's premise: lasting change in how people act rests on four mutually reinforcing
conditions — people change when (1) they see leaders model the new behavior, (2) they
understand and believe in the reasons for it, (3) formal mechanisms (structures, processes,
incentives) reinforce it, and (4) they have the skills and confidence to do it. The four
levers sit as a 2x2 ring of tiles around a central ACCENT (teal) hub naming the outcome
they collectively drive — "mindset & behavior change". A thin spoke ties each tile back to
the hub, so the picture says what the model says: pull all four together, not one at a time.
The four tiles are muted navy/greys and the lone teal highlight is the center (data-ink
discipline). All self-contained autoshapes (no native chart) so it always renders cleanly.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical four levers, clockwise from top-left: (Korean label, English caption,
# one-line descriptor). Order matches McKinsey's standard influence-model quadrants.
_LEVERS = [
    ("역할 모델링", "Role Modeling",
     "리더·동료가 새 행동을 직접 보여준다"),
    ("이해와 확신 형성", "Fostering Understanding & Conviction",
     "변화의 이유를 이해하고 공감한다"),
    ("공식 제도로 강화", "Reinforcing with Formal Mechanisms",
     "구조·프로세스·보상이 행동을 뒷받침한다"),
    ("역량과 스킬 개발", "Developing Talent & Skills",
     "새 행동을 실행할 능력을 갖춘다"),
]


def _tile(slide, x, y, w, h, fill, n, ko, en, desc, ko_color, sub_color):
    """One lever tile: a numbered chip, KO label (bold), EN caption, and a descriptor,
    laid as a left-aligned block inside a filled rectangle."""
    x, y, w, h = int(x), int(y), int(w), int(h)
    add_rect(slide, x, y, w, h, fill=fill, line=Palette.WHITE, line_w=Pt(1.5))
    pad = int(Inches(0.16))
    inx = x + pad
    inw = w - 2 * pad
    # numbered chip in the corner so the four read as an ordered, reinforcing set
    chip = int(Inches(0.32))
    add_rect(slide, inx, y + pad, chip, chip, fill=Palette.WHITE,
             line=None, shape=MSO_SHAPE.OVAL)
    add_text(slide, inx, y + pad, chip, chip, str(n), size=12, bold=True,
             color=fill, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # KO label (bold) beside the chip, then EN caption, then descriptor stacked below
    ty = y + pad
    add_text(slide, inx + chip + int(Inches(0.1)), ty,
             inw - chip - int(Inches(0.1)), chip, ko, size=13, bold=True,
             color=ko_color, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, inx, ty + chip + int(Inches(0.06)), inw, int(Inches(0.26)),
             en, size=8.5, bold=True, color=sub_color,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, inx, ty + chip + int(Inches(0.34)), inw,
             h - chip - int(Inches(0.5)), desc, size=10, color=sub_color,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)


def _hub(slide, cx, cy, d, ko, en):
    """Central ACCENT circle naming the outcome the four levers drive.

    The KO outcome name is balanced onto two short lines (broken on the middot) and the
    text box is inset from the full diameter to the circle's inscribed chord, so even the
    longest line clears the curved left/right edges instead of spilling past them.
    """
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=Palette.ACCENT, line=Palette.WHITE,
             line_w=Pt(2), shape=MSO_SHAPE.OVAL)
    # Break the KO name onto two lines (on the middot) so each line is short enough to fit
    # within the circle; if no middot, fall back to a single line.
    if "·" in ko:
        head, tail = ko.split("·", 1)
        ko = head + "·\n" + tail.strip()
    # inset the text band from the full diameter to the inscribed chord so text stays
    # inside the curve (a circle is narrower than its bounding box at the text band)
    inset = int(d * 0.14)
    tx = x + inset
    tw = d - 2 * inset
    th = int(d * 0.70)
    ty = int(cy - th / 2)
    add_text(slide, tx, ty, tw, int(th * 0.66), ko, size=11, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, tx, ty + int(th * 0.66), tw, int(th * 0.34), en, size=8,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_influence_model(slide, left, top, width, height, levers=None, hub=None,
                        colors=None):
    """Draw the McKinsey Influence Model inside the (left, top, width, height) box.

    levers: list of (ko_label, en_caption, descriptor) of length 4, clockwise from the
        top-left quadrant. Defaults to the canonical four — Role Modeling; Fostering
        Understanding & Conviction; Reinforcing with Formal Mechanisms; Developing Talent
        & Skills. Each occupies one quadrant of a 2x2 ring and ties to the center hub.
    hub: (ko_label, en_caption) for the central node naming the outcome the four levers
        drive. Defaults to 마인드셋·행동 변화 / Mindset & Behavior Change. The lone ACCENT.

    Layout — four tiles in a 2x2 grid with a gap down the middle; the ACCENT hub sits at
        the center of the cross and a thin spoke runs from each tile to the hub, so the
        picture reads as one mutually reinforcing system.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    items = list(levers) if levers else list(_LEVERS)
    hub = hub or ("마인드셋·행동 변화", "Mindset & Behavior Change")

    cx = left + width // 2
    cy = top + height // 2

    # ── 2x2 tile grid with a center gutter the hub sits in ──
    # The hub is a circle centred on the cross; size it to the smaller box dimension and
    # make the gutter a touch wider than the hub so the tiles never collide with it.
    d_hub = int(min(width, height) * 0.265)        # center-hub diameter (the lone ACCENT)
    r_hub = d_hub / 2
    gap = int(d_hub * 1.18)                         # gutter between tiles (room for the hub)
    tile_w = (width - gap) // 2
    tile_h = (height - gap) // 2
    lx = left                              # left column x
    rx = left + tile_w + gap               # right column x
    ty = top                               # top row y
    by = top + tile_h + gap                # bottom row y
    # clockwise from top-left: TL, TR, BR, BL → grid positions
    cells = [(lx, ty), (rx, ty), (rx, by), (lx, by)]

    # muted tile fills: navy + a mid-grey, alternating so adjacent tiles read apart from
    # each other AND from the teal hub (teal is reserved for the center outcome).
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]

    # ── spokes first, so the tiles and hub sit cleanly on top of the line ends. ONE
    # straight connector per tile (spoke count == tile count): from the hub circle's edge
    # out to the midpoint of that tile's inner edge, so the four lines fan from the center
    # into each quadrant — the visual "these reinforce one another" link. ──
    inner_mids = [
        (lx + tile_w, ty + tile_h // 2),       # TL → middle of its right edge
        (rx,          ty + tile_h // 2),       # TR → middle of its left edge
        (rx,          by + tile_h // 2),       # BR → middle of its left edge
        (lx + tile_w, by + tile_h // 2),       # BL → middle of its right edge
    ]
    for (ex, ey) in inner_mids:
        dx = ex - cx
        dy = ey - cy
        dist = math.hypot(dx, dy)
        if dist <= r_hub:                  # endpoint inside the hub: no visible spoke
            continue
        ux, uy = dx / dist, dy / dist      # unit vector hub → endpoint
        bx = int(cx + ux * r_hub)          # start on hub circumference
        bcy = int(cy + uy * r_hub)
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, bx, bcy, int(ex), int(ey))
        sp.shadow.inherit = False
        sp.line.color.rgb = Palette.GREY_400
        sp.line.width = Pt(1.5)

    # ── the four lever tiles (muted navy/grey, white text) ──
    for k, (tx, tyy) in enumerate(cells):
        ko, en, desc = items[k]
        _tile(slide, tx, tyy, tile_w, tile_h, fill=muted[k % len(muted)],
              n=k + 1, ko=ko, en=en, desc=desc,
              ko_color=Palette.WHITE, sub_color=Palette.GREY_200)

    # ── hub last, on top: the ACCENT highlight — the outcome the four levers drive ──
    hub_ko, hub_en = hub
    _hub(slide, cx, cy, d_hub, hub_ko, hub_en)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "네 레버를 함께 작동시켜야 직원의 마인드셋과 행동이 실제로 바뀐다",
                     kicker="맥킨지 영향력 모델", source="출처: 예시 데이터 · 4개 레버")
    add_influence_model(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        levers=[("역할 모델링", "Role Modeling",
                                 "리더·동료가 새 행동을 직접 보여준다"),
                                ("이해와 확신 형성", "Fostering Understanding & Conviction",
                                 "변화의 이유를 이해하고 공감한다"),
                                ("공식 제도로 강화", "Reinforcing with Formal Mechanisms",
                                 "구조·프로세스·보상이 행동을 뒷받침한다"),
                                ("역량과 스킬 개발", "Developing Talent & Skills",
                                 "새 행동을 실행할 능력을 갖춘다")],
                        hub=("마인드셋·행동 변화", "Mindset & Behavior Change"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "교육 한 가지만으로는 행동이 바뀌지 않는다. 역할 모델링·확신·공식 제도·역량 개발 "
                "네 레버를 동시에 작동시켜야 변화가 정착한다. 한 레버라도 빠지면 효과가 급감한다.")
