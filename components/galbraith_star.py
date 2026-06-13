"""Galbraith Star Model — the five design policies leadership controls to shape behavior.

Galbraith's premise: organization design is the set of decisions across five mutually
reinforcing policy areas — Strategy, Structure, Processes, Rewards, People — and these
must be aligned for the organization to perform. Here the five policies sit at the points
of a five-pointed star (the model's signature shape); a small ACCENT (teal) hub at the
center names the organization the five points collectively shape. A thin spoke ties each
point back to the hub, so the visual says what the model says: pull one point and the
whole star must be re-aligned. The star outline is muted navy, the five point-nodes are
muted navy/greys, and the lone teal highlight is the center — data-ink discipline. All
self-contained autoshapes (no native chart) so it always renders cleanly inside its box.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical five design policies, clockwise from the top point: (Korean label, English
# caption). Order matches Galbraith's standard star (Strategy at the top, then clockwise).
_POINTS = [
    ("전략",     "Strategy"),    # top
    ("프로세스", "Processes"),   # upper-right
    ("보상",     "Rewards"),     # lower-right
    ("인력",     "People"),      # lower-left
    ("구조",     "Structure"),   # upper-left
]


def _node(slide, cx, cy, d, fill, line, ko, en, ko_size, en_size, ko_color):
    """One circular point-node centered on (cx, cy): KO label (bold) over EN caption."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=line, line_w=Pt(1.5),
             shape=MSO_SHAPE.OVAL)
    # Stack the two labels inside the circle, vertically centered as a block. Inset the
    # text boxes from the full diameter so long captions (e.g. the hub's "Organization
    # Design") stay inside the circle's curve instead of spilling past the rounded edge —
    # the inscribed chord at the text band is narrower than the square bounding box.
    inset = int(d * 0.16)
    tx = x + inset // 2
    tw = d - inset
    th = int(d * 0.62)
    ty = int(cy - th / 2)
    add_text(slide, tx, ty, tw, int(th * 0.58), ko, size=ko_size, bold=True,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, tx, ty + int(th * 0.58), tw, int(th * 0.42), en, size=en_size,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_galbraith_star(slide, left, top, width, height, points=None, hub=None,
                       colors=None):
    """Draw the Galbraith Star Model inside the (left, top, width, height) box.

    points: list of (ko_label, en_caption) of length 5, clockwise from the top point.
        Defaults to the canonical five — Strategy, Processes, Rewards, People, Structure
        (top, then clockwise). Each is placed on a point of a five-pointed star and tied
        to the center hub by a thin spoke.
    hub: (ko_label, en_caption) for the small central node naming the organization the
        five policies shape. Defaults to 조직 설계 / Organization Design. The lone ACCENT.

    Layout — a five-pointed star (the model's signature shape) sits behind the nodes; the
    five policy nodes land on its outer points and each connects back to the ACCENT hub,
    so the picture reads as one mutually reinforcing system.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    pts = list(points) if points else list(_POINTS)
    hub = hub or ("조직 설계", "Organization Design")

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the smaller box dimension so the star always fits and stays
    # balanced. The orbit is the distance from the hub center to each outer point-node.
    span = min(width, height)
    orbit = int(span * 0.40)           # hub center → outer point-node center
    d_out = int(span * 0.225)          # point-node diameter
    d_hub = int(span * 0.255)          # center-hub diameter (the lone ACCENT)

    # The decorative star sits behind everything. Its bounding box is a square centered on
    # the hub, sized so its outer points reach just past the node centers — the nodes then
    # sit ON the star's points. A 5-point star's first outer point is at the top.
    star_r = int(orbit + d_out * 0.30)
    star_side = int(star_r * 2)
    add_rect(slide, int(cx - star_r), int(cy - star_r), star_side, star_side,
             fill=Palette.GREY_100, line=Palette.NAVY, line_w=Pt(1.5),
             shape=MSO_SHAPE.STAR_5_POINT)

    # Outer point-node centers: a 5-point star points start at the top (-90°) and step by
    # 72° clockwise. The horizontal radius is stretched a touch on wide boxes so the figure
    # stays visually centered inside the content area.
    rx = orbit + int((width - height) * 0.10) if width > height else orbit
    ry = orbit
    n = len(pts)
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

    # Point-nodes: muted navy/greys so the center hub reads as the anchor.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600]
    for k, (ox, oy) in enumerate(outer):
        ko, en = pts[k]
        _node(slide, ox, oy, d_out, fill=muted[k % len(muted)], line=Palette.WHITE,
              ko=ko, en=en, ko_size=11, en_size=8, ko_color=Palette.WHITE)

    # Hub last, on top: the ACCENT highlight — the organization the five points shape.
    # The hub EN caption ("Organization Design") is the longest string on the figure, so
    # it gets a slightly smaller size than the point captions; combined with the chord
    # inset in _node() this keeps both ends fully inside the teal circle.
    hub_ko, hub_en = hub
    _node(slide, cx, cy, d_hub, fill=Palette.ACCENT, line=Palette.WHITE,
          ko=hub_ko, en=hub_en, ko_size=12, en_size=7.5, ko_color=Palette.WHITE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "전략에 맞춰 구조·프로세스·보상·인력을 함께 정렬해야 조직 설계가 작동한다",
                     kicker="갈브레이스 스타 모델", source="출처: 예시 데이터 · 5개 요소")
    add_galbraith_star(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                       points=[("전략",     "Strategy"),
                               ("프로세스", "Processes"),
                               ("보상",     "Rewards"),
                               ("인력",     "People"),
                               ("구조",     "Structure")],
                       hub=("조직 설계", "Organization Design"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "구조만 바꾸는 조직개편은 오래가지 않는다. 전략을 기점으로 프로세스·보상·인력까지 "
                "다섯 요소를 한 번에 맞춰야 새 설계가 의도한 행동으로 정착한다.")
