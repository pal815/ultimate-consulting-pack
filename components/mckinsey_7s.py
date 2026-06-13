"""McKinsey 7S — the seven mutually reinforcing elements of organizational fit.

A self-contained hub-and-spoke framework (no native chart): six elements sit evenly
around a circle, each linked by a thin spoke to the central element. "Shared values"
is the hub — the ACCENT highlight that the other six orbit and reinforce; the outer
six are muted navy/greys (data-ink discipline). The radial layout makes the point that
every element is connected to the shared core, so a change in one shifts the rest.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical seven: (Korean label, English caption). Index 0 is the hub (center).
_SEVEN = [
    ("공유가치", "Shared values"),   # 0 — hub (center, ACCENT)
    ("전략",   "Strategy"),
    ("구조",   "Structure"),
    ("시스템", "Systems"),
    ("스타일", "Style"),
    ("스태프", "Staff"),
    ("스킬",   "Skills"),
]


def _node(slide, cx, cy, d, fill, line, ko, en, ko_size, en_size, ko_color):
    """One circular node centered on (cx, cy): KO label (bold) over EN caption."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=line, line_w=Pt(1.5),
             shape=MSO_SHAPE.OVAL)
    # Stack the two labels inside the circle, vertically centered as a block.
    th = int(d * 0.62)
    ty = int(cy - th / 2)
    add_text(slide, x, ty, d, int(th * 0.58), ko, size=ko_size, bold=True,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, x, ty + int(th * 0.58), d, int(th * 0.42), en, size=en_size,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_mckinsey_7s(slide, left, top, width, height, elements=None, colors=None,
                    highlight=0):
    """Draw the 7S hub-and-spoke inside (left, top, width, height).

    elements: list of (ko_label, en_caption) of length 7; index `highlight` is the
        central hub (ACCENT). Defaults to the canonical seven with "Shared values"
        at the center. The other six are spread evenly around the hub and each is
        joined to it by a thin radial spoke.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    els = list(elements) if elements else list(_SEVEN)

    cx = left + width // 2
    cy = top + height // 2

    # Split into hub + the six orbiting elements (everything except the hub).
    hub = els[highlight]
    ring = [e for i, e in enumerate(els) if i != highlight]

    # Sizing: the orbit radius and node diameters scale to the smaller box dimension
    # so the wheel always fits and stays balanced.
    span = min(width, height)
    orbit = int(span * 0.355)          # distance from hub center to each outer center
    d_hub = int(span * 0.30)           # hub diameter (largest — it's the message)
    d_out = int(span * 0.235)          # outer-node diameter

    # Outer-node centers: start at the top (-90°) and go clockwise. The horizontal
    # radius is stretched a touch since slides are wider than tall, keeping the ring
    # visually round inside the content box.
    rx = orbit + int((width - height) * 0.16) if width > height else orbit
    ry = orbit
    outer = []
    m = len(ring)                      # number of orbiting nodes
    for k in range(m):
        ang = -math.pi / 2 + 2 * math.pi * k / m
        ox = int(cx + rx * math.cos(ang))
        oy = int(cy + ry * math.sin(ang))
        outer.append((ox, oy))

    # Spokes first, so the node circles sit cleanly on top of the line ends. Exactly
    # ONE straight connector per outer node (so spoke count == node count). Each runs
    # from the hub circle's edge to that node circle's edge: we walk along the real
    # center-to-center vector, offsetting both ends by the respective radii so the
    # endpoints land on the circumferences instead of inside the circles.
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

    # Outer nodes: muted navy/greys so the hub reads as the anchor.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600]
    for k, (ox, oy) in enumerate(outer):
        ko, en = ring[k]
        _node(slide, ox, oy, d_out, fill=muted[k % len(muted)], line=Palette.WHITE,
              ko=ko, en=en, ko_size=11, en_size=8, ko_color=Palette.WHITE)

    # Hub last, on top: the ACCENT highlight — the shared core every element ties to.
    hub_ko, hub_en = hub
    _node(slide, cx, cy, d_hub, fill=Palette.ACCENT, line=Palette.WHITE,
          ko=hub_ko, en=hub_en, ko_size=13, en_size=9, ko_color=Palette.WHITE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "공유가치를 축으로 7대 요소를 정렬해야 조직 변화가 지속된다",
                     kicker="맥킨지 7S", source="출처: 예시 데이터 · 7개 요소")
    add_mckinsey_7s(slide, MARGIN + Inches(0.6), Inches(1.95), Inches(7.4), Inches(4.7),
                    [("공유가치", "Shared values"),
                     ("전략",   "Strategy"),
                     ("구조",   "Structure"),
                     ("시스템", "Systems"),
                     ("스타일", "Style"),
                     ("스태프", "Staff"),
                     ("스킬",   "Skills")])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "전략·구조 같은 하드 요소만 바꾸면 효과가 약하다. 공유가치를 중심으로 "
                "스킬·스타일·스태프(소프트 요소)까지 함께 맞춰야 변화가 정착한다.")
