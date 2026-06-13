"""플랫폼/생태계 맵 — a platform at the hub with participants orbiting on spokes.

The canonical platform-ecosystem view: the core platform sits at the center (the
ACCENT highlight — it's the message), surrounded by the participant groups it
orchestrates — suppliers, complementors, developers, customers and the like. Each
participant is joined to the platform by a double-headed "value-exchange" arrow,
making the point that a platform creates value by mediating two-way exchanges
between sides rather than producing value linearly. The hub is teal; the orbiting
participants are muted navy/greys (data-ink discipline). All autoshapes — no native
chart — so it always renders cleanly inside its box.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical core + the six participant sides of a digital platform.
# Index 0 is the central platform (hub, ACCENT); the rest orbit it.
_CORE = ("중심 플랫폼", "Platform")
_PARTICIPANTS = [
    ("공급자", "Suppliers"),
    ("보완재 기업", "Complementors"),
    ("개발자", "Developers"),
    ("고객", "Customers"),
    ("유통 채널", "Channels"),
    ("데이터 파트너", "Data partners"),
]


def _node(slide, cx, cy, d, fill, line, ko, en, ko_size, en_size, ko_color):
    """One circular node centered on (cx, cy): KO label (bold) over EN caption,
    stacked and vertically centered as a block inside the circle."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=line, line_w=Pt(1.5),
             shape=MSO_SHAPE.OVAL)
    th = int(d * 0.62)
    ty = int(cy - th / 2)
    add_text(slide, x, ty, d, int(th * 0.58), ko, size=ko_size, bold=True,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, x, ty + int(th * 0.58), d, int(th * 0.42), en, size=en_size,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def _both_arrows(connector):
    """Turn a straight connector into a double-headed link (arrowheads at both ends),
    so each spoke reads as a two-way value exchange between the platform and a
    participant. Built straight on the line element's XML — python-pptx exposes no
    head/tail-end setter for connectors."""
    ln = connector.line._get_or_add_ln()
    nsmap = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    for tag in ("headEnd", "tailEnd"):
        el = ln.makeelement(nsmap + tag,
                            {"type": "triangle", "w": "med", "len": "med"})
        ln.append(el)


def add_ecosystem_map(slide, left, top, width, height, participants=None,
                      core=None, colors=None):
    """Draw a platform/ecosystem hub-and-spoke inside the (left, top, width, height) box.

    participants: list of (ko_label, en_caption) for the orbiting participant groups
        (suppliers, complementors, developers, customers, …). Defaults to the canonical
        six. Spread evenly around the hub and each joined to it by a double-headed
        value-exchange arrow.
    core: (ko_label, en_caption) for the central platform node. Defaults to
        중심 플랫폼 / Platform. Rendered as the ACCENT highlight (the message).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    core = core or _CORE
    parts = list(participants) if participants else list(_PARTICIPANTS)

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the smaller box dimension so the wheel always fits and stays
    # balanced; the hub is the largest node because it carries the message.
    span = min(width, height)
    orbit = int(span * 0.355)          # hub center → each participant center
    d_hub = int(span * 0.30)           # hub (platform) diameter — the largest
    d_out = int(span * 0.235)          # participant-node diameter

    # Participant centers: start at the top (-90°) and go clockwise. The horizontal
    # radius is stretched a touch since slides are wider than tall, keeping the ring
    # visually round inside the content box.
    rx = orbit + int((width - height) * 0.16) if width > height else orbit
    ry = orbit
    outer = []
    m = len(parts)
    for k in range(m):
        ang = -math.pi / 2 + 2 * math.pi * k / m
        ox = int(cx + rx * math.cos(ang))
        oy = int(cy + ry * math.sin(ang))
        outer.append((ox, oy))

    # Value-exchange arrows first, so the node circles sit cleanly on top of the ends.
    # Exactly ONE double-headed connector per participant (so arrow count == node
    # count). Each runs from the hub circle's edge to that node circle's edge: walk
    # the real center-to-center vector and offset both ends by the respective radii,
    # so the arrowheads land on the circumferences rather than buried inside circles.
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
        _both_arrows(sp)

    # Participant nodes: muted navy/greys so the platform reads as the orchestrator.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600]
    for k, (ox, oy) in enumerate(outer):
        ko, en = parts[k]
        _node(slide, ox, oy, d_out, fill=muted[k % len(muted)], line=Palette.WHITE,
              ko=ko, en=en, ko_size=11, en_size=8, ko_color=Palette.WHITE)

    # Hub last, on top: the ACCENT platform — the core every participant exchanges with.
    core_ko, core_en = core
    _node(slide, cx, cy, d_hub, fill=Palette.ACCENT, line=Palette.WHITE,
          ko=core_ko, en=core_en, ko_size=13, en_size=9, ko_color=Palette.WHITE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "플랫폼을 축으로 공급자·개발자·고객을 양방향으로 연결해 생태계 가치를 키운다",
                     kicker="플랫폼/생태계 맵", source="출처: 예시 데이터 · 중심 플랫폼 + 참여자 6")
    add_ecosystem_map(slide, MARGIN + Inches(0.6), Inches(2.0), Inches(7.4), Inches(4.3),
                      [("공급자",       "Suppliers"),
                       ("보완재 기업",   "Complementors"),
                       ("개발자",       "Developers"),
                       ("고객",         "Customers"),
                       ("유통 채널",     "Channels"),
                       ("데이터 파트너", "Data partners")],
                      core=("중심 플랫폼", "Platform"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "플랫폼의 가치는 직접 생산이 아니라 참여자 간 양방향 교환을 중개하는 데서 나온다. "
                "공급자·개발자 같은 보완 측을 먼저 확보해 네트워크 효과를 키워라.")
