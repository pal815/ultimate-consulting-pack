"""Value Disciplines (Treacy-Wiersema) — pick ONE discipline to dominate, be par on the rest.

Three overlapping circles (a Venn-style triad) for the three value disciplines a company
can lead on: Operational Excellence, Product Leadership, Customer Intimacy. The thesis is
that a market leader masters exactly ONE discipline and stays competitive ("par") on the
other two — so the chosen discipline is the ACCENT highlight and the other two recede to
navy/grey (data-ink discipline). The circles overlap at the center to make the point that
all three matter, but only one is the strategic focus. python-pptx has no Venn primitive,
so each lobe is a translucent-reading OVAL autoshape with its KO label (bold) over an EN
caption and a one-line descriptor stacked inside.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical three: (Korean label, English caption, one-line descriptor).
_DISCIPLINES = [
    ("운영 우수성", "Operational Excellence", "최저 총비용 · 무결점 운영"),
    ("제품 리더십", "Product Leadership", "최고의 제품 · 빠른 혁신"),
    ("고객 친밀성", "Customer Intimacy", "맞춤 솔루션 · 관계 심화"),
]


def _lobe(slide, cx, cy, d, fill, line_color, ko, en, desc, ko_color, sub_color,
          ko_size, en_size, desc_size, label_dy):
    """One circular lobe centered on (cx, cy): KO label (bold), EN caption, descriptor.

    label_dy nudges the text block toward the circle's outer side so it clears the
    central overlap zone where the three lobes meet.
    """
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=line_color, line_w=Pt(1.75),
             shape=MSO_SHAPE.OVAL)
    # Stack KO / EN / descriptor as one centered block, shifted outward by label_dy.
    blk_h = int(d * 0.46)
    by = int(cy - blk_h / 2 + label_dy)
    add_text(slide, x, by, d, int(blk_h * 0.42), ko, size=ko_size, bold=True,
             color=ko_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, x, by + int(blk_h * 0.42), d, int(blk_h * 0.28), en,
             size=en_size, color=ko_color, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, x, by + int(blk_h * 0.70), d, int(blk_h * 0.30), desc,
             size=desc_size, color=sub_color, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.TOP)


def add_value_disciplines(slide, left, top, width, height, disciplines=None,
                          colors=None, highlight=0):
    """Draw the Treacy-Wiersema value-disciplines triad inside (left, top, width, height).

    disciplines: list of (ko_label, en_caption, descriptor) of length 3 — the three value
        disciplines. Defaults to the canonical Operational Excellence / Product Leadership /
        Customer Intimacy.
    highlight: index of the chosen discipline drawn in ACCENT (the strategic focus); the
        other two mute to navy/grey so the chosen one reads as the single bet. The thesis
        is "lead on one, be par on the other two" — exactly one teal lobe.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    items = list(disciplines) if disciplines else list(_DISCIPLINES)
    n = 3  # the framework is always a triad

    # ── geometry: three equal circles on the vertices of an (apex-up) triangle so the
    # three lobes overlap in a central zone. The circle diameter and the triangle's
    # circumradius are tuned so adjacent lobes intersect ~30% of a radius — enough to
    # read as a Venn without burying the labels under the overlap.
    avail_w = width
    avail_h = height - int(Inches(0.32))      # leave a foot for the bottom-row labels
    # circumradius R of the triangle of centers, and lobe diameter d, both scaled to fit.
    R = int(min(avail_w * 0.275, avail_h * 0.305))
    # adjacent lobe centers sit R*sqrt(3) (≈1.732R) apart, so two lobes overlap only when
    # the diameter d > R*sqrt(3); d ≈ 1.95R makes adjacent circles intersect ~30% of a
    # radius for a clean, recognizable Treacy-Wiersema Venn (not three detached bubbles).
    d = int(R * 1.95)
    cx0 = left + width // 2
    cy0 = top + int(avail_h * 0.50) + int(Inches(0.04))

    # vertex angles: apex at top (-90°), then +120° clockwise → lower-left, lower-right.
    angles = [-math.pi / 2, -math.pi / 2 + 2 * math.pi / 3, -math.pi / 2 + 4 * math.pi / 3]
    # horizontal stretch a touch since slides are wider than tall (keeps the triad balanced)
    rx = R + int((width - height) * 0.12) if width > height else R
    ry = R
    centers = []
    for a in angles:
        ccx = int(cx0 + rx * math.cos(a))
        ccy = int(cy0 + ry * math.sin(a))
        centers.append((ccx, ccy))

    # label nudge: apex pushes up, the two bottom lobes push down, so text clears the
    # central overlap zone where all three circles meet.
    label_dys = [int(-d * 0.16), int(d * 0.16), int(d * 0.16)]

    # muted fills for the non-chosen lobes: navy + a mid-grey so the two read apart from
    # each other AND from the teal highlight (teal is reserved for the chosen discipline).
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400]

    # draw the two muted lobes first, then the ACCENT lobe on top so the highlight wins
    # the overlap and reads as the single strategic focus.
    order = sorted(range(n), key=lambda i: 0 if i == highlight else 1)
    for i in order:
        ko, en, desc = items[i]
        ccx, ccy = centers[i]
        is_msg = (i == highlight)
        if is_msg:
            fill = Palette.ACCENT
            ko_color = Palette.WHITE
            sub_color = Palette.GREY_100
        else:
            fill = muted[i % len(muted)]
            # never white-ish text on a light fill: pick text colour by fill luminance so
            # the descriptor stays readable (the light GREY_400 lobe needs dark text, not
            # the near-tone-on-tone GREY_200 used on the dark navy/grey lobes).
            lum = (0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2])
            if lum > 150:                       # light fill → dark text
                ko_color = Palette.NAVY
                sub_color = Palette.GREY_900
            else:                               # dark fill → white + soft grey descriptor
                ko_color = Palette.WHITE
                sub_color = Palette.GREY_200
        _lobe(slide, ccx, ccy, d, fill=fill, line_color=Palette.WHITE,
              ko=ko, en=en, desc=desc, ko_color=ko_color, sub_color=sub_color,
              ko_size=14 if is_msg else 13, en_size=9.5 if is_msg else 9,
              desc_size=9.5 if is_msg else 9, label_dy=label_dys[i])

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "운영 우수성을 핵심 가치규율로 삼고 나머지 둘은 업계 평균을 유지해야 한다",
                     kicker="가치 디시플린", source="출처: 예시 데이터 · Treacy-Wiersema 3개 디시플린")
    add_value_disciplines(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                          [("운영 우수성", "Operational Excellence", "최저 총비용 · 무결점 운영"),
                           ("제품 리더십", "Product Leadership", "최고의 제품 · 빠른 혁신"),
                           ("고객 친밀성", "Customer Intimacy", "맞춤 솔루션 · 관계 심화")],
                          highlight=0)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "셋 다 잘할 수는 없다. 운영 우수성 한 곳에서 시장을 선도하고 "
                "제품·고객 영역은 업계 평균(par) 수준만 지켜 자원을 집중하라.")
