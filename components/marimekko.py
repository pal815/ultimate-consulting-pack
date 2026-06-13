"""Marimekko (Mekko) chart — part-to-whole across unequal-sized categories.

Column WIDTH is proportional to the category total (e.g., segment size); within each column,
segment HEIGHTS are proportional to that segment's share of the column. Use when a simple
stacked bar would hide that the categories differ in size.
"""
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from .theme import Palette, SERIES, add_text, add_rect, lum


def add_marimekko(slide, left, top, width, height, columns, series_names,
                  colors=None, gap=Pt(3), show_pct=True):
    """columns: list of dicts {"label": str, "total": float, "segments": [float, ...]}
       series_names: labels for the stacked segments (len == len(segments))
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    grand = sum(c["total"] for c in columns) or 1.0
    n = len(columns)
    inner_w = width - gap * (n - 1)

    x = left
    for c in columns:
        cw = int(inner_w * (c["total"] / grand))
        seg_sum = sum(c["segments"]) or 1.0
        # column total label (width axis) above the column
        pct_w = 100.0 * c["total"] / grand
        add_text(slide, x, top - int(Inches(0.46)), cw, Inches(0.42),
                 f'{c["label"]}\n{pct_w:.0f}%', size=10.5, bold=True,
                 color=Palette.GREY_900, align=PP_ALIGN.CENTER)
        # stacked segments, top-to-bottom
        y = top
        for k, seg in enumerate(c["segments"]):
            sh = int(height * (seg / seg_sum))
            # avoid a 1px gap at the bottom from rounding on the last segment
            if k == len(c["segments"]) - 1:
                sh = top + height - y
            add_rect(slide, x, y, cw, sh, fill=colors[k % len(colors)])
            share = 100.0 * seg / seg_sum
            if show_pct and sh > int(Inches(0.26)):
                add_text(slide, x, y + (sh - int(Inches(0.22))) // 2, cw, Inches(0.22),
                         f"{share:.0f}%", size=10, bold=True,
                         color=Palette.WHITE if lum(colors[k % len(colors)]) < 0.52 else Palette.GREY_900,
                         align=PP_ALIGN.CENTER)
            y += sh
        x += cw + gap

    # baseline
    add_rect(slide, left, top + height, width, Pt(1), fill=Palette.GREY_400)
    return left, top, width, height
