"""Marimekko (Mekko) chart — part-to-whole across unequal-sized categories.

Column WIDTH is proportional to the category total (e.g., segment size); within each column,
segment HEIGHTS are proportional to that segment's share of the column. Use when a simple
stacked bar would hide that the categories differ in size.
"""
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, add_text, add_rect, ink_on,
                    add_action_title, add_callout, MARGIN)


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
        # column total label (width axis) above the column. Sits on the white slide
        # ground, so use near-black INK (darker than GREY_900) + bold for crisp contrast
        # against the dark segment fills the eye reads it next to.
        pct_w = 100.0 * c["total"] / grand
        add_text(slide, x, top - int(Inches(0.46)), cw, Inches(0.42),
                 f'{c["label"]}\n{pct_w:.0f}%', size=10.5, bold=True,
                 color=Palette.INK, align=PP_ALIGN.CENTER)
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
                # luminance-based ink: white on dark fills, near-black INK (not mid GREY_900)
                # + bold on pale fills (e.g. light-grey '기타') so the label never washes out.
                add_text(slide, x, y + (sh - int(Inches(0.22))) // 2, cw, Inches(0.22),
                         f"{share:.0f}%", size=10, bold=True,
                         color=ink_on(colors[k % len(colors)], dark=Palette.INK),
                         align=PP_ALIGN.CENTER)
            y += sh
        x += cw + gap

    # baseline
    add_rect(slide, left, top + height, width, Pt(1), fill=Palette.GREY_400)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "대형 채널일수록 자체 브랜드 비중이 높아 믹스가 갈린다",
                     kicker="채널 규모 × 매출 믹스", source="출처: 예시 데이터")
    series_names = ["자체 브랜드", "제휴 상품", "기타"]
    # column WIDTH ∝ total; within each column, HEIGHT ∝ segment share.
    columns = [
        {"label": "대형마트", "total": 4200, "segments": [2520, 1260, 420]},
        {"label": "이커머스", "total": 3100, "segments": [1550, 1240, 310]},
        {"label": "편의점",   "total": 1700, "segments": [680,  765,  255]},
        {"label": "기타",     "total": 1000, "segments": [300,  500,  200]},
    ]
    add_marimekko(slide, MARGIN, Inches(2.15), Inches(8.0), Inches(4.1),
                  columns, series_names)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.2),
                "대형마트는 자체 브랜드가 60%인 반면 편의점은 40%에 그친다. "
                "채널 규모에 맞춰 브랜드 전략을 차등 적용하라.")
