"""Funnel — stage-to-stage conversion / sizing (custom shapes).

Centered bars whose width is proportional to each stage's value, showing drop-off from
stage to stage (e.g., a sales or signup conversion funnel).
"""
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from .theme import (Palette, SERIES, add_text, add_rect, add_action_title,
                    add_callout, MARGIN, lum)


def add_funnel(slide, left, top, width, height, stages, colors=None, show_drop=True):
    """stages: list[(label, value)]. Bars centered; width proportional to value.
    show_drop: annotate the stage-to-stage conversion % on the right."""
    colors = colors or SERIES
    left, top, width, height = int(left), int(top), int(width), int(height)
    vmax = max(v for _, v in stages) or 1
    n = len(stages)
    row = height // n
    barh = int(row * 0.72)
    prev = None
    for i, (label, val) in enumerate(stages):
        w = int(width * val / vmax)
        x = left + (width - w) // 2
        y = top + i * row
        fill = colors[i % len(colors)]
        add_rect(slide, x, y, w, barh, fill=fill)
        txt = f"{label}   {val:,}"
        # label INSIDE the bar only when it comfortably fits; otherwise centre it across
        # the full funnel width in dark ink so a narrow last bar never clips the text.
        need = int(Inches(0.12)) + len(txt) * int(Pt(7.2))
        if w >= need:
            add_text(slide, x, y, w, barh, txt, size=12, bold=True,
                     color=Palette.WHITE if lum(fill) < 0.55 else Palette.GREY_900,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_text(slide, left, y, width, barh, txt, size=12, bold=True,
                     color=Palette.INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if show_drop and prev is not None and prev > 0:
            conv = 100.0 * val / prev
            add_text(slide, left + width + int(Inches(0.1)), y, int(Inches(1.2)), barh,
                     f"{conv:.0f}%", size=11, bold=True, color=Palette.GREY_600,
                     anchor=MSO_ANCHOR.MIDDLE)
        prev = val
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "방문에서 구매까지 전환율은 단계마다 절반으로 떨어진다",
                     kicker="전환 퍼널", source="출처: 예시 데이터")
    add_funnel(slide, Inches(1.4), Inches(2.0), Inches(6.6), Inches(4.0),
               [("방문", 10000), ("가입", 4800), ("장바구니", 2100), ("구매", 900)])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "가입→장바구니 구간 이탈이 가장 크다. 여기에 개선을 집중하라.")
