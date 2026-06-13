"""Big-stat hero — one dominant number that carries the whole slide.

The "single large number emphasis" slide: when one figure IS the message (a market size, a
payback period, a share-of-growth), give it the whole stage. A quiet label above, a very large
ACCENT number, a one-line so-what beneath, and an optional row of 2-3 supporting sub-stats.
Data-ink discipline: nothing competes with the hero number. Self-contained autoshapes (no native
chart) so every element stays editable in PowerPoint.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, FONT, add_text, add_rect,
                    add_action_title, MARGIN)


def add_big_stat(slide, left, top, width, height, value, label="", context="",
                 substats=None, value_size=96):
    """value: the hero number, pre-formatted (e.g. "42%", "₩1.2조", "14개월").
       label: quiet caption above the number. context: one-line so-what below.
       substats: optional list of up to 3 dicts {"value": str, "label": str}.
       Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    substats = substats or []

    # reserve a sub-stat row at the foot if present
    sub_h = int(Inches(1.15)) if substats else 0
    hero_h = height - sub_h

    # label (quiet caption, centered above the number)
    if label:
        add_text(slide, left, top + int(Inches(0.1)), width, int(Inches(0.5)),
                 label.upper(), size=14, bold=True, color=Palette.ACCENT,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # the hero number
    num_top = top + int(Inches(0.55))
    num_h = hero_h - int(Inches(0.55)) - (int(Inches(0.6)) if context else 0)
    add_text(slide, left, num_top, width, num_h, value, size=value_size, bold=True,
             color=Palette.ACCENT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # one-line so-what beneath the number
    if context:
        add_text(slide, left + int(Inches(1.0)), num_top + num_h, width - int(Inches(2.0)),
                 int(Inches(0.6)), context, size=14, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # supporting sub-stats row
    if substats:
        n = len(substats)
        gap = int(Inches(0.3))
        sw = (width - gap * (n - 1)) // n
        sy = top + hero_h
        # thin top rule to separate the supporting row
        add_rect(slide, left + int(Inches(1.5)), sy, width - int(Inches(3.0)), Pt(1),
                 fill=Palette.GREY_200)
        for i, s in enumerate(substats):
            sx = left + i * (sw + gap)
            add_text(slide, sx, sy + int(Inches(0.18)), sw, int(Inches(0.55)),
                     s.get("value", ""), size=30, bold=True, color=Palette.INK,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            add_text(slide, sx, sy + int(Inches(0.73)), sw, int(Inches(0.34)),
                     s.get("label", ""), size=10.5, color=Palette.GREY_600,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "프리미엄 한 세그먼트가 전체 시장 성장의 70%를 만든다",
                     kicker="기회의 크기", source="출처: 시장 추정 (예시)")
    add_big_stat(slide, MARGIN, Inches(2.1), Inches(12.23), Inches(4.9),
                 value="70%", label="프리미엄의 성장 기여도",
                 context="향후 3년 시장 성장분 1.2조 원 중 8,400억 원이 프리미엄에서 발생한다",
                 substats=[
                     {"value": "₩1.2조", "label": "3년 누적 시장 성장분"},
                     {"value": "42%", "label": "프리미엄의 현재 시장 비중"},
                     {"value": "+14%p", "label": "프리미엄 자사 점유율 상승 여력"},
                 ])
