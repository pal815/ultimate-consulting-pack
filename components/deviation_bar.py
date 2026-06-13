"""Deviation bar — signed bars diverging left/right from a zero baseline.

Each row is one item; the bar extends RIGHT for a positive deviation (POS green) and LEFT for a
negative deviation (NEG red), both measured from a central zero axis. Rows are sorted by signed
value (most positive on top) so the chart reads as a ranked over/under-performance table — the
classic "budget variance" view. Reuses Palette.POS / Palette.NEG for the +/- semantics, with a
GREY_400 zero axis and muted grey value labels (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_legend,
                    add_action_title, add_callout, MARGIN)


def add_deviation_bar(slide, left, top, width, height, items,
                      value_fmt="{:+,.0f}", label_w=Inches(2.1), legend=True,
                      pos_name="초과", neg_name="미달", sort=True):
    """items: list of (label, value). value>0 draws right (POS), value<0 draws left (NEG).

    Bars diverge from a centered zero axis; a symmetric scale is fit from the largest absolute
    deviation either side. Rows are sorted most-positive-first by default. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)

    rows = sorted(items, key=lambda kv: kv[1], reverse=True) if sort else list(items)

    # plotting band sits to the right of the label gutter
    plot_x = left + label_w
    plot_w = width - label_w
    cx = plot_x + plot_w // 2          # center axis (zero)

    # symmetric scale around zero from the largest deviation either side
    dev = max((abs(v) for _, v in rows), default=0.0) or 1.0
    half = plot_w / 2
    scale = (half * 0.82) / dev        # gutter so end-labels never clip

    n = len(rows)
    row_h = height // n
    bar_h = int(row_h * 0.58)
    lbl_w = int(Inches(0.95))

    for i, (label, val) in enumerate(rows):
        y = top + i * row_h
        by = y + (row_h - bar_h) // 2
        off = int(val * scale)
        color = Palette.POS if val >= 0 else Palette.NEG

        if val >= 0:
            add_rect(slide, cx, by, max(int(Pt(1.5)), off), bar_h, fill=color)
            add_text(slide, cx + off + int(Pt(5)), by, lbl_w, bar_h,
                     value_fmt.format(val), size=9.5, bold=True, color=Palette.GREY_600,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_rect(slide, cx + off, by, max(int(Pt(1.5)), -off), bar_h, fill=color)
            add_text(slide, cx + off - lbl_w - int(Pt(5)), by, lbl_w, bar_h,
                     value_fmt.format(val), size=9.5, bold=True, color=Palette.GREY_600,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        # item label in the left gutter
        add_text(slide, left, y, label_w - int(Inches(0.12)), row_h, label,
                 size=11, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # center zero axis
    add_rect(slide, cx, top, Pt(1.4), height, fill=Palette.GREY_600)
    add_text(slide, cx - int(Inches(0.9)), top + height + int(Pt(3)),
             int(Inches(1.8)), Inches(0.24),
             "기준 0", size=9.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER)

    if legend:
        add_legend(slide, plot_x, top - int(Inches(0.34)),
                   [pos_name, neg_name], [Palette.POS, Palette.NEG])

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "마케팅·물류는 예산을 크게 초과한 반면 인건비는 절감됐다",
                     kicker="부문별 예산 대비 차이", source="출처: 예시 데이터 (단위: 백만원)")
    # 항목별 예산 대비 차이 7개 (실제-예산; +면 초과, -면 미달)
    add_deviation_bar(slide, MARGIN, Inches(2.1), Inches(8.1), Inches(4.2),
                      [("마케팅", 182),
                       ("물류", 124),
                       ("IT/시스템", 47),
                       ("원자재", 12),
                       ("출장/접대", -38),
                       ("외주용역", -96),
                       ("인건비", -154)],
                      value_fmt="{:+,.0f}")
    add_callout(slide, Inches(9.0), Inches(2.1), Inches(3.7), Inches(3.0),
                "마케팅 초과(+182)가 인건비 절감(-154)을 거의 상쇄한다. "
                "마케팅 ROI 점검을 최우선 과제로 두라.")
