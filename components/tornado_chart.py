"""Tornado (sensitivity) chart — mirrored horizontal bars around a center base case.

Each row is one input variable; the bar extends left for its low-case impact and right for its
high-case impact, both measured from the central base value. Rows are sorted by total swing
(|high-low|) so the most sensitive driver sits on top — the classic tornado shape. The widest
(most sensitive) variable is highlighted with ACCENT; the rest are muted.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_legend,
                    add_action_title, add_callout, MARGIN)


def add_tornado(slide, left, top, width, height, variables, base=0.0,
                value_fmt="{:+,.0f}", label_w=Inches(2.2), legend=True,
                low_name="하방", high_name="상방"):
    """variables: list of (label, low, high) — low/high are outcome values for each case.

    Bars are drawn relative to ``base`` (the central axis). Rows are sorted by total swing
    so the most sensitive driver is on top and gets the ACCENT highlight.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)

    # sort by magnitude of swing, largest first (tornado convention)
    rows = sorted(variables, key=lambda v: abs(v[2] - v[1]), reverse=True)

    # plotting band sits to the right of the label gutter
    plot_x = left + label_w
    plot_w = width - label_w
    cx = plot_x + plot_w // 2          # center axis (base case)

    # symmetric scale around the base from the largest deviation either side
    dev = 0.0
    for _, lo, hi in rows:
        dev = max(dev, abs(lo - base), abs(hi - base))
    dev = dev or 1.0
    half = plot_w / 2
    scale = (half * 0.9) / dev          # 10% gutter so end-labels never clip

    n = len(rows)
    row_h = height // n
    bar_h = int(row_h * 0.6)

    for i, (label, lo, hi) in enumerate(rows):
        y = top + i * row_h
        by = y + (row_h - bar_h) // 2
        # ONE convention for every row: downside (negative deviation) = grey on the LEFT,
        # upside (positive deviation) = teal ACCENT on the RIGHT. Sort lo/hi by value so the
        # encoding never flips when the caller passes (low, high) in either order.
        down_val, up_val = min(lo, hi), max(lo, hi)
        # ONE shared value→EMU scale for BOTH sides, anchored at the integer center axis.
        # Each half-length is |deviation| * scale, rounded once, so equal magnitudes
        # (e.g. ±440) map to bitwise-identical lengths left and right of cx; only genuinely
        # asymmetric data (e.g. -85/+90) differs. round() (not int truncation) keeps the
        # mapping centred to the nearest EMU on each side.
        down_len = round(max(0.0, base - down_val) * scale)   # left of axis (downside)
        up_len = round(max(0.0, up_val - base) * scale)         # right of axis (upside)
        x_lo = cx - down_len
        x_hi = cx + up_len

        # downside half: grey, left of the axis
        if down_len > 0:
            add_rect(slide, x_lo, by, down_len, bar_h, fill=Palette.GREY_400)
        # upside half: teal ACCENT, right of the axis
        if up_len > 0:
            add_rect(slide, cx, by, up_len, bar_h, fill=Palette.ACCENT)

        # variable label in the left gutter (top/most-sensitive row stays bold)
        add_text(slide, left, y, label_w - int(Inches(0.12)), row_h, label,
                 size=11, bold=(i == 0), color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        # value labels at the outer end of each side: negative on the left, positive on the right
        lbl_w = int(Inches(0.95))
        add_text(slide, x_lo - lbl_w - int(Pt(4)), by, lbl_w, bar_h,
                 value_fmt.format(down_val - base), size=9.5, bold=(i == 0),
                 color=Palette.GREY_600, align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x_hi + int(Pt(4)), by, lbl_w, bar_h,
                 value_fmt.format(up_val - base), size=9.5, bold=(i == 0),
                 color=(Palette.ACCENT if i == 0 else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # center axis line (the base case): centred ON cx so it overlays both bars equally and
    # the upside/downside halves stay visually mirror-symmetric about the axis.
    axis_w = int(Pt(1.4))
    add_rect(slide, cx - axis_w // 2, top, axis_w, height, fill=Palette.GREY_600)
    add_text(slide, cx - int(Inches(0.9)), top + height + int(Pt(3)),
             int(Inches(1.8)), Inches(0.24),
             f"기준 {base:,.0f}", size=9.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER)

    if legend:
        add_legend(slide, plot_x, top - int(Inches(0.34)),
                   [low_name, high_name], [Palette.GREY_400, Palette.ACCENT])

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "NPV는 판매가격과 원자재가에 가장 민감하다",
                     kicker="NPV 민감도 분석", source="출처: 예시 데이터")
    # base-case NPV = 1,200억; each variable's low/high outcome NPV (억원)
    add_tornado(slide, MARGIN, Inches(2.1), Inches(8.1), Inches(4.1),
                [("판매가격 ±10%", 760, 1640),
                 ("원자재가 ±10%", 880, 1520),
                 ("판매물량 ±10%", 970, 1430),
                 ("환율 ±5%", 1080, 1320),
                 ("할인율 ±0.5%p", 1115, 1290)],
                base=1200, value_fmt="{:+,.0f}")
    add_callout(slide, Inches(9.0), Inches(2.1), Inches(3.7), Inches(3.0),
                "판매가격 1%p 변화가 NPV를 가장 크게 흔든다. 가격 전략을 최우선으로 검증하라.")
