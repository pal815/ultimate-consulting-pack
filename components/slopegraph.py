"""Slopegraph — before/after for several items, each a line between its two values.

Two value columns (a left "before" axis and a right "after" axis); every item is a
straight line connecting its two points, so the slope reads as the change at a glance.
Risers (value went up) are highlighted with ACCENT — the one series that carries the
message — while fallers are muted to grey, keeping the eye on what grew. End labels sit
in the gutters; markers anchor each value. python-pptx has no line-segment primitive, so
each slope is drawn as a thin rotated rectangle (the library's connector idiom).
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_legend,
                    add_action_title, add_callout, MARGIN)


def add_slopegraph(slide, left, top, width, height, items, left_label, right_label,
                   value_fmt="{:.1f}", label_w=Inches(1.85), value_w=Inches(0.95),
                   legend=True, rise_name="상승", fall_name="하락"):
    """items: list of (label, before, after).

    Each item is a line from its ``before`` value (left axis) to its ``after`` value
    (right axis). Lines that rise are highlighted with ACCENT; flat/falling lines are
    muted to grey. ``label_w`` is the left name gutter, ``value_w`` the value gutters
    flanking each axis.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w, value_w = int(label_w), int(value_w)

    # plotting band sits between the two value gutters; the name gutter is on the far left
    axis_l = left + label_w + value_w
    axis_r = left + width - value_w
    plot_w = axis_r - axis_l

    # column header height + a little breathing room at top/bottom for end labels
    head_h = int(Inches(0.34))
    pad = int(Inches(0.24))
    py = top + head_h + pad
    ph = height - head_h - 2 * pad

    # shared linear scale across both columns so slopes are comparable
    vals = [v for _, b, a in items for v in (b, a)]
    vmin, vmax = min(vals), max(vals)
    span = (vmax - vmin) or 1.0
    # 8% headroom top and bottom so markers/labels never clip the band
    def y_of(v):
        frac = (v - vmin) / span
        return py + int(ph * (1.0 - (0.08 + 0.84 * frac)))

    # ── column header labels (the two axes) ──────────────────────────────────
    add_text(slide, axis_l - value_w, top, value_w + int(Inches(0.6)), head_h,
             left_label, size=12, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, axis_r - int(Inches(0.6)), top, value_w + int(Inches(0.6)), head_h,
             right_label, size=12, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── faint vertical axis rules anchoring each column ───────────────────────
    add_rect(slide, int(axis_l - Pt(0.6)), py, Pt(1.2), ph, fill=Palette.GREY_200)
    add_rect(slide, int(axis_r - Pt(0.6)), py, Pt(1.2), ph, fill=Palette.GREY_200)

    mk = int(Inches(0.085))             # marker diameter
    seg_t = Pt(2.0)
    lbl_h = int(Inches(0.26))

    # sort so the steepest risers draw last (sit on top of muted lines)
    order = sorted(range(len(items)), key=lambda i: items[i][2] - items[i][1])

    for i in order:
        label, before, after = items[i]
        riser = after > before
        color = Palette.ACCENT if riser else Palette.GREY_400
        y1, y2 = y_of(before), y_of(after)

        # the slope line (rotated thin rect — library connector idiom)
        _connector(slide, axis_l, y1, axis_r, y2, seg_t, color)

        # end markers
        for cx, cy in ((axis_l, y1), (axis_r, y2)):
            add_rect(slide, int(cx - mk / 2), int(cy - mk / 2), mk, mk,
                     fill=color, shape=MSO_SHAPE.OVAL)

        bold = riser
        # left gutter: item name (right-aligned, hugging the before-value column)
        add_text(slide, left, int(y1 - lbl_h / 2), label_w, lbl_h, label,
                 size=11, bold=bold, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        # before value (just left of the left axis)
        add_text(slide, left + label_w, int(y1 - lbl_h / 2),
                 value_w - int(Pt(5)), lbl_h, value_fmt.format(before),
                 size=10.5, bold=bold, color=Palette.GREY_600,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        # after value (just right of the right axis), colored to match the line
        add_text(slide, axis_r + int(Pt(5)), int(y2 - lbl_h / 2),
                 value_w - int(Pt(5)), lbl_h, value_fmt.format(after),
                 size=10.5, bold=bold,
                 color=(Palette.ACCENT if riser else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    if legend:
        add_legend(slide, axis_l, top + height + int(Inches(0.06)),
                   [rise_name, fall_name], [Palette.ACCENT, Palette.GREY_400])

    return left, top, width, height


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Draw a straight line segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def demo(slide):
    add_action_title(slide, "프리미엄과 신생 브랜드가 점유율을 키우는 사이 기존 강자는 밀렸다",
                     kicker="브랜드 점유율 2023 → 2025", source="출처: 예시 데이터")
    # (브랜드, 2023 점유율, 2025 점유율) — 단위 %
    items = [
        ("A 프리미엄", 18.0, 27.0),
        ("B 가성비", 12.0, 19.0),
        ("C 전통강자", 31.0, 24.0),
        ("D 레거시", 23.0, 16.0),
        ("E 신생", 6.0, 14.0),
    ]
    add_slopegraph(slide, MARGIN, Inches(2.05), Inches(7.9), Inches(4.25),
                   items, left_label="2023", right_label="2025",
                   value_fmt="{:.0f}%")
    add_callout(slide, Inches(9.0), Inches(2.05), Inches(3.7), Inches(3.1),
                "프리미엄·가성비·신생 3개 브랜드가 점유율을 흡수했다. "
                "중간 포지션의 전통 브랜드는 양극화에 밀리고 있다.")
