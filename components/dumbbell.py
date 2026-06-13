"""Dumbbell (gap) chart — two points per category joined by a connector showing the change.

One horizontal row per category: a "before" marker and an "after" marker plotted on a shared
value axis, joined by a thin connector bar (the dumbbell handle) that makes the size of the gap
the dominant visual. The "after" / latest series is the one that carries the message, so it gets
the ACCENT fill; the "before" series is muted grey. End-value labels sit just outside each marker
and the per-row delta is printed in the right gutter (ACCENT when it improved, grey otherwise).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_dumbbell(slide, left, top, width, height, items, label_w=Inches(2.2),
                 value_w=Inches(0.95), value_fmt="{:,.0f}", delta_fmt="{:+,.0f}",
                 start_name="2023", end_name="2025", legend=True):
    """items: list of (label, start, end) — the two end values for each category.

    Both points are plotted on one shared scale spanning all values. The connector bar
    between them is the gap; the ``end`` marker uses ACCENT, the ``start`` marker is muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w, value_w = int(label_w), int(value_w)

    # plotting band sits between the left label gutter and the right delta gutter
    track_x = left + label_w
    track_w = width - label_w - value_w

    # shared value scale across every point, with a gutter so end-labels never clip
    vals = [v for _, s, e in items for v in (s, e)]
    vmin, vmax = min(vals), max(vals)
    span = (vmax - vmin) or 1.0
    pad = span * 0.06
    lo, hi = vmin - pad, vmax + pad
    inner = (track_w * 0.84)          # 8% gutter each side for the value labels
    x0 = track_x + (track_w - inner) / 2

    def xpos(v):
        return x0 + inner * (v - lo) / (hi - lo)

    n = len(items)
    row = height // n
    dot = int(min(row * 0.42, Inches(0.30)))    # marker diameter
    handle_h = int(Pt(3.2))                      # connector thickness
    lbl_w = int(Inches(0.78))                    # end-value label width

    # On tiny-gap rows the two markers would land within one diameter of each other and
    # fuse into a single blob, hiding the connector. Guarantee a minimum visible separation
    # between the marker CENTERS so a slice of handle always shows and the circles never
    # fully overlap. We keep the data midpoint fixed and spread the two centers symmetrically.
    min_sep = int(dot * 1.4)

    def separated(xs, xe, d):
        """Return drawn centers (xs, xe) and marker diameter, enforcing min_sep.

        The data midpoint is preserved so the row stays anchored on the value scale.
        For a tight gap we first shrink the marker (down to a 60%-of-nominal floor); only
        when the shrunk marker still cannot fit inside the real gap do we push the two
        centers symmetrically apart. Either way a connector segment is always left visible
        and the circles never fully overlap."""
        gap = abs(xe - xs)
        if gap >= min_sep:
            return xs, xe, d
        # diameter that would already satisfy 1.4× separation at the real gap, floored so
        # markers stay legible; ceiled at the nominal size so we never enlarge a marker
        dd = max(int(d * 0.60), min(d, int(gap / 1.4)))
        sep = max(gap, int(dd * 1.4))          # spread only if the floored marker needs it
        mid = (xs + xe) / 2.0
        a, b = int(mid - sep / 2), int(mid + sep / 2)
        return (a, b, dd) if xs <= xe else (b, a, dd)

    for i, (label, start, end) in enumerate(items):
        y = top + i * row
        cy = int(y + row / 2)                    # row center line
        xs, xe = int(xpos(start)), int(xpos(end))
        xs, xe, mdot = separated(xs, xe, dot)

        # connector "handle" — the gap, drawn first so the markers sit on top of it
        h_x = min(xs, xe)
        h_w = max(int(Pt(1.2)), abs(xe - xs))
        add_rect(slide, h_x, int(cy - handle_h / 2), h_w, handle_h, fill=Palette.GREY_400)

        # start marker (muted) — outline-style so it reads as the "from" point
        add_rect(slide, int(xs - mdot / 2), int(cy - mdot / 2), mdot, mdot,
                 fill=Palette.WHITE, line=Palette.GREY_600, line_w=Pt(1.6),
                 shape=MSO_SHAPE.OVAL)
        # end marker (highlight) — solid ACCENT, the series that carries the message
        add_rect(slide, int(xe - mdot / 2), int(cy - mdot / 2), mdot, mdot,
                 fill=Palette.ACCENT, shape=MSO_SHAPE.OVAL)

        # category label in the left gutter
        add_text(slide, left, y, label_w - int(Inches(0.12)), row, label,
                 size=11.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        # end-value labels just outside each marker (low value on the left, high on the right)
        x_left, v_left = (xs, start) if xs <= xe else (xe, end)
        x_right, v_right = (xe, end) if xs <= xe else (xs, start)
        c_left = Palette.GREY_600 if v_left == start else Palette.ACCENT
        c_right = Palette.ACCENT if v_right == end else Palette.GREY_600
        add_text(slide, int(x_left - mdot / 2) - lbl_w - int(Pt(4)), y, lbl_w, row,
                 value_fmt.format(v_left), size=9.5, bold=(c_left == Palette.ACCENT),
                 color=c_left, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, int(x_right + mdot / 2) + int(Pt(4)), y, lbl_w, row,
                 value_fmt.format(v_right), size=9.5, bold=(c_right == Palette.ACCENT),
                 color=c_right, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # per-row delta in the right gutter — ACCENT if it grew, grey if it shrank/flat
        delta = end - start
        add_text(slide, track_x + track_w + int(Inches(0.06)), y, value_w, row,
                 delta_fmt.format(delta), size=12, bold=True,
                 color=Palette.ACCENT if delta > 0 else Palette.GREY_600,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    if legend:
        # Mirror the actual markers: 2023 = hollow circle (white fill, grey outline),
        # 2025 = solid ACCENT circle. Draw small ovals as the glyphs rather than the
        # generic square legend so the key matches what's plotted in the rows.
        glyph = int(Pt(10))                         # legend marker diameter
        ly = top - int(Inches(0.34))
        lx = track_x
        keys = [(start_name, Palette.WHITE, Palette.GREY_600),
                (end_name, Palette.ACCENT, None)]
        for name, gfill, gline in keys:
            gy = int(ly) + int(Pt(2))
            add_rect(slide, lx, gy, glyph, glyph, fill=gfill,
                     line=gline, line_w=Pt(1.6), shape=MSO_SHAPE.OVAL)
            lx += glyph + int(Inches(0.08))
            tw = int(Inches(0.12) + Inches(0.17) * len(name))   # Hangul-aware width
            tb = add_text(slide, lx, ly, tw, Inches(0.3), name,
                          size=10, color=Palette.GREY_600)
            tb.text_frame.word_wrap = False
            lx += tw + int(Inches(0.2))

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "디지털 채널은 2년 만에 격차를 크게 벌리며 매장을 추월했다",
                     kicker="채널별 매출 비중 격차", source="출처: 예시 데이터")
    # 항목별 2023 vs 2025 격차 (매출 비중 %)
    add_dumbbell(slide, MARGIN, Inches(2.1), Inches(8.1), Inches(4.1),
                 [("디지털", 28, 47),
                  ("매장", 41, 33),
                  ("제휴 채널", 14, 22),
                  ("콜센터", 9, 5),
                  ("대리점", 6, 11),
                  ("기타", 2, 4)],
                 start_name="2023", end_name="2025", value_fmt="{:,.0f}%",
                 delta_fmt="{:+,.0f}%p")
    add_callout(slide, Inches(9.0), Inches(2.1), Inches(3.7), Inches(3.0),
                "디지털이 +19%p로 성장을 견인한다. 매장 비중 하락분을 디지털로 흡수하라.")
