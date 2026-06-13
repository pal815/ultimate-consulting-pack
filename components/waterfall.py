"""Waterfall (bridge) chart — how a total bridges from a start value to an end value
via a sequence of +/- drivers. Increases, decreases, and totals are colored distinctly.
"""
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from .theme import Palette, add_text, add_rect


def add_waterfall(slide, left, top, width, height, items, bar_frac=0.62,
                  value_fmt="{:+,.0f}", total_fmt="{:,.0f}", connectors=True):
    """items: list of dicts {"label": str, "value": float, "type": "start"|"delta"|"end"}
       - start/end: absolute bars measured from the baseline (0).
       - delta: floats on the running cumulative; sign sets color and direction.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    n = len(items)
    slot = width // n
    bar_w = int(slot * bar_frac)
    pad = (slot - bar_w) // 2

    # running cumulative + value range for scaling
    cum = 0.0
    tops, bots = [], []
    running = 0.0
    levels = []  # (bar_bottom_value, bar_top_value) in data units
    for it in items:
        t = it["type"]
        v = it["value"]
        if t == "start":
            lo, hi = 0.0, v
            running = v
        elif t == "end":
            lo, hi = 0.0, v
            running = v
        else:  # delta
            if v >= 0:
                lo, hi = running, running + v
            else:
                lo, hi = running + v, running
            running = running + v
        levels.append((lo, hi))
    vmax = max(hi for _, hi in levels)
    vmax = max(vmax, max(running, 0.0)) or 1.0
    scale = height / (vmax * 1.12)  # headroom for labels

    def y_of(val):
        return top + height - int(val * scale)

    prev_hi_y = None
    prev_x_end = None
    for i, (it, (lo, hi)) in enumerate(zip(items, levels)):
        t = it["type"]
        v = it["value"]
        bx = left + i * slot + pad
        y_top = y_of(hi)
        y_bot = y_of(lo)
        bh = max(int(Pt(2)), y_bot - y_top)
        if t in ("start", "end"):
            color = Palette.NAVY
        else:
            color = Palette.POS if v >= 0 else Palette.NEG
        add_rect(slide, bx, y_top, bar_w, bh, fill=color)

        # connector from previous bar's leading edge to this bar
        if connectors and prev_hi_y is not None and t == "delta":
            cy = prev_hi_y
            add_rect(slide, prev_x_end, cy, bx - prev_x_end, Pt(1), fill=Palette.GREY_400)
        # value label
        if t in ("start", "end"):
            lbl = total_fmt.format(v)
            ly = y_top - int(Inches(0.28))
        else:
            lbl = value_fmt.format(v)
            ly = y_top - int(Inches(0.26)) if v >= 0 else y_bot + int(Inches(0.03))
        add_text(slide, left + i * slot, ly, slot, Inches(0.24), lbl, size=10.5, bold=True,
                 color=(Palette.GREY_900 if t == "delta" else Palette.NAVY),
                 align=PP_ALIGN.CENTER)
        # category label under baseline
        add_text(slide, left + i * slot, top + height + int(Pt(4)), slot, Inches(0.5),
                 it["label"], size=10, color=Palette.GREY_600, align=PP_ALIGN.CENTER)

        # connector anchors at this step's post-value cumulative line
        prev_hi_y = y_of(hi if (t != "delta" or v >= 0) else lo)
        prev_x_end = bx + bar_w

    # baseline
    add_rect(slide, left, top + height, width, Pt(1), fill=Palette.GREY_400)
    return left, top, width, height
