"""RFM segmentation — customer segments scored on Recency / Frequency / Monetary (custom shapes).

A segment scorecard: each row is a named customer segment (Champions, Loyal, …), the three
columns are the RFM dimensions (R / F / M), and every cell is shaded by its 1–5 score —
deepening toward Palette.ACCENT so the highest-value cells read darkest. A quiet NAVY strip on
the left carries the segment name and its share of the base, so the eye sweeps from "who" (the
segment) to "how valuable" (the RFM heat) in one pass. One series carries the message (ACCENT),
the segment rail is muted navy, everything else is grey (data-ink discipline).
"""
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN)


def _shade(score, smax=5):
    """Interpolate a light ACCENT tint -> full ACCENT by score in [1, smax]; returns RGBColor."""
    f = max(0.0, min(1.0, (float(score) - 1.0) / max(1.0, float(smax) - 1.0)))
    # floor at a faint teal tint (not pure white) so a "1" cell still reads as part of the ramp
    base, acc = (0xDB, 0xEC, 0xED), Palette.ACCENT
    r = int(round(base[0] + (acc[0] - base[0]) * f))
    g = int(round(base[1] + (acc[1] - base[1]) * f))
    b = int(round(base[2] + (acc[2] - base[2]) * f))
    return RGBColor(r, g, b)


def add_rfm(slide, left, top, width, height, segments, dims=None, smax=5,
            label_w=None, header_h=None, gap=Pt(2.5)):
    """Draw an RFM segment heatmap inside the (left, top, width, height) box.

    segments: list of dicts
        {"name": str, "r": int, "f": int, "m": int, "share": str (optional)}
        r/f/m are 1..smax scores.
    dims: list[str] column captions (default Recency / Frequency / Monetary, 3 columns).
          The number of score columns follows len(dims).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    dims = dims or ["R\n최근성", "F\n구매빈도", "M\n구매금액"]
    keys = ["r", "f", "m"]
    nd = len(dims)
    ns = len(segments)
    label_w = int(label_w) if label_w else int(Inches(3.0))
    header_h = int(header_h) if header_h else int(Inches(0.5))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nd)
    row_h = grid_h // max(1, ns)

    # ── column headers: RFM dimensions across the top (quiet greys) ────────────
    add_text(slide, left, top, label_w - int(Inches(0.14)), header_h, "고객 세그먼트",
             size=10.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    for j, dl in enumerate(dims):
        cx = grid_x + j * col_w
        add_text(slide, cx, top, col_w, header_h, dl, size=10.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)

    for i, seg in enumerate(segments):
        name = seg.get("name", "")
        share = seg.get("share", "")
        ry = grid_y + i * row_h

        # segment rail (left gutter): a muted NAVY plate carrying name + share
        plate_x, plate_y = left + gap, ry + gap
        plate_w, plate_h = label_w - int(Inches(0.14)) - gap, row_h - gap
        add_rect(slide, plate_x, plate_y, plate_w, plate_h, fill=Palette.NAVY)
        if share:
            add_text(slide, plate_x + int(Inches(0.16)), plate_y,
                     plate_w - int(Inches(0.32)), plate_h, name, size=12, bold=True,
                     color=Palette.WHITE, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
            add_text(slide, plate_x, plate_y, plate_w - int(Inches(0.16)), plate_h,
                     share, size=10.5, bold=True, color=Palette.GREY_200,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_text(slide, plate_x + int(Inches(0.16)), plate_y,
                     plate_w - int(Inches(0.32)), plate_h, name, size=12, bold=True,
                     color=Palette.WHITE, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        for j in range(nd):
            cx = grid_x + j * col_w
            cell_x, cell_y = cx + gap, ry + gap
            cell_w, cell_h = col_w - gap, row_h - gap
            score = int(seg.get(keys[j], 0)) if j < len(keys) else 0
            add_rect(slide, cell_x, cell_y, cell_w, cell_h,
                     fill=_shade(score, smax), line=Palette.WHITE, line_w=Pt(1.5))
            # dark text on light cells, white text on saturated cells
            frac = (score - 1.0) / max(1.0, float(smax) - 1.0)
            txt_color = Palette.WHITE if frac >= 0.55 else Palette.GREY_900
            add_text(slide, cx, ry, col_w, row_h, str(score), size=12.5, bold=True,
                     color=txt_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "Champions·충성 고객이 매출을 견인하나, 이탈위험군 방어가 시급하다",
                     kicker="RFM 고객 세분화",
                     source="출처: 예시 데이터 · R/F/M 각 1~5점 척도")
    segments = [
        {"name": "Champions",   "r": 5, "f": 5, "m": 5, "share": "12%"},
        {"name": "충성 고객",     "r": 4, "f": 4, "m": 4, "share": "23%"},
        {"name": "잠재 고객",     "r": 4, "f": 2, "m": 2, "share": "28%"},
        {"name": "이탈위험군",    "r": 2, "f": 4, "m": 4, "share": "19%"},
        {"name": "이탈 고객",     "r": 1, "f": 1, "m": 2, "share": "18%"},
    ]
    add_rfm(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), segments)
    add_legend(slide, MARGIN + Inches(3.0), Inches(6.55),
               ["점수 낮음 (1)", "점수 높음 (5)"],
               [_shade(1), Palette.ACCENT])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "이탈위험군(19%)은 과거 우량 고객이나 최근성(R)이 2점으로 떨어졌다. "
                "리텐션 캠페인으로 우선 방어하라.")
