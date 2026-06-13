"""Maturity heatmap — capabilities (rows) scored across maturity levels 1–5 (custom shapes).

A capability-maturity grid: each row is a capability, the five columns are maturity stages
(initial → optimized). Every cell up to the capability's CURRENT level is shaded — deepening
left→right toward Palette.ACCENT so the saturated edge marks where the capability stands today
— and the TARGET level is ringed in NAVY. The gap between the accent block and the navy ring is
the improvement runway, read at a glance across the whole operating model. One series carries
the message (ACCENT), the target marker is quiet navy, everything else is grey (data-ink).
"""
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN)


def _shade(frac):
    """Interpolate a light ACCENT tint -> full ACCENT by frac in [0,1]; returns RGBColor."""
    f = max(0.0, min(1.0, float(frac)))
    base, acc = Palette.GREY_100, Palette.ACCENT
    r = int(round(base[0] + (acc[0] - base[0]) * f))
    g = int(round(base[1] + (acc[1] - base[1]) * f))
    b = int(round(base[2] + (acc[2] - base[2]) * f))
    return RGBColor(r, g, b)


def add_maturity(slide, left, top, width, height, capabilities, levels=None,
                 label_w=None, header_h=None, gap=Pt(2.5)):
    """Draw a capability-maturity heatmap inside the (left, top, width, height) box.

    capabilities: list of dicts
        {"name": str, "current": int, "target": int}
        current/target are 1-based maturity levels (1..len(levels)).
    levels: list[str] column captions (default 5 stages, initial→optimized).
            The number of columns follows len(levels).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    levels = levels or ["1\n초기", "2\n반복", "3\n정의", "4\n관리", "5\n최적화"]
    nl = len(levels)
    nr = len(capabilities)
    label_w = int(label_w) if label_w else int(Inches(2.35))
    header_h = int(header_h) if header_h else int(Inches(0.5))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nl)
    row_h = grid_h // max(1, nr)

    # ── column headers: maturity levels across the top (quiet greys) ──────────
    for j, lv in enumerate(levels):
        cx = grid_x + j * col_w
        add_text(slide, cx, top, col_w, header_h, lv, size=10.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)

    for i, cap in enumerate(capabilities):
        name = cap.get("name", "")
        cur = int(cap.get("current", 0))
        tgt = int(cap.get("target", 0))
        ry = grid_y + i * row_h

        # capability label (left gutter), right-aligned into the grid
        add_text(slide, left, ry, label_w - int(Inches(0.14)), row_h, name,
                 size=11.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        for j in range(nl):
            lvl = j + 1
            cx = grid_x + j * col_w
            cell_x, cell_y = cx + gap, ry + gap
            cell_w, cell_h = col_w - gap, row_h - gap
            filled = lvl <= cur and cur > 0
            if filled:
                # deepen toward the current edge so the saturated cell = today's level
                frac = 0.45 + 0.55 * (lvl / cur) if cur else 0.0
                fill = _shade(frac)
            else:
                fill = Palette.GREY_100
            add_rect(slide, cell_x, cell_y, cell_w, cell_h,
                     fill=fill, line=Palette.WHITE, line_w=Pt(1.5))

            # current-level cell gets its number in white for a clear anchor
            if filled and lvl == cur:
                add_text(slide, cx, ry, col_w, row_h, str(cur), size=12, bold=True,
                         color=Palette.WHITE, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)

            # target marker — a hollow NAVY ring around the target cell
            if lvl == tgt and tgt > 0:
                inset = int(Pt(1.6))
                add_rect(slide, cell_x + inset, cell_y + inset,
                         cell_w - 2 * inset, cell_h - 2 * inset,
                         fill=None, line=Palette.NAVY, line_w=Pt(2.0))
                if not filled:
                    add_text(slide, cx, ry, col_w, row_h, str(tgt), size=12,
                             bold=True, color=Palette.NAVY, align=PP_ALIGN.CENTER,
                             anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "데이터·분석 역량이 목표 대비 가장 큰 격차를 보인다",
                     kicker="디지털 역량 성숙도 진단",
                     source="출처: 예시 데이터 · CMMI 5단계 기준")
    capabilities = [
        {"name": "전략·거버넌스",  "current": 3, "target": 4},
        {"name": "데이터·분석",    "current": 2, "target": 5},
        {"name": "고객 경험",      "current": 3, "target": 4},
        {"name": "프로세스 자동화", "current": 2, "target": 4},
        {"name": "기술 인프라",    "current": 4, "target": 5},
        {"name": "인재·조직문화",   "current": 2, "target": 3},
    ]
    add_maturity(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), capabilities)
    add_legend(slide, MARGIN + Inches(2.35), Inches(6.55),
               ["현재 수준", "목표 수준"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.4),
                "데이터·분석은 현재 2단계로 목표(5단계)와 3단계 격차다. "
                "여기에 역량 투자를 우선 배분하라.")
