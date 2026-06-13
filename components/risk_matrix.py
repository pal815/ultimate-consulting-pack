"""Risk matrix — probability (Y) x impact (X), cells heat-graded by risk score.

The canonical risk-assessment view: a 5x5 (or 4x4) grid spanned by likelihood up
the Y axis (Low at bottom → High at top) and impact across the X axis (Low at left
→ High at right). Each cell is shaded by its risk SCORE (probability x impact) on a
green → amber → red heat ramp, so the top-right corner reads "high-likelihood,
high-impact" at a glance. Individual risks are dropped into their cells as numbered
dots with labels; the focal / priority risk is ringed in teal ACCENT so the eye
lands on the one that drives the action. Self-contained: cells and markers are drawn
autoshapes (no native chart) so it always renders cleanly at presentation size.
"""
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from collections import defaultdict
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _lerp(a, b, f):
    """Interpolate two RGBColors a→b by f in [0,1]; returns an RGBColor."""
    f = max(0.0, min(1.0, float(f)))
    return RGBColor(int(round(a[0] + (b[0] - a[0]) * f)),
                    int(round(a[1] + (b[1] - a[1]) * f)),
                    int(round(a[2] + (b[2] - a[2]) * f)))


def _heat(score, smax):
    """Risk-score heat fill: green (low) → amber (mid) → red (high).

    Uses muted tints of POS / ACCENT2 / NEG so the grid stays a quiet backdrop for
    the dots and the deck's accent discipline (the teal highlight) still reads.
    """
    f = max(0.0, min(1.0, score / float(smax))) if smax else 0.0
    lo = _lerp(Palette.WHITE, Palette.POS, 0.42)        # soft green
    mid = _lerp(Palette.WHITE, Palette.ACCENT2, 0.46)   # soft amber
    hi = _lerp(Palette.WHITE, Palette.NEG, 0.60)        # soft red
    return _lerp(lo, mid, f / 0.5) if f <= 0.5 else _lerp(mid, hi, (f - 0.5) / 0.5)


def add_risk_matrix(slide, left, top, width, height, risks, n=5, highlight=None,
                    x_title="영향도 (Impact)", y_title="발생 확률 (Probability)",
                    levels=("매우 높음", "높음", "보통", "낮음", "매우 낮음")):
    """Draw a probability-impact risk matrix inside the (left, top, width, height) box.

    risks: list of dicts
        {"id": str, "label": str, "prob": int(1..n), "impact": int(1..n)}
        prob 1=lowest .. n=highest (Y axis, bottom→top); impact 1=lowest .. n=highest
        (X axis, left→right). `id` is the short token shown in the dot (e.g. "R1").
    n: grid size (5 → 5x5, 4 → 4x4). Cells are heat-graded by prob*impact.
    highlight: the risk `id` ringed in teal ACCENT (defaults to the highest-score risk).
    levels: the n tick captions, ordered HIGH→LOW (used for both axes).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    n = int(n)
    risks = list(risks or [])
    levels = list(levels)[:n] or [str(n - i) for i in range(n)]

    # ── layout: left gutter (Y title + tick labels) and bottom gutter (X title) ─
    axis_w = int(Inches(1.18))     # left gutter: y-axis title + likelihood ticks
    axis_h = int(Inches(0.74))     # bottom gutter: impact ticks + x-axis title
    grid_x = left + axis_w
    grid_y = top
    grid_w = width - axis_w
    grid_h = height - axis_h
    cw = grid_w // n
    ch = grid_h // n
    # snap the grid to the integer cell size so borders meet exactly
    grid_w = cw * n
    grid_h = ch * n

    smax = float(n * n)            # max risk score = n x n

    # ── heat-graded cells: row 0 = top (High prob), col 0 = left (Low impact) ───
    for row in range(n):
        prob = n - row                       # top row = highest probability
        for col in range(n):
            impact = col + 1                 # left col = lowest impact
            score = prob * impact
            cx = grid_x + col * cw
            cy = grid_y + row * ch
            add_rect(slide, cx, cy, cw, ch, fill=_heat(score, smax),
                     line=Palette.WHITE, line_w=Pt(2))

    # outer frame on top of the cells (clean single border)
    add_rect(slide, grid_x, grid_y, grid_w, grid_h, fill=None,
             line=Palette.GREY_400, line_w=Pt(1))

    # ── Y tick labels (likelihood, High at top → Low at bottom) ────────────────
    tick_w = int(Inches(0.66))
    for row in range(n):
        cy = grid_y + row * ch
        add_text(slide, left + axis_w - tick_w, cy, tick_w - int(Inches(0.07)), ch,
                 levels[row], size=9, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    # ── X tick labels (impact, Low at left → High at right) ────────────────────
    for col in range(n):
        cx = grid_x + col * cw
        add_text(slide, cx, grid_y + grid_h + int(Inches(0.02)), cw, int(Inches(0.30)),
                 levels[n - 1 - col], size=9, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── axis titles ────────────────────────────────────────────────────────────
    # X title under its tick row, centred on the grid
    add_text(slide, grid_x, grid_y + grid_h + int(Inches(0.34)), grid_w, int(Inches(0.28)),
             f"{x_title}  (낮음 → 높음)", size=11, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    # Y title: vertical text reading bottom-to-top in the far-left gutter. A textbox
    # rotates about its own centre, so build a box whose CENTRE sits in the gutter,
    # sized grid_h (long) x band (short); after a 270° turn its long side runs
    # vertically and fills the grid height.
    if y_title:
        band = int(Inches(0.30))
        yc = grid_y + grid_h // 2
        xc = left + band // 2
        ytb = add_text(slide, int(xc - grid_h // 2), int(yc - band // 2),
                       grid_h, band, f"{y_title}  (낮음 → 높음)", size=11, bold=True,
                       color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                       anchor=MSO_ANCHOR.MIDDLE)
        ytb.text_frame.word_wrap = False
        ytb.rotation = 270

    # ── decide the highlight (explicit id, else the highest-score risk) ─────────
    hi_id = highlight
    if hi_id is None and risks:
        hi_id = max(risks, key=lambda r: int(r.get("prob", 1)) * int(r.get("impact", 1))
                    ).get("id")

    # ── risk markers: numbered dots dropped into their (impact, prob) cell ──────
    # group by cell so several risks in one cell fan out instead of overlapping
    cells = defaultdict(list)
    for r in risks:
        prob = max(1, min(n, int(r.get("prob", 1))))
        impact = max(1, min(n, int(r.get("impact", 1))))
        col = impact - 1                      # low impact → left col
        row = n - prob                        # high prob → top row
        cells[(col, row)].append(r)

    d = int(min(cw, ch) * 0.46)               # dot diameter
    for (col, row), group in cells.items():
        cx0 = grid_x + col * cw
        cy0 = grid_y + row * ch
        k = len(group)
        for j, r in enumerate(group):
            # fan multiple dots in one cell along a short horizontal row
            ox = 0.0 if k == 1 else (j - (k - 1) / 2.0) * (cw - d) * 0.62 / k
            bx = int(cx0 + (cw - d) / 2 + ox)
            by = int(cy0 + (ch - d) / 2)
            bx = max(cx0 + int(Pt(2)), min(bx, cx0 + cw - d - int(Pt(2))))

            is_hi = (r.get("id") == hi_id)
            fill = Palette.ACCENT if is_hi else Palette.NAVY
            dot = add_rect(slide, bx, by, d, d, fill=fill,
                           line=Palette.WHITE, line_w=Pt(2), shape=MSO_SHAPE.OVAL)
            # the focal risk gets a second teal ring so it reads even on a red cell
            if is_hi:
                pad = int(Pt(2.4))
                add_rect(slide, bx - pad, by - pad, d + 2 * pad, d + 2 * pad,
                         fill=None, line=Palette.ACCENT, line_w=Pt(1.75),
                         shape=MSO_SHAPE.OVAL)
            # id token centred in the dot (white on the dark fill)
            add_text(slide, bx, by, d, d, str(r.get("id", "")), size=10.5, bold=True,
                     color=Palette.WHITE, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "공급망 차질(R2)은 발생 확률·영향 모두 최고로, 최우선 완화 대상이다",
                     kicker="리스크 매트릭스 (확률-영향)",
                     source="출처: 예시 데이터 · 셀 음영 = 리스크 점수(확률×영향)")
    # prob / impact: 1=매우 낮음 .. 5=매우 높음
    risks = [
        {"id": "R1", "label": "환율 변동",     "prob": 4, "impact": 3},
        {"id": "R2", "label": "공급망 차질",   "prob": 5, "impact": 5},
        {"id": "R3", "label": "핵심 인력 이탈", "prob": 3, "impact": 4},
        {"id": "R4", "label": "규제 강화",     "prob": 2, "impact": 2},
    ]
    add_risk_matrix(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                    risks, n=5, highlight="R2")
    # risk register key, below the grid, so the dot tokens read as named risks
    add_text(slide, MARGIN + Inches(1.18), Inches(6.62), Inches(6.8), Inches(0.6),
             "R1 환율 변동    R2 공급망 차질    R3 핵심 인력 이탈    R4 규제 강화",
             size=9.5, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.4),
                "공급망 차질(R2)은 우상단 고확률·고영향 구간에 위치해 즉시 완화가 필요하다. "
                "이중 소싱과 안전재고로 확률·영향을 함께 낮춰라. 핵심 인력 이탈(R3)도 "
                "영향이 커 후속 관리 대상이다.")
