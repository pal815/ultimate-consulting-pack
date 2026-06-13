"""RICE prioritization scoring — initiatives ranked by (Reach x Impact x Confidence) / Effort.

A scored decision table: each row is a candidate initiative, the four input columns hold its
Reach / Impact / Confidence / Effort inputs, and the final column carries the computed RICE
score = (Reach x Impact x Confidence) / Effort. Rows are sorted by score (highest first) and the
top-ranked initiative is highlighted with a Palette.ACCENT rank chip, an accent score plate, and
a full-row tint, so the eye lands on "what to do next" immediately. A faint teal score-bar behind
each score makes the gap between initiatives readable at a glance. One accent carries the message;
navy headers and greys for the rest (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    MARGIN)


def _rice(reach, impact, confidence, effort):
    """RICE score = (Reach x Impact x Confidence) / Effort. Confidence is a 0..1 fraction."""
    eff = float(effort) if effort else 1.0
    return (float(reach) * float(impact) * float(confidence)) / max(1e-9, eff)


def add_rice(slide, left, top, width, height, initiatives, label_w=None,
             header_h=None, gap=Pt(2)):
    """Draw a RICE prioritization table inside the (left, top, width, height) box.

    initiatives: list of dicts, one per candidate initiative
        {"name": str,
         "reach": float,        # users / events reached per period
         "impact": float,       # per-user impact weight (e.g., 3=massive .. 0.25=minimal)
         "confidence": float,   # 0..1 confidence fraction (e.g., 0.8 = 80%)
         "effort": float}       # person-months of work
    Rows are sorted by computed RICE score (highest first); the top row is highlighted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # compute scores, then sort highest-first (the canonical RICE ranking)
    rows = []
    for it in initiatives:
        s = _rice(it.get("reach", 0), it.get("impact", 0),
                  it.get("confidence", 0), it.get("effort", 1))
        rows.append((s, it))
    rows.sort(key=lambda r: r[0], reverse=True)
    smax = max((s for s, _ in rows), default=1.0) or 1.0

    nr = len(rows)
    # column model: [rank] [initiative name] [Reach][Impact][Conf][Effort] [RICE score]
    label_w = int(label_w) if label_w else int(Inches(2.95))
    header_h = int(header_h) if header_h else int(Inches(0.62))
    rank_w = int(Inches(0.5))
    score_w = int(Inches(1.55))

    name_x = left + rank_w
    name_w = label_w - rank_w
    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w - score_w
    grid_h = height - header_h
    score_x = left + width - score_w
    n_inputs = 4
    col_w = grid_w // n_inputs
    row_h = grid_h // max(1, nr)

    input_heads = ["Reach\n도달 규모", "Impact\n영향도", "Confidence\n확신도", "Effort\n공수(MM)"]

    # ── header band ─────────────────────────────────────────────────────────
    add_text(slide, name_x + int(Inches(0.04)), top, name_w, header_h, "이니셔티브",
             size=10.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    for j, h in enumerate(input_heads):
        cx = grid_x + j * col_w
        add_text(slide, cx, top, col_w, header_h, h, size=9.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # RICE score header sits in a NAVY plate so the "answer" column reads as the destination
    add_rect(slide, score_x + gap, top, score_w - 2 * gap, header_h - gap, fill=Palette.NAVY)
    add_text(slide, score_x, top, score_w, header_h, "RICE\n점수", size=11, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── rows ────────────────────────────────────────────────────────────────
    for i, (score, it) in enumerate(rows):
        ry = grid_y + i * row_h
        is_top = (i == 0)

        # full-row wash: top row teal-tinted; others zebra grey
        if is_top:
            add_rect(slide, left, ry, width, row_h, fill=Palette.GREY_100)
        elif i % 2 == 1:
            add_rect(slide, left, ry, width, row_h, fill=Palette.GREY_100)

        # rank chip — accent for #1, muted navy for the rest
        chip = int(Inches(0.32))
        chip_x = left + (rank_w - chip) // 2
        chip_y = ry + (row_h - chip) // 2
        add_rect(slide, chip_x, chip_y, chip, chip,
                 fill=(Palette.ACCENT if is_top else Palette.GREY_400),
                 shape=MSO_SHAPE.OVAL)
        add_text(slide, chip_x, chip_y, chip, chip, str(i + 1), size=11, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # initiative name
        add_text(slide, name_x + int(Inches(0.06)), ry, name_w - int(Inches(0.1)), row_h,
                 it.get("name", ""), size=11.5, bold=is_top,
                 color=(Palette.NAVY if is_top else Palette.GREY_900),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # input cells: Reach / Impact / Confidence(as %) / Effort
        reach = it.get("reach", 0)
        impact = it.get("impact", 0)
        conf = it.get("confidence", 0)
        effort = it.get("effort", 0)
        vals = [
            "{:,.0f}".format(float(reach)),
            ("{:.2f}".format(float(impact))).rstrip("0").rstrip("."),
            "{:.0%}".format(float(conf)),
            ("{:.1f}".format(float(effort))).rstrip("0").rstrip("."),
        ]
        for j, v in enumerate(vals):
            cx = grid_x + j * col_w
            add_text(slide, cx, ry, col_w, row_h, v, size=11.5, bold=False,
                     color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)

        # RICE score cell: a faint teal score-bar (length ∝ score) + the value plate
        frac = max(0.0, min(1.0, score / smax))
        cell_x = score_x + gap
        cell_w = score_w - 2 * gap
        bar_pad = int(Inches(0.08))
        bar_h = max(int(Inches(0.18)), row_h - 2 * bar_pad)
        bar_full = cell_w - 2 * bar_pad
        bar_len = max(int(Inches(0.04)), int(bar_full * frac))
        bar_x = cell_x + bar_pad
        bar_y = ry + (row_h - bar_h) // 2
        # track (light grey) then fill (accent for #1, muted navy otherwise)
        add_rect(slide, bar_x, bar_y, bar_full, bar_h, fill=Palette.GREY_200)
        add_rect(slide, bar_x, bar_y, bar_len, bar_h,
                 fill=(Palette.ACCENT if is_top else Palette.GREY_400))
        # score value over the bar — white only when the saturated fill comfortably
        # spans the CENTERED value; otherwise dark so the centered digits never fall
        # onto the light-grey track tail (frac in ~0.5..0.75 leaves the right digits
        # off the fill, washing out white text). 0.85 keeps white safely on the fill.
        add_text(slide, cell_x, ry, cell_w, row_h, "{:,.0f}".format(score),
                 size=13, bold=True,
                 color=(Palette.WHITE if frac >= 0.85 else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # thin white row separators for a crisp, ruled look
    for i in range(1, nr):
        sy = grid_y + i * row_h
        add_rect(slide, left, sy, width, Pt(0.75), fill=Palette.WHITE)
    # vertical rule splitting inputs from the RICE answer column
    add_rect(slide, score_x - gap, top, Pt(1.0), height, fill=Palette.GREY_200)

    # accent outline + "1순위" tag around the top initiative's score cell
    add_rect(slide, score_x + gap, grid_y, score_w - 2 * gap, row_h, fill=None,
             line=Palette.ACCENT, line_w=Pt(1.75))
    tag_w = int(Inches(0.92))
    tag_h = int(Inches(0.3))
    add_rect(slide, score_x + (score_w - tag_w) // 2, top + height + int(Inches(0.08)),
             tag_w, tag_h, fill=Palette.ACCENT, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(slide, score_x + (score_w - tag_w) // 2, top + height + int(Inches(0.08)),
             tag_w, tag_h, "1순위", size=10.5, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # formula footnote under the table
    add_text(slide, left, top + height + int(Inches(0.46)), width, int(Inches(0.26)),
             "RICE = (Reach x Impact x Confidence) / Effort", size=9,
             color=Palette.GREY_400, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "모바일 온보딩 개선이 RICE 점수 최상위로, 다음 분기 1순위로 추진한다",
                     kicker="RICE 우선순위 스코어링",
                     source="출처: 예시 데이터 · Impact 척도 3=매우높음~0.25=미미, Confidence=확신도(%)")
    initiatives = [
        {"name": "모바일 온보딩 개선",  "reach": 8000, "impact": 2.0, "confidence": 0.80, "effort": 2.0},
        {"name": "추천 알고리즘 고도화", "reach": 5000, "impact": 3.0, "confidence": 0.50, "effort": 4.0},
        {"name": "결제 단계 간소화",    "reach": 3500, "impact": 2.0, "confidence": 0.90, "effort": 1.5},
        {"name": "다국어 지원 확대",    "reach": 6000, "impact": 1.0, "confidence": 0.70, "effort": 5.0},
    ]
    add_rice(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.0), initiatives)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "모바일 온보딩 개선은 넓은 도달과 낮은 공수로 RICE 점수가 가장 높다. "
                "추천 알고리즘은 영향도는 크나 확신도·공수에서 밀려 후순위로 둔다.")
