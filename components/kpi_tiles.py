"""KPI tiles — a dashboard header row of 3-5 metric tiles (custom shapes).

The standard executive-dashboard opener: a single row of equal-width tiles, each carrying one
metric — a quiet label on top, a big bold number, and a colored delta chip whose arrow shows the
direction of change (▲ rose / ▼ fell) and whose color shows whether that is good (POS green) or
bad (NEG red) — so a churn rise reads ▲ in red. Following data-ink discipline ONE
tile carries the headline message: it is filled in ACCENT (white type), while the rest sit on a
clean white card with a thin grey rule so the eye lands on the metric that matters. Self-contained
autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_kpi_tiles(slide, left, top, width, height, tiles, highlight=0,
                  gap=Inches(0.22), good_up=True):
    """Draw a row of KPI tiles inside the (left, top, width, height) box.

    tiles: list of dicts (3-5 of them), each
        {"label": str,            # the metric name (quiet caption on top)
         "value": str,            # the big number, pre-formatted (e.g. "₩1,240억", "72")
         "delta": float | None,   # signed change; +ve draws ▲, -ve ▼ (None hides the chip)
         "delta_fmt": str,        # optional, default "{:+.1f}%p" -> e.g. "+3.2%p"
         "sub": str}              # optional period/footnote caption (e.g. "전년 대비")
    highlight: index of the one tile filled in ACCENT (the headline metric); the rest sit on
        white cards. Pass highlight=None for no highlight.
    good_up: if True a positive delta is "good" (POS green) and negative is NEG red; set False
        to invert the semantics (e.g. churn, cost) per tile via each tile's "good_up" key.

    Tiles are laid on an equal-width grid across the full box width. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    n = max(1, len(tiles))
    tile_w = (width - gap * (n - 1)) // n

    # vertical rhythm inside a tile: top accent rule, label, big number, delta chip
    pad = int(Inches(0.20))
    rule_h = int(Pt(3))
    label_h = int(Inches(0.34))
    delta_h = int(Inches(0.34))

    for i, t in enumerate(tiles):
        is_key = (highlight is not None and i == highlight)
        x = left + i * (tile_w + gap)

        # ── card: ACCENT fill for the headline tile, else white with a quiet grey rule ──
        if is_key:
            card_fill = Palette.ACCENT
            card_line = None
            lbl_color = Palette.GREY_100
            num_color = Palette.WHITE
            sub_color = Palette.GREY_200
        else:
            card_fill = Palette.WHITE
            card_line = Palette.GREY_200
            lbl_color = Palette.GREY_600
            num_color = Palette.INK
            sub_color = Palette.GREY_400
        add_rect(slide, x, top, tile_w, height, fill=card_fill, line=card_line,
                 line_w=Pt(1))

        # thin top rule — ACCENT on white cards (a spark of color), white on the key tile
        add_rect(slide, x, top, tile_w, rule_h,
                 fill=Palette.WHITE if is_key else Palette.ACCENT)

        inner_x = x + pad
        inner_w = tile_w - 2 * pad

        # ── metric label (quiet caption on top) ───────────────────────────────
        ly = top + rule_h + int(Inches(0.06))
        add_text(slide, inner_x, ly, inner_w, label_h, t.get("label", ""),
                 size=11.5, bold=True, color=lbl_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

        # ── delta chip + period caption sit at the foot of the card ───────────
        delta = t.get("delta", None)
        sub = t.get("sub", "")
        chip_y = top + height - pad - delta_h
        if delta is not None:
            tile_good_up = t.get("good_up", good_up)
            is_good = (delta >= 0) if tile_good_up else (delta <= 0)
            dcolor = Palette.POS if is_good else Palette.NEG
            # arrow = direction of change (sign of delta), color = good/bad.
            # So an unfavorable RISE like churn shows ▲ (it went up) in red,
            # never a ▼ that would contradict the "+" sign or the narrative.
            arrow = "▲" if delta >= 0 else "▼"   # ▲ rose / ▼ fell
            dfmt = t.get("delta_fmt", "{:+.1f}%p")
            dtext = f"{arrow} {dfmt.format(delta)}"
            # on the ACCENT tile the green/red would clash, so the delta goes white+bold
            dcolor = Palette.WHITE if is_key else dcolor
            add_text(slide, inner_x, chip_y, inner_w, delta_h, dtext,
                     size=12.5, bold=True, color=dcolor,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
            if sub:
                add_text(slide, inner_x, chip_y + delta_h, inner_w, int(Inches(0.24)),
                         sub, size=9, bold=False, color=sub_color,
                         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        elif sub:
            add_text(slide, inner_x, chip_y, inner_w, delta_h, sub,
                     size=9, bold=False, color=sub_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # ── the big number — fills the space between label and delta chip ─────
        num_top = ly + label_h
        num_h = chip_y - num_top
        add_text(slide, inner_x, num_top, inner_w, num_h, t.get("value", ""),
                 size=30, bold=True, color=num_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "매출과 고객 수는 두 자릿수로 성장했으나 이탈률 상승이 유일한 경고 신호다",
                     kicker="핵심 성과 대시보드", source="출처: 예시 데이터 · 전년 동기 대비")
    # 4개 핵심 지표 + 증감 (매출은 헤드라인 지표로 ACCENT 강조; 이탈률은 낮을수록 좋음)
    # level metrics (매출·고객 수) move by a growth "%"; rate metrics (이익률·이탈률) by "%p"
    tiles = [
        {"label": "총매출",     "value": "₩1,240억", "delta": 18.4, "sub": "전년 대비",
         "delta_fmt": "{:+.1f}%"},
        {"label": "활성 고객",  "value": "82.5만",   "delta": 12.1, "sub": "전년 대비",
         "delta_fmt": "{:+.1f}%"},
        {"label": "영업이익률", "value": "14.2%",    "delta": 2.3,  "sub": "전년 대비"},
        {"label": "월 이탈률",  "value": "5.8%",     "delta": 1.4,  "sub": "전년 대비",
         "good_up": False},
    ]
    add_kpi_tiles(slide, MARGIN, Inches(2.4), Inches(12.23), Inches(2.5),
                  tiles, highlight=0)
    add_callout(slide, MARGIN, Inches(5.4), Inches(12.23), Inches(1.2),
                "매출(+18%)과 고객(+12%) 모두 견조하나, 이탈률이 1.4%p 오른 점이 유일한 위험 신호다. "
                "리텐션 점검을 다음 분기 우선 과제로 두라.")
