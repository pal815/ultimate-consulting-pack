"""허즈버그 2요인 이론 — two opposing factor sets on a 불만족↔만족 axis (custom shapes).

Herzberg separated the drivers of work attitude into two independent families that act on
*different* axes — they are not opposite ends of one scale. 위생 요인(Hygiene factors —
salary, policy, working conditions) live on the 불만족↔중립 half: when they are poor people
are dissatisfied, but fixing them only buys you back to neutral — they can never push past
zero into real satisfaction. 동기 요인(Motivators — achievement, recognition, growth, the
work itself) live on the 중립↔만족 half: absent they leave people merely neutral, but present
they are what actually drives satisfaction. The canonical picture is therefore a single
horizontal 불만족↔만족 axis split by a neutral midline, with the two factor sets as bars
diverging *outward* from that center: hygiene bars run left toward 불만족, motivator bars run
right toward 만족. Motivators carry the management message (that is where satisfaction is
made) so they are ACCENT teal; hygiene recedes to muted grey/navy (data-ink discipline).
Self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _factor_bar(slide, axis_x, y, bar_h, length, label, *,
                direction, fill, text_color, track_l, track_w):
    """One factor row: a horizontal bar diverging from the neutral axis at ``axis_x``.

    direction = -1 runs left toward 불만족 (hygiene), +1 runs right toward 만족 (motivator).
    The factor name sits *inside* the bar (white on the colored fill); a faint full-width
    track behind every row keeps the two halves reading as one shared scale.
    """
    y = int(y); bar_h = int(bar_h); length = int(length)

    if direction < 0:                                   # hygiene → grows leftward
        bx = axis_x - length
    else:                                               # motivator → grows rightward
        bx = axis_x
    add_rect(slide, bx, y, length, bar_h, fill=fill)

    # label inside the bar, pushed toward the axis end so it never runs off the outer edge
    pad_x = int(Inches(0.1))
    if direction < 0:
        add_text(slide, bx + pad_x, y, length - 2 * pad_x, bar_h, label,
                 size=11, bold=True, color=text_color,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    else:
        add_text(slide, bx + pad_x, y, length - 2 * pad_x, bar_h, label,
                 size=11, bold=True, color=text_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def add_herzberg(slide, left, top, width, height, hygiene, motivators,
                 hygiene_label="위생 요인", motivator_label="동기 요인",
                 hygiene_sub="없으면 불만 → 있어도 중립까지",
                 motivator_sub="있으면 만족 → 없어도 불만은 아님",
                 row_gap=Pt(9), gap=Inches(0.0)):
    """Draw the Herzberg two-factor framework inside the (left, top, width, height) box.

    hygiene: list[str] of 위생 요인 (salary, policy, conditions…) — drawn as muted bars that
        run LEFT from the neutral midline toward 불만족 (they only prevent dissatisfaction).
    motivators: list[str] of 동기 요인 (achievement, recognition, growth…) — drawn as ACCENT
        bars that run RIGHT from the neutral midline toward 만족 (they drive satisfaction).
    *_label / *_sub: the column captions and one-line behavioral descriptions.

    Layout — a single horizontal 불만족↔만족 axis with a neutral '0' midline down the center.
    Each side stacks its factors as equal-height bars diverging outward from that midline, so
    the two families read as acting on the same scale but in opposite zones. The hygiene half
    is muted; the motivator half lands the eye in ACCENT.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    row_gap = int(row_gap)
    nh, nm = len(hygiene) or 1, len(motivators) or 1
    n = max(nh, nm)

    # ── header band on top, axis-anchor band at the foot, bars in between ──
    hdr_h = int(Inches(0.78))                  # column header strip (title + sub)
    foot_h = int(Inches(0.30))                 # 불만족 / 만족 axis anchors
    hdr_gap = int(Inches(0.34))                # clear white band for the 중립(0) label
    body_t = top + hdr_h + hdr_gap
    body_b = top + height - foot_h
    body_h = body_b - body_t
    axis_x = left + width // 2                  # neutral midline = satisfaction 0
    half_w = (width // 2) - int(Inches(0.06))   # each side's max bar length
    bar_max = int(half_w * 0.9)                 # bars stop short of the outer edge

    # ── header strips: hygiene (muted navy) vs motivator (ACCENT teal) ──
    hh_w = axis_x - left - int(Inches(0.04))
    # hygiene header (left)
    add_rect(slide, left, top, hh_w, hdr_h, fill=Palette.NAVY)
    add_text(slide, left + int(Inches(0.14)), top + int(Inches(0.08)),
             hh_w - int(Inches(0.28)), int(Inches(0.36)), hygiene_label,
             size=14, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + int(Inches(0.14)), top + int(Inches(0.44)),
             hh_w - int(Inches(0.28)), int(Inches(0.30)), hygiene_sub,
             size=9.5, color=Palette.GREY_200,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # motivator header (right)
    mh_l = axis_x + int(Inches(0.04))
    mh_w = left + width - mh_l
    add_rect(slide, mh_l, top, mh_w, hdr_h, fill=Palette.ACCENT)
    add_text(slide, mh_l + int(Inches(0.14)), top + int(Inches(0.08)),
             mh_w - int(Inches(0.28)), int(Inches(0.36)), motivator_label,
             size=14, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, mh_l + int(Inches(0.14)), top + int(Inches(0.44)),
             mh_w - int(Inches(0.28)), int(Inches(0.30)), motivator_sub,
             size=9.5, color=Palette.GREY_100,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── shared row grid: one (y, height) per row so both sides align on a baseline ──
    row_h = (body_h - row_gap * (n - 1)) // n
    bar_h = int(row_h * 0.72)
    row_y = [body_t + i * (row_h + row_gap) for i in range(n)]

    # faint full-width tracks behind every row → reads as one continuous 불만족↔만족 scale
    track_l = axis_x - bar_max
    track_w = bar_max * 2
    for i in range(n):
        ty = int(row_y[i] + (row_h - bar_h) // 2)
        add_rect(slide, track_l, ty, track_w, bar_h, fill=Palette.GREY_100)

    # hygiene bars run LEFT (muted), staggered shorter→longer as they approach 불만족
    for i, lab in enumerate(hygiene):
        ty = int(row_y[i] + (row_h - bar_h) // 2)
        length = int(bar_max * (0.62 + 0.38 * (i / max(1, nh - 1)))) if nh > 1 else bar_max
        _factor_bar(slide, axis_x, ty, bar_h, length, lab,
                    direction=-1, fill=Palette.GREY_600, text_color=Palette.WHITE,
                    track_l=track_l, track_w=track_w)

    # motivator bars run RIGHT (ACCENT) — the message side, longer = stronger pull to 만족
    for i, lab in enumerate(motivators):
        ty = int(row_y[i] + (row_h - bar_h) // 2)
        length = int(bar_max * (0.62 + 0.38 * (i / max(1, nm - 1)))) if nm > 1 else bar_max
        _factor_bar(slide, axis_x, ty, bar_h, length, lab,
                    direction=1, fill=Palette.ACCENT, text_color=Palette.WHITE,
                    track_l=track_l, track_w=track_w)

    # ── the neutral '0' midline: a dark spine dividing 불만족 from 만족 ──
    add_rect(slide, int(axis_x - Pt(1.1)), body_t - int(Inches(0.04)),
             int(Pt(2.2)), body_h + int(Inches(0.08)), fill=Palette.INK)
    # sits in its own white band between the header bottom and the bars (no overlap)
    add_text(slide, int(axis_x - Inches(0.4)), top + hdr_h,
             int(Inches(0.8)), hdr_gap, "중립 (0)",
             size=9.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── axis anchors at the foot: ◀ 불만족 ……… 만족 ▶ ──
    add_text(slide, track_l, body_b + int(Inches(0.02)),
             int(track_w // 2), foot_h, "◀ 불만족",
             size=10.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, axis_x, body_b + int(Inches(0.02)),
             int(track_w // 2), foot_h, "만족 ▶",
             size=10.5, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "급여·정책 정비는 불만만 없앨 뿐, 만족은 성취·인정 같은 동기 요인에서 만들어진다",
                     kicker="허즈버그 2요인 이론",
                     source="출처: 예시 데이터 · Herzberg Two-Factor Theory")
    add_herzberg(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                 hygiene=["급여 · 복리후생", "회사 정책 · 관리 방식",
                          "근무 환경 · 작업 조건", "대인 관계 · 고용 안정"],
                 motivators=["성취감 · 목표 달성", "인정 · 칭찬",
                             "일 자체의 보람", "성장 · 승진 기회"])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "위생 요인은 아무리 개선해도 불만이 사라져 중립에 머물 뿐 만족으로 이어지지 않는다. "
                "구성원의 만족과 몰입을 끌어올리려면 성취·인정·성장 기회 같은 동기 요인에 "
                "투자해야 한다.")
