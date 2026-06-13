"""Executive summary — SCQA governing thought over supporting takeaway rows (custom shapes).

The Pyramid-Principle opener: a single GOVERNING-THOUGHT banner runs full width across the
top (the one sentence the audience must remember), with an ACCENT rail and a quiet eyebrow.
Below it sit the supporting takeaways as a clean stack of rows — each a square code chip
(S/C/Q/A: Situation / Complication / Question / Answer) plus a bold label and the takeaway
line. Following data-ink discipline the ANSWER row (the "so-what" / recommendation) is the one
highlight in ACCENT; Situation/Complication/Question are muted navy/greys so the eye lands on
the recommendation. Self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)

# Default SCQA rows: code letter + Korean label. Answer is the highlight (is_key=True);
# the rest are muted navy/grey so the eye lands on the recommendation.
#   chip_fill / chip_text style the square code chip; key rows get a faint accent band.
_SCQA = [
    ("S", "상황",   Palette.NAVY,     Palette.WHITE, False),
    ("C", "복잡성", Palette.GREY_600, Palette.WHITE, False),
    ("Q", "질문",   Palette.GREY_400, Palette.WHITE, False),
    ("A", "답",     Palette.ACCENT,   Palette.WHITE, True),
]


def add_exec_summary(slide, left, top, width, height, governing, rows=None,
                     banner_label="핵심 메시지", banner_h=Inches(1.15),
                     gap=Inches(0.14)):
    """Draw an SCQA executive summary inside the (left, top, width, height) box.

    governing: str — the governing thought (the one sentence to remember), shown in the
        top banner.
    rows: list of supporting takeaways. Each item is either
        (code, label, text)            — code in {"S","C","Q","A",...}, styled from the
                                          default SCQA map (Answer = ACCENT highlight); or
        (code, label, text, is_key)    — pass is_key=True to force the ACCENT highlight.
        Defaults to a 4-row S/C/Q/A skeleton with placeholder text.
    banner_label: the eyebrow tag inside the banner (e.g. "핵심 메시지").
    banner_h: height reserved for the governing-thought banner.
    gap: vertical gap between supporting rows.

    The ANSWER row (or any is_key row) is the single ACCENT highlight; the rest are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    banner_h = int(banner_h)

    # default skeleton: S/C/Q/A with placeholder takeaway lines
    if rows is None:
        rows = [(c, lbl, "") for c, lbl, _f, _t, _k in _SCQA]

    # normalise rows -> (code, label, text, chip_fill, chip_text, is_key)
    style = {c: (f, t, k) for c, _lbl, f, t, k in _SCQA}
    norm = []
    for r in rows:
        code, label, text = r[0], r[1], r[2]
        is_key = r[3] if len(r) > 3 else style.get(code, (None, None, False))[2]
        cfill, ctext, _ = style.get(code, (Palette.NAVY, Palette.WHITE, False))
        if is_key:
            cfill, ctext = Palette.ACCENT, Palette.WHITE
        norm.append((code, label, text, cfill, ctext, is_key))

    # ── governing-thought banner: navy panel, ACCENT left rail, eyebrow + sentence ──
    rail_w = int(Pt(5))
    add_rect(slide, left, top, width, banner_h, fill=Palette.NAVY)
    add_rect(slide, left, top, rail_w, banner_h, fill=Palette.ACCENT)
    pad_x = int(Inches(0.26))
    bx = left + rail_w + pad_x
    bw = width - rail_w - 2 * pad_x
    # eyebrow tag — a LIGHT tint reads on the navy band for any firm theme (the ACCENT
    # can be a dark structural colour that vanishes on the dark band).
    ey_h = int(Inches(0.26))
    add_text(slide, bx, top + int(Inches(0.14)), bw, ey_h,
             banner_label.upper(), size=10.5, bold=True, color=RGBColor(0xC8, 0xD0, 0xDC),
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    # governing thought — the one sentence to remember
    add_text(slide, bx, top + int(Inches(0.14)) + ey_h,
             bw, banner_h - int(Inches(0.14)) - ey_h - int(Inches(0.1)),
             governing, size=15.5, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── supporting rows: code chip + label + takeaway, stacked on a clean grid ──
    rows_top = top + banner_h + int(Inches(0.2))
    n = max(1, len(norm))
    avail = height - banner_h - int(Inches(0.2))
    row_h = (avail - gap * (n - 1)) // n
    chip = int(min(row_h * 0.82, Inches(0.62)))
    label_w = int(Inches(1.35))

    for i, (code, label, text, cfill, ctext, is_key) in enumerate(norm):
        ry = rows_top + i * (row_h + gap)
        # faint full-row band so the key (Answer) row reads as the destination
        if is_key:
            add_rect(slide, left, ry, width, row_h, fill=Palette.GREY_100)
        # square code chip (S/C/Q/A), vertically centered in the row
        cy = ry + (row_h - chip) // 2
        add_rect(slide, left + int(Inches(0.06)), cy, chip, chip, fill=cfill)
        add_text(slide, left + int(Inches(0.06)), cy, chip, chip, code,
                 size=17, bold=True, color=ctext,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # label column (e.g. 상황 / 복잡성 / 질문 / 답) — kept tight to the chip so the
        # chip + label read as one unit rather than a 3-column split
        tx = left + int(Inches(0.06)) + chip + int(Inches(0.15))
        lbl_color = Palette.ACCENT if is_key else Palette.GREY_600
        add_text(slide, tx, ry, label_w, row_h, label,
                 size=12.5, bold=True, color=lbl_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        # takeaway text
        ttx = tx + label_w
        add_text(slide, ttx, ry, left + width - ttx - int(Inches(0.06)), row_h,
                 text, size=12, bold=is_key,
                 color=Palette.INK if is_key else Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        # thin separator under non-last rows (quiet grid)
        if i < n - 1 and not is_key:
            add_rect(slide, tx, ry + row_h + gap // 2 - int(Pt(0.4)),
                     left + width - tx - int(Inches(0.1)), Pt(0.8),
                     fill=Palette.GREY_200)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "프리미엄 라인 전환에 투자를 집중해 수익성 하락을 반전시켜야 한다",
                     kicker="요약", source="출처: 예시 데이터 · SCQA")
    add_exec_summary(
        slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.5),
        governing="저가 시장 경쟁이 마진을 잠식하고 있어, 프리미엄 전환만이 "
                  "수익성을 회복할 유일한 성장 경로다.",
        rows=[
            ("S", "상황",
             "지난 3년간 매출은 연 6% 성장했으나 영업이익률은 12%→7%로 하락했다."),
            ("C", "복잡성",
             "저가 경쟁사 진입으로 일반 라인 판가가 18% 하락해 마진을 잠식 중이다."),
            ("Q", "질문",
             "어디에 자원을 집중해야 수익성을 다시 끌어올릴 수 있는가?"),
            ("A", "답",
             "프리미엄 라인(현재 매출의 24%, 마진 2배)에 투자를 집중해야 한다."),
        ])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "결론(A)이 메시지다. 프리미엄 전환에 마케팅·R&D 예산을 우선 배분하고, "
                "저가 라인은 수익성 기준으로 선별 운영하라.")
