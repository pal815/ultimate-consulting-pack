"""Agenda / table of contents — numbered section list with the live section highlighted (custom shapes).

The deck's running order, used as a chapter opener or recurring wayfinder: each section is a
clean row carrying a square ordinal chip, the section title, and an optional one-line gloss.
Following data-ink discipline exactly ONE row — the current section — is the highlight: it gets
an ACCENT chip, a faint ACCENT band, and a leading ACCENT marker so the audience instantly sees
where they are; every other row is muted navy/grey and recedes. Self-contained autoshapes
(no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_agenda(slide, left, top, width, height, sections, current=0,
               gap=Inches(0.16)):
    """Draw an agenda / table-of-contents inside the (left, top, width, height) box.

    sections: list of rows. Each item is either
        "제목"            — just the section title; or
        ("제목", "부제")  — section title plus a one-line gloss/subtitle.
    current: 0-based index of the live section; that row is the single ACCENT highlight
        (accent chip + faint band + leading marker), the rest are muted. Out-of-range
        values simply highlight nothing.
    gap: vertical gap between rows.

    Layout — a clean vertical stack of equal rows. Each row = a square ordinal chip
    (01, 02, …) + title (+ optional gloss). The current row reads as the destination via
    the one ACCENT highlight; all other rows are quiet navy/grey for data-ink discipline.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # normalise rows -> (title, subtitle)
    norm = []
    for s in sections:
        if isinstance(s, (tuple, list)):
            title = str(s[0])
            sub = str(s[1]) if len(s) > 1 and s[1] is not None else ""
        else:
            title = str(s)
            sub = ""
        norm.append((title, sub))

    n = max(1, len(norm))
    row_h = (height - gap * (n - 1)) // n
    chip = int(min(row_h * 0.78, Inches(0.66)))
    marker_w = int(Pt(3.4))                       # leading accent bar on the live row
    chip_x = left + marker_w + int(Inches(0.14))
    tx = chip_x + chip + int(Inches(0.26))        # text column start
    text_w = left + width - tx - int(Inches(0.1))

    for i, (title, sub) in enumerate(norm):
        ry = top + i * (row_h + gap)
        is_live = (i == current)

        chip_fill = Palette.ACCENT if is_live else Palette.NAVY
        chip_text = Palette.WHITE
        title_color = Palette.INK if is_live else Palette.GREY_900
        sub_color = Palette.GREY_600 if is_live else Palette.GREY_400

        # faint full-row band + leading ACCENT marker so the live row is the destination
        if is_live:
            add_rect(slide, left, ry, width, row_h, fill=Palette.GREY_100)
            add_rect(slide, left, ry, marker_w, row_h, fill=Palette.ACCENT)

        # square ordinal chip (01, 02, …), vertically centered in the row
        cy = ry + (row_h - chip) // 2
        add_rect(slide, chip_x, cy, chip, chip, fill=chip_fill)
        add_text(slide, chip_x, cy, chip, chip, f"{i + 1:02d}",
                 size=16, bold=True, color=chip_text,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # title (+ optional gloss) — stacked when a subtitle is present
        if sub:
            th = int(row_h * 0.56)
            add_text(slide, tx, ry, text_w, th, title,
                     size=14.5, bold=True, color=title_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
            add_text(slide, tx, ry + th, text_w, row_h - th, sub,
                     size=11, bold=False, color=sub_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        else:
            add_text(slide, tx, ry, text_w, row_h, title,
                     size=14.5, bold=is_live, color=title_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # thin separator under non-last, non-live rows (quiet grid)
        if i < n - 1 and not is_live:
            add_rect(slide, tx, ry + row_h + gap // 2 - int(Pt(0.4)),
                     left + width - tx - int(Inches(0.1)), Pt(0.8),
                     fill=Palette.GREY_200)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "본 보고서는 진단에서 실행 로드맵까지 다섯 단계로 논의를 전개한다",
                     kicker="목차", source="출처: 예시 데이터")
    add_agenda(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.5),
               sections=[
                   ("시장 진단", "성장 둔화의 구조적 원인 분석"),
                   ("경쟁 구도", "주요 플레이어 포지셔닝과 격차"),
                   ("성장 기회", "프리미엄·인접 시장 우선순위 도출"),
                   ("실행 전략", "진입 방식과 자원 배분 설계"),
                   ("로드맵·재무", "단계별 일정과 투자 회수 계획"),
               ],
               current=1)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "지금은 2단계 '경쟁 구도'를 다룬다. 여기서 도출한 격차가 "
                "이후 성장 기회와 실행 전략의 출발점이 된다.")
