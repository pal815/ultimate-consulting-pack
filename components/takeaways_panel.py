"""Key takeaways panel — a numbered stack of 3-5 takeaway rows (custom shapes).

The close-out / "what to remember" slide: 3-5 takeaways stacked as a clean grid, each row a
numbered round chip + a bold lead phrase + a quiet supporting line. Following data-ink
discipline one row carries the message in ACCENT (a faint accent band, ACCENT chip, dark
lead) so the eye lands on the single most important point; the rest get muted navy chips and
grey text, separated by uniform whitespace (no hairlines). The stack is vertically centered
in its box. Self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_takeaways(slide, left, top, width, height, items, highlight=0,
                  gap=Inches(0.14)):
    """Draw a numbered key-takeaways panel inside the (left, top, width, height) box.

    items: list of 3-5 takeaways. Each item is either
        (lead, support)            — a bold lead phrase + a supporting line; or
        (lead, support, is_key)    — pass is_key=True to force the ACCENT highlight; or
        lead                       — a bare string (lead only, no supporting line).
    highlight: index of the row drawn in ACCENT (the one to remember) when no row sets
        is_key explicitly; the rest are muted navy/grey. Pass highlight=-1 for none.
    gap: vertical gap between rows.

    The highlighted row (the is_key row, else `items[highlight]`) is the single ACCENT
    accent; every other row recedes to navy chips and grey text (data-ink discipline).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # normalise items -> (lead, support, is_key)
    norm = []
    explicit_key = False
    for it in items:
        if isinstance(it, (tuple, list)):
            lead = it[0]
            support = it[1] if len(it) > 1 else ""
            is_key = bool(it[2]) if len(it) > 2 else False
        else:
            lead, support, is_key = it, "", False
        if is_key:
            explicit_key = True
        norm.append([lead, support, is_key])
    # if no row asked to be the key, promote items[highlight]
    if not explicit_key and 0 <= highlight < len(norm):
        norm[highlight][2] = True

    n = max(1, len(norm))
    # Use a comfortable fixed row height (capped) rather than stretching to fill the box,
    # then vertically center the whole stack so the content block sits in the middle of
    # the (top, height) area instead of being spread out with uneven internal whitespace.
    row_h = (height - gap * (n - 1)) // n
    row_h = int(min(row_h, Inches(0.92)))            # don't let rows balloon when n is small
    block_h = row_h * n + gap * (n - 1)
    top0 = top + max(0, (height - block_h) // 2)     # center the stack vertically
    chip = int(min(row_h * 0.66, Inches(0.5)))      # numbered round chip
    pad_x = int(Inches(0.16))                        # inner padding inside the row band
    text_x_off = chip + int(Inches(0.26))            # text column starts after the chip

    for i, (lead, support, is_key) in enumerate(norm):
        ry = top0 + i * (row_h + gap)
        accent = Palette.ACCENT if is_key else Palette.NAVY

        # faint full-row band + ACCENT left rail so the key row reads as the destination
        if is_key:
            add_rect(slide, left, ry, width, row_h, fill=Palette.GREY_100)
            add_rect(slide, left, ry, int(Pt(3.2)), row_h, fill=Palette.ACCENT)

        # numbered round chip, vertically centered in the row
        cy = ry + (row_h - chip) // 2
        cx = left + pad_x
        add_rect(slide, cx, cy, chip, chip, fill=accent, shape=MSO_SHAPE.OVAL)
        add_text(slide, cx, cy, chip, chip, str(i + 1), size=14, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # text column: bold lead phrase, with the supporting line stacked below it
        tx = cx + text_x_off
        tw = left + width - tx - pad_x
        box = slide.shapes.add_textbox(tx, ry, tw, row_h)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(2) if support else Pt(0)
        rl = p.add_run()
        rl.text = lead
        rl.font.size = Pt(13)
        rl.font.bold = True
        rl.font.name = FONT
        rl.font.color.rgb = Palette.INK if is_key else Palette.GREY_900
        if support:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            p2.space_before = Pt(0)
            p2.space_after = Pt(0)
            rs = p2.add_run()
            rs.text = support
            rs.font.size = Pt(11)
            rs.font.name = FONT
            rs.font.color.rgb = Palette.GREY_600

        # Rows are separated by uniform whitespace only — no hairlines. (Previously a rule
        # was drawn under quiet rows but suppressed next to the key band, which left a lone
        # divider between two non-key rows and read as a defect. Whitespace keeps the
        # spacing uniform and the grid restrained.)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "프리미엄 전환에 자원을 집중하면 수익성을 반전시킬 수 있다",
                     kicker="핵심 시사점", source="출처: 예시 데이터")
    # 4개 시사점 — 두 번째가 핵심(ACCENT 강조)
    add_takeaways(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.5),
                  [("저가 경쟁이 마진을 잠식하고 있다",
                    "일반 라인 판가가 18% 하락하며 영업이익률이 12%→7%로 떨어졌다."),
                   ("프리미엄 전환이 유일한 성장 경로다",
                    "프리미엄은 매출의 24%에 불과하지만 마진은 일반 라인의 2배다."),
                   ("R&D·마케팅 예산을 프리미엄에 우선 배분하라",
                    "향후 2년간 투자 비중을 현재 35%에서 60% 이상으로 끌어올린다."),
                   ("저가 라인은 수익성 기준으로 선별 운영한다",
                    "적자 SKU를 단계적으로 정리해 자원을 핵심 라인으로 재배치한다.")],
                  highlight=1)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "메시지는 ②다. 프리미엄 전환에 투자를 집중하고, 저가 라인은 "
                "선별 운영해 마진 회복의 속도를 높여라.")
