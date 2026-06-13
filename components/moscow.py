"""MoSCoW — requirement prioritization in four tiers (custom shapes).

The classic backlog-triage framework laid out as four colored panels: Must have /
Should have / Could have / Won't have (this time). Each panel is a header strip
(code chip M/S/C/W + Korean name + EN gloss) above a bulleted item list, arranged in
a clean 2x2 grid. "Must have" — the non-negotiable tier everything else depends on —
is highlighted in ACCENT; Should/Could/Won't step down through navy → grey so the
descending priority reads at presentation size. Self-contained autoshapes (no native
chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical MoSCoW tiers: (code, KO name, EN caption)
_TIERS = [
    ("M", "필수",     "Must have"),
    ("S", "권장",     "Should have"),
    ("C", "선택",     "Could have"),
    ("W", "제외",     "Won't have"),
]


def _panel(slide, left, top, width, height, code, name, caption, bullets,
           header_fill, accent, muted=False):
    """One MoSCoW tier: a colored header strip (big code chip + KO name + EN gloss)
    above a white body holding the bulleted item list. Bullet ticks echo `accent`."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the four tiers read as one clean grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: code chip (M/S/C/W) + KO name + EN gloss ──
    hdr_h = int(Inches(0.46))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    # big code chip on the left of the strip
    code_w = int(Inches(0.42))
    add_text(slide, left + int(Inches(0.12)), top, code_w, hdr_h, code,
             size=18, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # KO name (bold) + EN gloss caption, to the right of the chip
    name_x = left + code_w + int(Inches(0.14))
    name_w = left + width - name_x - int(Inches(0.12))
    name_tb = add_text(slide, name_x, top, name_w, hdr_h, f"{name} · {caption}",
                       size=12.5, bold=True, color=Palette.WHITE,
                       align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # never wrap: a long caption overflows on one line rather than growing the bar
    name_tb.text_frame.word_wrap = False

    # ── body: bulleted item list ──
    pad_x = int(Inches(0.16))
    body_t = top + hdr_h + int(Inches(0.08))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.08)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(6)
        # accent tick mark, then the item text
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(11)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = accent
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(11)
        rb.font.name = FONT
        # "Won't have" items are deprioritized — render them muted grey
        rb.font.color.rgb = Palette.GREY_600 if muted else Palette.GREY_900
    return body


def add_moscow(slide, left, top, width, height, must, should, could, wont,
               gap=Inches(0.16), codes=("M", "S", "C", "W"),
               names=("필수", "권장", "선택", "제외")):
    """Draw a MoSCoW priority grid inside the (left, top, width, height) box.

    must / should / could / wont: list[str] of requirement items per tier.
    Layout — a 2x2 grid: Must (top-left) / Should (top-right) / Could (bottom-left) /
    Won't have this time (bottom-right). Must have is the single ACCENT highlight; the
    rest step down navy → grey for descending priority, and Won't items are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    cell_w = (width - gap) // 2
    cell_h = (height - gap) // 2

    # ── four tiers: [TL=Must, TR=Should, BL=Could, BR=Won't] ──
    # Must have is the single ACCENT highlight; Should=navy, Could/Won't=grey.
    tiers = [
        # (col, row, code, name, caption, bullets, header_fill, bullet_accent, muted)
        (0, 0, codes[0], names[0], _TIERS[0][2], must,
         Palette.ACCENT, Palette.ACCENT, False),
        (1, 0, codes[1], names[1], _TIERS[1][2], should,
         Palette.NAVY, Palette.NAVY, False),
        (0, 1, codes[2], names[2], _TIERS[2][2], could,
         Palette.GREY_600, Palette.GREY_600, False),
        (1, 1, codes[3], names[3], _TIERS[3][2], wont,
         Palette.GREY_400, Palette.GREY_400, True),
    ]
    for col, row, code, name, caption, bullets, hfill, baccent, muted in tiers:
        qx = left + col * (cell_w + gap)
        qy = top + row * (cell_h + gap)
        _panel(slide, qx, qy, cell_w, cell_h, code, name, caption, bullets,
               header_fill=hfill, accent=baccent, muted=muted)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "MVP는 결제·보안 등 필수 기능에 집중하고 부가 기능은 차기로 미뤄야 한다",
                     kicker="우선순위 분석 (MoSCoW)", source="출처: 예시 데이터 (요구사항 4단계)")
    add_moscow(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.6),
               must=["통합 결제·정산 모듈", "이중 인증 보안 체계", "핵심 주문 흐름 안정화"],
               should=["실시간 배송 추적", "고객 문의 챗봇", "기본 리포트 대시보드"],
               could=["다국어 UI 지원", "위시리스트·찜 기능"],
               wont=["AI 개인화 추천", "소셜 공유·커뮤니티"])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "필수(Must) 3개 기능만으로 출시 범위를 확정하고, 권장·선택은 자원 여유 시 단계 투입하라. "
                "개인화·커뮤니티는 차기 버전으로 명확히 제외해 일정 리스크를 줄인다.")
