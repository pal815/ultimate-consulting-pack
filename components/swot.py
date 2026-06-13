"""SWOT — strengths / weaknesses / opportunities / threats (custom shapes).

A 2x2 framework: the rows split internal (top) vs external (bottom), the columns
split positive/helpful (left) vs negative/harmful (right). Four colored panels —
Strengths, Weaknesses, Opportunities, Threats — each a header strip plus a bulleted
list. Strengths (the internal-positive "where we win" quadrant) is highlighted in
ACCENT; the other three are muted navy/grey so the eye lands on the edge first. The
whole framework is self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _panel(slide, left, top, width, height, code, name, bullets,
           header_fill, header_text, accent):
    """One SWOT quadrant: an accent rail + colored header strip (big code letter and
    Korean name) above a white body holding the bulleted list."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the four quadrants read as one clean grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: code letter (S/W/O/T) + name ──
    hdr_h = int(Inches(0.46))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    # big code letter on the left of the strip
    code_w = int(Inches(0.46))
    add_text(slide, left + int(Inches(0.1)), top, code_w, hdr_h, code,
             size=18, bold=True, color=header_text,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + code_w + int(Inches(0.12)), top,
             width - code_w - int(Inches(0.22)), hdr_h, name,
             size=12.5, bold=True, color=header_text,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: bulleted list ──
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
        p.space_after = Pt(5)
        # accent tick mark, then the bullet text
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
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_swot(slide, left, top, width, height, strengths, weaknesses,
             opportunities, threats, gap=Inches(0.16),
             codes=("S", "W", "O", "T"),
             names=("강점", "약점", "기회", "위협")):
    """Draw a SWOT 2x2 inside the (left, top, width, height) box.

    strengths / weaknesses / opportunities / threats: list[str] of bullet points.
    Layout — rows: internal (top) vs external (bottom); columns: positive (left) vs
    negative (right). Strengths is highlighted in ACCENT; the rest are muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # ── gutters: top band for positive/negative, left band for internal/external ──
    axt_h = int(Inches(0.3))           # top axis band height
    axl_w = int(Inches(0.3))           # left axis band width
    grid_l = left + axl_w
    grid_t = top + axt_h
    grid_w = width - axl_w
    grid_h = height - axt_h

    cell_w = (grid_w - gap) // 2
    cell_h = (grid_h - gap) // 2

    # ── column headers: 긍정적(도움) / 부정적(위협) ──
    add_text(slide, grid_l, top, cell_w, axt_h, "긍정적 · 도움",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, grid_l + cell_w + gap, top, cell_w, axt_h, "부정적 · 위협",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── row labels (rotated): 내부 / 외부 ──
    rl_w = cell_h            # pre-rotation width = post-rotation height span
    rl_h = axl_w
    for ri, label in enumerate(("내부 요인", "외부 요인")):
        cy = grid_t + ri * (cell_h + gap) + cell_h // 2
        rb = add_text(slide, left + axl_w // 2 - rl_w // 2, cy - rl_h // 2,
                      rl_w, rl_h, label, size=11, bold=True,
                      color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        rb.rotation = 270

    # ── four quadrants: [TL=S, TR=W, BL=O, BR=T] ──
    # Strengths is the single ACCENT highlight; the rest are muted navy/grey.
    quads = [
        # (col, row, code, name, bullets, header_fill, header_text, bullet_accent)
        (0, 0, codes[0], names[0], strengths,
         Palette.ACCENT, Palette.WHITE, Palette.ACCENT),
        (1, 0, codes[1], names[1], weaknesses,
         Palette.NAVY, Palette.WHITE, Palette.NAVY),
        (0, 1, codes[2], names[2], opportunities,
         Palette.GREY_600, Palette.WHITE, Palette.GREY_600),
        (1, 1, codes[3], names[3], threats,
         Palette.GREY_900, Palette.WHITE, Palette.GREY_900),
    ]
    for col, row, code, name, bullets, hfill, htext, baccent in quads:
        qx = grid_l + col * (cell_w + gap)
        qy = grid_t + row * (cell_h + gap)
        _panel(slide, qx, qy, cell_w, cell_h, code, name, bullets,
               header_fill=hfill, header_text=htext, accent=baccent)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "강한 브랜드·충성 고객이라는 내부 강점을 신규 시장 기회로 연결해야 한다",
                     kicker="SWOT 분석", source="출처: 예시 데이터")
    add_swot(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.6),
             strengths=["국내 1위 브랜드 인지도", "충성 고객 기반 (재구매율 68%)",
                        "자체 물류망으로 빠른 배송"],
             weaknesses=["높은 고정비 구조", "해외 매출 비중 12%로 낮음",
                         "신제품 출시 주기 지연"],
             opportunities=["프리미엄 시장 두 자릿수 성장", "구독형 모델 수요 확대",
                            "동남아 진출 여력 확보"],
             threats=["저가 경쟁사 공격적 진입", "원자재 가격 변동성 확대",
                      "규제 강화로 인증 비용 상승"])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "강점(브랜드·충성 고객)을 프리미엄·구독 기회에 결합하는 SO 전략이 최우선이다. "
                "동시에 높은 고정비라는 약점이 저가 경쟁 위협을 키우지 않도록 관리하라.")
