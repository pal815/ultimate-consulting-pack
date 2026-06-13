"""Pros / Cons — two-sided decision panel (custom shapes).

A balanced trade-off view: two side-by-side panels split the call into PROS (left,
a POS-green header with a "+" code chip) and CONS (right, a NEG-red header with a
"−" code chip), each above a clean bulleted list. The bullet ticks echo the panel
color (green "+" for pros, red "−" for cons) so the eye reads the two sides at a
glance. Self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _panel(slide, left, top, width, height, code, name, bullets,
           header_fill, tick):
    """One side of the panel: a colored header strip (big +/− code chip and Korean
    name) above a white body holding the bulleted list. Bullet ticks echo `tick`."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the two sides read as one clean grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: +/− code chip + name ──
    hdr_h = int(Inches(0.5))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    # big +/− code on the left of the strip
    code_w = int(Inches(0.5))
    add_text(slide, left + int(Inches(0.1)), top, code_w, hdr_h, code,
             size=20, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + code_w + int(Inches(0.1)), top,
             width - code_w - int(Inches(0.2)), hdr_h, name,
             size=13, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: bulleted list ──
    pad_x = int(Inches(0.16))
    body_t = top + hdr_h + int(Inches(0.12))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.1)))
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
        p.space_after = Pt(7)
        # colored tick mark (green + / red −), then the bullet text
        rt = p.add_run()
        rt.text = tick + "  "
        rt.font.size = Pt(12)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = header_fill
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(11.5)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_pros_cons(slide, left, top, width, height, pros, cons,
                  gap=Inches(0.22), names=("장점", "단점"),
                  codes=("+", "−")):
    """Draw a two-sided Pros / Cons panel inside the (left, top, width, height) box.

    pros: list[str] of upside bullet points (left panel, POS-green header).
    cons: list[str] of downside bullet points (right panel, NEG-red header).
    gap: horizontal gap between the two panels.
    names: (pros_label, cons_label) header titles.
    codes: (pros_code, cons_code) the big header chips; defaults to "+" / "−".
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    col_w = (width - gap) // 2

    # ── left = PROS (POS green), right = CONS (NEG red) ──
    _panel(slide, left, top, col_w, height,
           codes[0], names[0], pros,
           header_fill=Palette.POS, tick=codes[0])
    _panel(slide, left + col_w + gap, top, col_w, height,
           codes[1], names[1], cons,
           header_fill=Palette.NEG, tick=codes[1])

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "직접 진출은 마진과 통제력을 키우지만 초기 비용과 실행 위험이 크다",
                     kicker="장단점(Pros/Cons)", source="출처: 예시 데이터")
    add_pros_cons(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.4),
                  pros=["유통 마진 직접 확보로 수익성 +12%p 개선",
                        "고객 데이터·브랜드 경험의 완전한 통제",
                        "현지 시장 변화에 빠른 대응 가능",
                        "장기적으로 파트너 의존도 제거"],
                  cons=["초기 투자 약 80억 원, 회수까지 3년 이상",
                        "현지 영업·물류 역량 확보에 시간 소요",
                        "규제·인허가 리스크를 직접 부담",
                        "초기 2년간 적자 운영 가능성"])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "수익성·통제력의 상방이 크지만 자본·실행 위험이 관건이다. "
                "초기 3년 자금 계획과 현지 역량 확보안이 전제되면 직접 진출이 우위다.")
