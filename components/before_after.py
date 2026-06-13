"""Before/After — two parallel columns (As-Is vs To-Be) with matched rows + a center arrow.

A side-by-side transformation story: a muted grey "As-Is" column on the left lists today's
pain points; an ACCENT "To-Be" column on the right lists the matched future state. The rows
line up one-for-one so each As-Is item reads straight across to its To-Be counterpart, and a
single right-pointing arrow in the center gutter carries the "we move from here to there"
message. The grey column recedes and the ACCENT column lands the eye on the destination
(data-ink discipline). All autoshapes — no native chart — so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _header(slide, left, top, width, height, label, fill, text_color):
    """A column header strip: bold title centered on a solid fill."""
    sp = add_rect(slide, left, top, width, height, fill=fill)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(2)); tf.margin_right = int(Pt(2))
    tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.size = Pt(13); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = text_color
    return sp


def add_before_after(slide, left, top, width, height, rows,
                     before_label="As-Is", after_label="To-Be",
                     gap=Inches(0.16), row_gap=Pt(6)):
    """Draw a Before/After comparison inside the (left, top, width, height) box.

    rows: list of (before, after) tuples — one matched pair per row. ``before`` lands in the
          grey As-Is column, ``after`` in the ACCENT To-Be column, on the same baseline.
    before_label / after_label: the two column header captions.

    Layout — a grey As-Is column on the left, an ACCENT To-Be column on the right, with a
    center gutter holding a single right-pointing arrow that spans the body. The grey column
    is muted; the ACCENT column carries the message.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap); row_gap = int(row_gap)
    n = len(rows) or 1

    # ── carve the box: two columns flanking a narrow center arrow gutter ──
    arrow_w = int(min(width * 0.10, Inches(0.95)))
    col_w = (width - arrow_w - 2 * gap) // 2
    l_x = left
    r_x = left + col_w + gap + arrow_w + gap

    # ── ONE shared row grid for both columns ─────────────────────────────
    # Both the As-Is and To-Be cells read off the SAME header height and the SAME
    # per-row (y, height) below, so every before/after pair lands on one baseline
    # with equal box heights — no integer-division drift between the two columns.
    hdr_h = int(Inches(0.5))
    body_t = top + hdr_h + gap
    body_h = height - hdr_h - gap
    row_h = (body_h - row_gap * (n - 1)) // n
    cell_y = [body_t + i * (row_h + row_gap) for i in range(n)]   # shared Y per row

    # ── header strips: muted grey (As-Is) vs ACCENT (To-Be), identical box ──
    _header(slide, l_x, top, col_w, hdr_h, before_label,
            fill=Palette.GREY_600, text_color=Palette.WHITE)
    _header(slide, r_x, top, col_w, hdr_h, after_label,
            fill=Palette.ACCENT, text_color=Palette.WHITE)

    # ── matched bullet rows: equal-height cells stacked down each column ──
    pad_x = int(Inches(0.16))
    for i, pair in enumerate(rows):
        before, after = pair if isinstance(pair, (tuple, list)) else (pair, "")
        y = cell_y[i]                     # same Y for the As-Is and To-Be cell of this pair

        # As-Is cell — quiet grey field, GREY_900 text (dark, legible — not light-on-light);
        # a GREY_400 keyline so the four rows read as discrete, pairable rows, not one ribbon.
        add_rect(slide, l_x, y, col_w, row_h, fill=Palette.GREY_100,
                 line=Palette.GREY_400, line_w=Pt(0.75))
        add_text(slide, l_x + pad_x, y, col_w - 2 * pad_x, row_h, before,
                 size=11.5, color=Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # To-Be cell — white field with an ACCENT keyline + ACCENT rail, dark text (lands the eye)
        add_rect(slide, r_x, y, col_w, row_h, fill=Palette.WHITE,
                 line=Palette.ACCENT, line_w=Pt(1.1))
        add_rect(slide, r_x, y, int(Pt(3.2)), row_h, fill=Palette.ACCENT)
        add_text(slide, r_x + pad_x, y, col_w - 2 * pad_x, row_h, after,
                 size=11.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── center arrow: one ACCENT right-arrow spanning the row band ──
    ax = l_x + col_w + gap
    ah = int(min(body_h * 0.5, Inches(1.1)))
    ay = body_t + (body_h - ah) // 2
    arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, ax, ay, arrow_w, ah)
    arrow.shadow.inherit = False
    arrow.fill.solid(); arrow.fill.fore_color.rgb = Palette.ACCENT
    arrow.line.fill.background()

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "수작업 중심 운영을 자동화·표준화 체계로 전환해 처리 속도를 끌어올린다",
                     kicker="운영 전환 방향", source="출처: 예시 데이터")
    add_before_after(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.5),
                     [("주문 처리를 수작업 엑셀로 관리", "주문 처리를 시스템 자동화"),
                      ("부서별로 분산된 데이터", "단일 통합 데이터 플랫폼"),
                      ("월 1회 사후 실적 점검", "실시간 대시보드 모니터링"),
                      ("개인 역량에 의존한 응대", "표준 매뉴얼 기반 응대")],
                     before_label="As-Is  (현행)", after_label="To-Be  (목표)")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "네 영역 모두 수작업·분산 구조가 병목이다. 자동화·표준화로 전환하면 "
                "처리 시간을 절반 이하로 단축할 수 있다.")
