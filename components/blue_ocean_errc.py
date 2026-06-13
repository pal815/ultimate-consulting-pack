"""Blue Ocean ERRC 그리드 — eliminate / reduce / raise / create action grid (custom shapes).

The Blue Ocean Strategy "Four Actions" framework as a clean 2×2 grid of titled cells.
The left column is the cost-down move — Eliminate (제거) and Reduce (감소) — tinted grey;
the right column is the value-up move — Raise (증가) and Create (창조) — tinted ACCENT teal.
Each cell carries a verb header (Korean + English caption) above a bulleted list of the
competition factors to act on. A "비용 ↓ / 가치 ↑" axis caption sits over each column so the
ERRC logic — pull cost down on the left, push buyer value up on the right — reads at a glance.
The whole framework is self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _cell(slide, left, top, width, height, ko, en, bullets,
          header_fill, body_fill, accent):
    """One ERRC cell: a colored header strip (verb name KO + EN caption) above a tinted
    body holding the bulleted list. Bullet ticks echo `accent` (the cell's column color)."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-cell frame so the four cells read as one clean grid
    add_rect(slide, left, top, width, height, fill=body_fill,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: verb name (KO) + EN caption ──
    hdr_h = int(Inches(0.5))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    pad_x = int(Inches(0.16))
    add_text(slide, left + pad_x, top, width - 2 * pad_x, hdr_h,
             f"{ko}  ·  {en}", size=13, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: bulleted list of competition factors ──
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
        p.space_after = Pt(6)
        # accent tick mark (echoing the column color), then the factor text
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(11.5)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = accent
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(11)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_errc_grid(slide, left, top, width, height,
                  eliminate, reduce, raise_, create,
                  gap=Inches(0.2),
                  names=("제거", "감소", "증가", "창조"),
                  captions=("Eliminate", "Reduce", "Raise", "Create")):
    """Draw a Blue Ocean ERRC (Four Actions) 2×2 grid inside the (left, top, width, height) box.

    eliminate / reduce / raise_ / create: list[str] of competition factors per cell.
    Layout — columns: cost-down (left, grey) vs value-up (right, ACCENT teal);
    rows: the two verbs per side. The left column is muted grey (Eliminate / Reduce) and
    the right column is the single ACCENT highlight (Raise / Create) so the value-up side
    draws the eye. `names` / `captions` are the per-cell KO / EN labels in ERRC order.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # ── top axis band: 비용 ↓ over the left column, 가치 ↑ over the right column ──
    ax_h = int(Inches(0.32))
    grid_t = top + ax_h
    grid_h = height - ax_h

    cell_w = (width - gap) // 2
    cell_h = (grid_h - gap) // 2

    add_text(slide, left, top, cell_w, ax_h, "비용 절감  (Cost ↓)",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + cell_w + gap, top, cell_w, ax_h, "구매자 가치  (Value ↑)",
             size=11, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── four cells: left column = cost-down (grey), right column = value-up (ACCENT) ──
    # (col, row, ko, en, bullets, header_fill, body_fill, bullet_accent)
    cells = [
        (0, 0, names[0], captions[0], eliminate,
         Palette.GREY_600, Palette.GREY_100, Palette.GREY_600),
        (0, 1, names[1], captions[1], reduce,
         Palette.GREY_900, Palette.GREY_100, Palette.GREY_900),
        (1, 0, names[2], captions[2], raise_,
         Palette.ACCENT, Palette.GREY_100, Palette.ACCENT),
        (1, 1, names[3], captions[3], create,
         Palette.NAVY, Palette.GREY_100, Palette.ACCENT),
    ]
    for col, row, ko, en, bullets, hfill, bfill, baccent in cells:
        cx = left + col * (cell_w + gap)
        cy = grid_t + row * (cell_h + gap)
        _cell(slide, cx, cy, cell_w, cell_h, ko, en, bullets,
              header_fill=hfill, body_fill=bfill, accent=baccent)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "과잉 사양·중개 수수료를 덜어내고 셀프 설계·구독 서비스를 새로 더해 차별화한다",
                     kicker="블루오션 ERRC 그리드", source="출처: 예시 데이터 (4개 액션)")
    add_errc_grid(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                  eliminate=["과잉 하드웨어 사양", "대면 영업 조직"],
                  reduce=["광고·판촉 비용", "제품 라인업 복잡도"],
                  raise_=["앱 사용 편의성", "AS 응답 속도"],
                  create=["셀프 구성 설계 툴", "월 구독형 케어 서비스"])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.5),
                "비용은 과잉 사양·대면 영업에서 덜어내고, 가치는 셀프 설계 툴·구독 케어로 새로 만든다. "
                "비용↓·가치↑를 동시에 달성하는 가치 혁신이 블루오션의 핵심이다.")
