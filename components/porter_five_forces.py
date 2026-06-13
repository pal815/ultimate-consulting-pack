"""Porter's Five Forces — industry structure at a glance (custom shapes).

A center box (competitive rivalry) ringed by four force boxes — new entrants (top),
buyers (right), substitutes (bottom), suppliers (left) — each with an arrow pointing
inward to the center. The center is highlighted in ACCENT; the four surrounding forces
are muted navy/grey so the framework reads as one structure, not six competing colors.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title,
                    add_callout, MARGIN)


def _force_box(slide, left, top, width, height, title, body, fill, title_color,
               body_color):
    """One force: a titled box with a one-line summary underneath the heading."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    sp = add_rect(slide, left, top, width, height, fill=fill)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.1)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.name = "Arial"
    r.font.color.rgb = title_color
    if body:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = body
        r2.font.size = Pt(9.5)
        r2.font.name = "Arial"
        r2.font.color.rgb = body_color
    return sp


def add_porter(slide, left, top, width, height, forces=None, center=None,
               colors=None):
    """Draw Porter's Five Forces inside the (left, top, width, height) box.

    forces: dict with keys "entrants", "buyers", "substitutes", "suppliers";
            each value is (title, one_line_summary).
    center: (title, one_line_summary) for the central rivalry box. ACCENT-highlighted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    forces = forces or {}
    center = center or ("산업 내 경쟁", "기존 경쟁사 간 경쟁 강도")

    # Geometry: a 3x3 conceptual grid. Center box in the middle, four forces N/E/S/W,
    # the corners left empty so arrows have clean runways into the center. The
    # surrounding boxes and the hub are sized to leave a real horizontal runway
    # (not just the vertical one) so all four inward arrows read at equal weight.
    col_w = int(width * 0.27)         # surrounding force-box width
    row_h = int(height * 0.26)        # surrounding force-box height
    cx = left + width // 2
    cy = top + height // 2

    # center (rivalry) box — a touch taller/wider to read as the hub
    cw = int(width * 0.30)
    ch = int(height * 0.30)
    cl = int(cx - cw // 2)
    ct = int(cy - ch // 2)

    # surrounding force boxes
    top_l = int(cx - col_w // 2)
    top_t = top
    bot_l = top_l
    bot_t = int(top + height - row_h)
    left_l = left
    left_t = int(cy - row_h // 2)
    right_l = int(left + width - col_w)
    right_t = left_t

    gap = int(Inches(0.12))           # breathing room between arrow and boxes

    # ── arrows: each points inward toward the center hub (drawn first, behind) ──
    # One shaft thickness for all four so the chevrons read at identical weight,
    # whether vertical (top/bottom) or horizontal (left/right).
    arr_fill = Palette.GREY_200
    arr_thick = int(Inches(0.42))     # shaft cross-axis, shared by all four arrows
    # top → center (points down)
    ay = top_t + row_h + gap
    add_rect(slide, int(cx - arr_thick // 2), ay, arr_thick, ct - ay - gap,
             fill=arr_fill, shape=MSO_SHAPE.DOWN_ARROW)
    # bottom → center (points up)
    ay2 = ct + ch + gap
    add_rect(slide, int(cx - arr_thick // 2), ay2, arr_thick, bot_t - ay2 - gap,
             fill=arr_fill, shape=MSO_SHAPE.UP_ARROW)
    # left → center (points right)
    ax = left_l + col_w + gap
    add_rect(slide, ax, int(cy - arr_thick // 2), cl - ax - gap, arr_thick,
             fill=arr_fill, shape=MSO_SHAPE.RIGHT_ARROW)
    # right → center (points left)
    ax2 = cl + cw + gap
    add_rect(slide, ax2, int(cy - arr_thick // 2), right_l - ax2 - gap, arr_thick,
             fill=arr_fill, shape=MSO_SHAPE.LEFT_ARROW)

    # ── four force boxes (muted) ──
    f_fill = Palette.NAVY
    order = [("entrants", top_l, top_t),
             ("buyers", right_l, right_t),
             ("substitutes", bot_l, bot_t),
             ("suppliers", left_l, left_t)]
    defaults = {
        "entrants": ("신규 진입자", "진입 위협"),
        "buyers": ("구매자", "구매자 교섭력"),
        "substitutes": ("대체재", "대체 위협"),
        "suppliers": ("공급자", "공급자 교섭력"),
    }
    for key, fl, ft in order:
        title, body = forces.get(key, defaults[key])
        _force_box(slide, fl, ft, col_w, row_h, title, body,
                   fill=f_fill, title_color=Palette.WHITE,
                   body_color=Palette.GREY_200)

    # ── center rivalry box (highlight) ──
    c_title, c_body = center
    _force_box(slide, cl, ct, cw, ch, c_title, c_body,
               fill=Palette.ACCENT, title_color=Palette.WHITE,
               body_color=Palette.GREY_100)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "공급자 교섭력과 신규 진입 위협이 업계 수익성을 가장 강하게 누른다",
                     kicker="산업 구조 분석", source="출처: 예시 데이터 · Porter's Five Forces")
    add_porter(slide, MARGIN, Inches(1.95), Inches(8.1), Inches(4.55),
               forces={
                   "entrants": ("신규 진입 위협", "저자본 진입·규제 완화로 위협 高"),
                   "buyers": ("구매자 교섭력", "대형 고객 집중, 가격 압박 中"),
                   "substitutes": ("대체재 위협", "구독형 SaaS 전환 가속 中"),
                   "suppliers": ("공급자 교섭력", "핵심 부품 2개사 과점, 위협 高"),
               },
               center=("산업 내 경쟁", "상위 4사 점유율 70%, 가격 경쟁 심화"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "공급자 과점과 낮은 진입장벽이 동시에 마진을 압박한다. "
                "장기 공급계약과 차별화로 두 힘을 동시에 방어하라.")
