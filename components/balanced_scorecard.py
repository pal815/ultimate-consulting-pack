"""Balanced Scorecard (BSC) — four perspectives aligned to a central vision (custom shapes).

A center box (vision / strategy) ringed by four perspective panels — financial (top),
customer (right), internal process (bottom), learning & growth (left) — each a titled
header strip over a short list of strategic objectives, and each linked by an arrow that
points inward to the vision. The four perspectives are deliberately equal — all share one
neutral navy header — so they read as peer inputs to a single cause-and-effect structure;
ACCENT (teal) is reserved for the central vision box alone, the one thing the eye should
land on. Self-contained autoshapes (no native chart) so it always renders.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical four perspectives: (key, Korean label, English caption). Order is the
# bottom-up causal chain learning → process → customer → financial, but the panels
# are placed around the vision (see add_balanced_scorecard for positions).
_PERSPECTIVES = [
    ("financial", "재무", "Financial"),
    ("customer", "고객", "Customer"),
    ("process", "내부 프로세스", "Internal Process"),
    ("learning", "학습과 성장", "Learning & Growth"),
]


def _panel(slide, left, top, width, height, ko, en, objectives,
           header_fill, header_text, accent):
    """One perspective panel: a colored header strip (Korean label + English caption)
    above a white body holding the strategic objectives as a bulleted list."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the four perspectives read as one clean grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: Korean label over English caption ──
    hdr_h = int(Inches(0.5))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    htf = slide.shapes.add_textbox(left + int(Inches(0.1)), top,
                                   width - int(Inches(0.2)), hdr_h).text_frame
    # one-line header: keep the Korean label + English caption on a single row so all
    # four perspectives stay parallel (the longest caption, "Learning & Growth", would
    # otherwise wrap). word_wrap off + a slightly smaller caption keeps them aligned.
    htf.word_wrap = False
    htf.vertical_anchor = MSO_ANCHOR.MIDDLE
    htf.margin_left = 0
    htf.margin_right = 0
    htf.margin_top = 0
    htf.margin_bottom = 0
    p = htf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    rk = p.add_run()
    rk.text = ko
    rk.font.size = Pt(12.5)
    rk.font.bold = True
    rk.font.name = FONT
    rk.font.color.rgb = header_text
    rk2 = p.add_run()
    rk2.text = "   " + en
    rk2.font.size = Pt(8.5)
    rk2.font.name = FONT
    rk2.font.color.rgb = header_text

    # ── body: bulleted list of strategic objectives ──
    pad_x = int(Inches(0.14))
    body_t = top + hdr_h + int(Inches(0.07))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.06)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, b in enumerate(objectives):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(4)
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(10.5)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = accent
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(10.5)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_balanced_scorecard(slide, left, top, width, height, perspectives=None,
                           vision=None, colors=None):
    """Draw a Balanced Scorecard inside the (left, top, width, height) box.

    perspectives: dict keyed by "financial", "customer", "process", "learning";
        each value is (ko_label, en_caption, [objective, ...]).
    vision: (ko_label, one_line_statement) for the central vision/strategy box.
        ACCENT-highlighted hub the four perspectives align to.

    Layout — a 3x3 conceptual grid: the vision box sits in the middle; financial (top),
    customer (right), internal process (bottom), learning & growth (left) ring it, each
    with an arrow pointing inward to the vision. All four perspectives share one neutral
    navy header (they are equal peers); the central vision box is the single ACCENT.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    perspectives = perspectives or {}
    vision = vision or ("비전 · 전략", "전사 전략 목표")

    cx = left + width // 2
    cy = top + height // 2

    # Perspective-panel footprint. Side panels are wide and short; top/bottom panels
    # span more width so two objectives wrap cleanly.
    side_w = int(width * 0.27)          # left/right panel width
    side_h = int(height * 0.40)         # left/right panel height
    tb_w = int(width * 0.40)            # top/bottom panel width
    tb_h = int(height * 0.255)          # top/bottom panel height

    # Central vision box — a touch wider so it reads as the hub the spokes converge on.
    cw = int(width * 0.30)
    ch = int(height * 0.275)
    cl = int(cx - cw // 2)
    ct = int(cy - ch // 2)

    # Surrounding panel positions (centered on each axis).
    top_l = int(cx - tb_w // 2)
    top_t = top
    bot_l = top_l
    bot_t = int(top + height - tb_h)
    left_l = left
    left_t = int(cy - side_h // 2)
    right_l = int(left + width - side_w)
    right_t = left_t

    gap = int(Inches(0.1))             # breathing room between arrow and boxes

    # ── arrows: each perspective feeds the vision, so all point inward (drawn first,
    #    behind the panels) ──
    arr_fill = Palette.GREY_200
    ah = int(Inches(0.3))              # horizontal-arrow thickness
    aw_v = int(Inches(0.38))           # vertical-arrow width

    # top → center (points down)
    ay = top_t + tb_h + gap
    h_dn = ct - ay - gap
    if h_dn > 0:
        add_rect(slide, int(cx - aw_v // 2), ay, aw_v, h_dn,
                 fill=arr_fill, shape=MSO_SHAPE.DOWN_ARROW)
    # bottom → center (points up)
    ay2 = ct + ch + gap
    h_up = bot_t - ay2 - gap
    if h_up > 0:
        add_rect(slide, int(cx - aw_v // 2), ay2, aw_v, h_up,
                 fill=arr_fill, shape=MSO_SHAPE.UP_ARROW)
    # left → center (points right)
    ax = left_l + side_w + gap
    w_rt = cl - ax - gap
    if w_rt > 0:
        add_rect(slide, ax, int(cy - ah // 2), w_rt, ah,
                 fill=arr_fill, shape=MSO_SHAPE.RIGHT_ARROW)
    # right → center (points left)
    ax2 = cl + cw + gap
    w_lf = right_l - ax2 - gap
    if w_lf > 0:
        add_rect(slide, ax2, int(cy - ah // 2), w_lf, ah,
                 fill=arr_fill, shape=MSO_SHAPE.LEFT_ARROW)

    # ── four perspective panels ──
    # All four perspectives are peers, so they share ONE neutral navy header and navy
    # bullet markers — no perspective is highlighted. The lone ACCENT (teal) is the
    # central vision box, which the eye should land on as the thing they all serve.
    hdr_fill = Palette.NAVY
    bullet_clr = Palette.NAVY
    layout = [
        # (key, left, top, w, h)
        ("financial", top_l, top_t, tb_w, tb_h),
        ("customer", right_l, right_t, side_w, side_h),
        ("process", bot_l, bot_t, tb_w, tb_h),
        ("learning", left_l, left_t, side_w, side_h),
    ]
    defaults = {k: (ko, en, []) for k, ko, en in _PERSPECTIVES}
    for key, pl, pt, pw, ph in layout:
        ko, en, objectives = perspectives.get(key, defaults[key])
        _panel(slide, pl, pt, pw, ph, ko, en, objectives,
               header_fill=hdr_fill, header_text=Palette.WHITE, accent=bullet_clr)

    # ── center vision box (highlight hub) ──
    v_ko, v_body = vision
    sp = add_rect(slide, cl, ct, cw, ch, fill=Palette.ACCENT)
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
    r.text = v_ko
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = Palette.WHITE
    if v_body:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = v_body
        r2.font.size = Pt(9.5)
        r2.font.name = FONT
        r2.font.color.rgb = Palette.GREY_100

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "학습·프로세스 역량을 고객 가치로, 다시 재무 성과로 연결해야 비전이 달성된다",
                     kicker="균형성과표 (BSC)", source="출처: 예시 데이터 · 4대 관점")
    add_balanced_scorecard(
        slide, MARGIN, Inches(1.95), Inches(8.1), Inches(4.6),
        perspectives={
            "financial": ("재무", "Financial",
                          ["영업이익률 15% 달성", "신규 사업 매출 비중 20%"]),
            "customer": ("고객", "Customer",
                         ["고객 유지율 90%", "NPS 50점 이상"]),
            "process": ("내부 프로세스", "Internal Process",
                        ["납기 준수율 98%", "신제품 출시 주기 30% 단축"]),
            "learning": ("학습과 성장", "Learning & Growth",
                         ["핵심 인재 이탈률 5% 이하", "직원 1인당 교육 40시간"]),
        },
        vision=("비전 · 전략", "지속 가능한 수익 성장"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "재무 성과는 결과일 뿐이다. 학습·성장에 대한 투자가 프로세스를 개선하고, "
                "이것이 고객 가치를 높여 재무로 이어지는 인과 사슬을 함께 관리하라.")
