"""Jobs-to-be-Done (JTBD) — the Forces of Progress around a switch decision.

The JTBD "forces diagram": a customer only switches to a new solution when the
forces of PROGRESS outweigh the forces of INERTIA. Two forces push the customer
toward change — the PUSH of the current situation (frustration with today) and the
PULL of the new solution (attraction of the better way). Two forces hold them back —
ANXIETY about the new (fear of the unknown) and HABIT of the present (comfort of the
status quo). They meet head-on at the central SWITCH decision.

Layout — the two progress forces stack on the LEFT as navy arrows shooting RIGHT into
the decision; the two inertia forces stack on the RIGHT as grey arrows shooting LEFT
back against it. The switch sits in the middle as the single ACCENT teal node (the
message: change happens only when progress beats inertia). All autoshapes — no native
chart — so it always renders. Teal is the only accent; navy = demand forces that win
the deal, grey = resistance that must be overcome (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN,
                    lum, ink_on)


def _arrow_text_colors(fill):
    """Luminance-driven text trio for a force arrow, so left (navy) and right (grey)
    arrows reach the SAME contrast regardless of fill.

    Returns (label, caption, body) colours chosen off the fill's luminance:
      • dark fill  → crisp WHITE label, with the EN caption / body a hair softer (GREY_200)
        but still high-contrast on navy;
      • light fill → charcoal (GREY_900) label via ink_on, with the EN caption / body in
        GREY_900 too (NOT the washed GREY_600 that QA flagged as low-contrast on grey).
    Single source of truth: every colour derives from `fill`, so any theme/palette stays balanced."""
    label = ink_on(fill)                                   # WHITE on dark, GREY_900 on light
    if lum(fill) < 0.52:                                   # dark arrow (e.g. navy)
        caption = body = Palette.GREY_200                  # soft-white, reads clearly on navy
    else:                                                  # light arrow (e.g. grey)
        caption = body = Palette.GREY_900                  # charcoal — strong on light grey
    return label, caption, body


# The canonical four forces. Each: (ko_label, en_caption, one_line_body).
# Index 0–1 = progress (push/pull, left, drive change); 2–3 = inertia (right, resist).
_PUSH = ("밀어내는 힘", "Push of the situation", "현재 방식에 대한 불만·문제")
_PULL = ("끌어당기는 힘", "Pull of the new", "새 솔루션이 주는 매력·기대")
_ANXIETY = ("불안", "Anxiety of the new", "새것에 대한 두려움·불확실성")
_HABIT = ("관성", "Habit of the present", "기존 방식의 익숙함·편안함")


def _force_arrow(slide, left, top, width, height, shape, fill, label, en, body,
                 text_color, en_color, body_color, align):
    """One force as a directional arrow holding a stacked KO label / EN caption /
    one-line body, all centered inside the shaft as a single text frame."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    sp = add_rect(slide, left, top, width, height, fill=fill,
                  line=Palette.WHITE, line_w=Pt(1.25), shape=shape)
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    # nudge text off the chevron point so it never collides with the arrowhead
    tf.margin_left = Inches(0.30) if shape == MSO_SHAPE.RIGHT_ARROW else Inches(0.14)
    tf.margin_right = Inches(0.30) if shape == MSO_SHAPE.LEFT_ARROW else Inches(0.14)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)

    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = label
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = text_color

    p2 = tf.add_paragraph()
    p2.alignment = align
    r2 = p2.add_run()
    r2.text = en
    r2.font.size = Pt(8.5)
    r2.font.name = FONT
    r2.font.color.rgb = en_color

    p3 = tf.add_paragraph()
    p3.alignment = align
    r3 = p3.add_run()
    r3.text = body
    r3.font.size = Pt(9)
    r3.font.name = FONT
    r3.font.color.rgb = body_color
    return sp


def add_jtbd(slide, left, top, width, height, progress=None, inertia=None,
             switch=None, colors=None):
    """Draw the JTBD Forces of Progress inside the (left, top, width, height) box.

    progress: list of two (ko, en, body) — the forces that DRIVE the switch
        (Push of the situation, Pull of the new). Drawn as navy RIGHT arrows on the
        left, pointing into the decision.
    inertia: list of two (ko, en, body) — the forces that RESIST the switch
        (Anxiety of the new, Habit of the present). Drawn as grey LEFT arrows on the
        right, pointing back against the decision.
    switch: (ko, en) for the central decision node — the single ACCENT highlight.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    progress = list(progress) if progress else [_PUSH, _PULL]
    inertia = list(inertia) if inertia else [_ANXIETY, _HABIT]
    switch = switch or ("전환 결정", "Switch")

    cx = left + width // 2
    cy = top + height // 2

    # ── central switch node: a teal oval the four forces converge on ──
    sw_w = int(width * 0.20)
    sw_h = int(min(height * 0.40, Inches(1.7)))
    sw_l = int(cx - sw_w // 2)
    sw_t = int(cy - sw_h // 2)

    gap = int(Inches(0.16))            # breathing room between arrow tip and node
    # each side gets the runway from the box edge to the node edge, minus the gap
    side_w = (sw_l - left) - gap
    arrow_w = int(side_w)
    # two stacked arrows per side, with a row gutter between them
    row_gap = int(min(height * 0.10, Inches(0.4)))
    arrow_h = (height - row_gap) // 2
    top_t = top
    bot_t = top + arrow_h + row_gap

    # ── progress forces (left → right, navy): push then pull ──
    pf_fill = Palette.NAVY
    pf_label, pf_cap, pf_body = _arrow_text_colors(pf_fill)
    for i, (ko, en, body) in enumerate(progress[:2]):
        ay = top_t if i == 0 else bot_t
        _force_arrow(slide, left, ay, arrow_w, arrow_h, MSO_SHAPE.RIGHT_ARROW,
                     fill=pf_fill, label=ko, en=en, body=body,
                     text_color=pf_label, en_color=pf_cap,
                     body_color=pf_body, align=PP_ALIGN.LEFT)

    # ── inertia forces (right → left, grey): anxiety then habit ──
    # text colours derive from the SAME fill via _arrow_text_colors, so the grey arrows'
    # EN caption / body land on charcoal (not washed GREY_600) and match the navy side's contrast.
    if_fill = Palette.GREY_400
    if_label, if_cap, if_body = _arrow_text_colors(if_fill)
    ix = sw_l + sw_w + gap
    for i, (ko, en, body) in enumerate(inertia[:2]):
        ay = top_t if i == 0 else bot_t
        _force_arrow(slide, ix, ay, arrow_w, arrow_h, MSO_SHAPE.LEFT_ARROW,
                     fill=if_fill, label=ko, en=en, body=body,
                     text_color=if_label, en_color=if_cap,
                     body_color=if_body, align=PP_ALIGN.RIGHT)

    # ── side captions: PROGRESS pushes change, INERTIA resists it ──
    cap_h = int(Inches(0.26))
    add_text(slide, left, top - cap_h - int(Inches(0.02)), arrow_w, cap_h,
             "변화를 추진하는 힘  Forces of progress", size=10, bold=True,
             color=Palette.NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, ix, top - cap_h - int(Inches(0.02)), arrow_w, cap_h,
             "변화를 가로막는 힘  Forces of inertia", size=10, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── central switch node last, on top: the ACCENT highlight ──
    add_rect(slide, sw_l, sw_t, sw_w, sw_h, fill=Palette.ACCENT,
             line=Palette.WHITE, line_w=Pt(1.5), shape=MSO_SHAPE.OVAL)
    sw_ko, sw_en = switch
    th = int(sw_h * 0.56)
    ty = int(cy - th // 2)
    add_text(slide, sw_l, ty, sw_w, int(th * 0.6), sw_ko, size=13, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, sw_l, ty + int(th * 0.6), sw_w, int(th * 0.4), sw_en, size=9,
             color=Palette.GREY_100, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "추진력(불만·매력)이 관성(불안·습관)을 넘어설 때 비로소 전환이 일어난다",
                     kicker="고객 전환 동인 분석", source="출처: 예시 데이터 · Jobs-to-be-Done")
    add_jtbd(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
             progress=[
                 ("밀어내는 힘", "Push of the situation", "수작업 반복 장애에 대한 불만"),
                 ("끌어당기는 힘", "Pull of the new", "자동화·실시간 분석의 기대 효익"),
             ],
             inertia=[
                 ("불안", "Anxiety of the new", "데이터 이관·학습 비용 우려"),
                 ("관성", "Habit of the present", "기존 툴·업무 흐름에 대한 익숙함"),
             ],
             switch=("전환 결정", "Switch"))
    add_legend(slide, MARGIN, Inches(6.5),
               ["추진력(Push·Pull)", "전환 결정", "관성(Anxiety·Habit)"],
               [Palette.NAVY, Palette.ACCENT, Palette.GREY_400])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "기능(끌어당기는 힘)만 강조해선 부족하다. 이관 불안과 기존 습관을 함께 "
                "줄여줘야 추진력이 관성을 이기고 전환이 실제로 일어난다.")
