"""Keller CBBE brand-equity pyramid — four stacked stages climbing to brand resonance.

Keller's Customer-Based Brand Equity model is a four-step ladder, read BOTTOM→TOP:
Identity (who are you? — salience) → Meaning (what are you? — performance/imagery) →
Response (what about you? — judgments/feelings) → Resonance (what about you and me? — the
apex). Each step answers a customer question and is split into the sub-blocks Keller
defines; the silhouette narrows toward the apex so the eye climbs the ladder to RESONANCE,
the deepest brand relationship — the single block carried in ACCENT while the lower steps
recede to navy/greys (data-ink discipline). Steps are TRAPEZOID autoshapes (the base a
RECTANGLE), centered and stacked with a hairline gap; the left gutter carries each step's
brand-building objective with a thin leader rule, and the right edge labels the customer
question each step answers.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _step_text(sp, title, sub=None, title_size=13, color=None, sub_color=None):
    """Center a bold step title (and optional muted sub-line) inside an autoshape."""
    color = color or Palette.WHITE
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(3)); tf.margin_right = int(Pt(3))
    tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(9.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color or Palette.GREY_200
    return sp


def add_cbbe_pyramid(slide, left, top, width, height, steps=None,
                     apex_frac=0.34, gap=Pt(4), objectives=True, questions=True):
    """Draw a Keller CBBE brand-equity pyramid inside the (left, top, width, height) box.

    steps: list of four stages ordered BOTTOM(Identity)→TOP(Resonance). Each item is
        either a str (title) or a tuple of (title, sub) or (title, sub, objective, question):
          title     — the stage label drawn inside the shape (bold)
          sub       — optional muted second line inside the shape (Keller's sub-blocks)
          objective — optional brand-building objective shown in the LEFT gutter
          question  — optional customer question shown at the RIGHT edge
        Defaults to Keller's canonical four-stage ladder when omitted.
    apex_frac: width of the apex's flat top edge as a fraction of the base width; sets how
        sharp the taper is. The whole stack sits on one linear slope so the step edges line
        up into a single clean triangle.
    gap: vertical hairline gap between steps.
    objectives / questions: render the left-gutter objective leader rules / right-edge
        customer questions when present.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    if steps is None:
        steps = _DEFAULT_STEPS
    n = max(1, len(steps))

    # ── normalize steps to (title, sub, objective, question) tuples ────────────
    norm = []
    have_obj = have_q = False
    for s in steps:
        if isinstance(s, (tuple, list)):
            title = s[0]
            sub = s[1] if len(s) > 1 else None
            obj = s[2] if len(s) > 2 else None
            ques = s[3] if len(s) > 3 else None
        else:
            title, sub, obj, ques = s, None, None, None
        if obj:
            have_obj = True
        if ques:
            have_q = True
        norm.append((title, sub, obj, ques))
    show_obj = objectives and have_obj
    show_q = questions and have_q

    # ── carve a left gutter for the brand-building objectives ──────────────────
    obj_w = int(min(width * 0.26, Inches(2.5))) if show_obj else 0
    obj_gap = int(Inches(0.16)) if show_obj else 0
    # ── and a right gutter for the customer questions ──────────────────────────
    q_w = int(min(width * 0.22, Inches(2.05))) if show_q else 0
    q_gap = int(Inches(0.16)) if show_q else 0

    pyr_left = left + obj_w + obj_gap
    pyr_w = width - obj_w - obj_gap - q_w - q_gap   # width the triangle itself spans
    base_cx = pyr_left + pyr_w // 2                  # the triangle's vertical centerline

    # ── each step gets an equal-height band; widths sit on ONE linear ramp so the
    # outer edges form a single continuous slope. Steps are stored BOTTOM→TOP, so the
    # FIRST item is the widest base and the LAST is the apex. Width at vertical depth d
    # measured from the apex (0 = apex top edge … n = base bottom edge):
    # w(d) = top_w + (base_w - top_w) * d/n. Step i (from the base) draws into the band
    # at row position (n-1-i) from the top; adjacent steps share an edge exactly so there
    # is no ledge. The apex keeps a small flat top (apex_frac of the base) so RESONANCE
    # stays readable.
    row = (height - gap * (n - 1)) // n
    base_w = pyr_w
    top_w = int(base_w * max(0.12, min(0.9, apex_frac)))

    def w_at(depth):
        return int(top_w + (base_w - top_w) * depth / n)

    # muted ramp for the foundation steps (navy/greys); the apex gets ACCENT. Indexed
    # from the BASE up so the lower foundation reads dark-navy and lightens upward.
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.GREY_600,
           Palette.NAVY, Palette.GREY_400]

    for i, (title, sub, obj, ques) in enumerate(norm):
        depth_top = (n - 1 - i)      # this step's distance-from-apex at its UPPER edge
        w_top = w_at(depth_top)      # upper edge (narrower)
        w_bot = w_at(depth_top + 1)  # lower edge (wider)
        y = top + depth_top * (row + gap)
        x = base_cx - w_bot // 2     # position by the wider (bottom) edge, then center

        is_apex = (i == n - 1)
        fill = Palette.ACCENT if is_apex else mut[i % len(mut)]

        # pick a sub-line colour that contrasts with THIS step's fill: light grey reads
        # crisp on the dark fills (navy / dark-grey / accent), but washes out on a light
        # tier (GREY_400) — there it must flip to a dark navy-grey.
        lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
        sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200

        if i == 0:
            # base (Identity): a plain rectangle (the foundation of the brand)
            sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w_bot, row)
        else:
            # middle steps + apex: a trapezoid widening downward. TRAPEZOID narrows toward
            # the TOP; adjustments[0] is the top-edge inset as a fraction of width — set it
            # to this step's (w_bot - w_top) gap so the slope is exact.
            sp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w_bot, row)
            try:
                inset = max(0.0, min(0.5, (w_bot - w_top) / (2.0 * w_bot)))
                sp.adjustments[0] = inset
            except (IndexError, ValueError):
                pass

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # match the title colour to the fill the same way the sub-line does: white on the
        # dark/accent tiers, but flip to dark navy-grey on the light GREY_400 tier so the
        # bold title clears the WCAG large-text contrast floor instead of washing out.
        title_c = Palette.GREY_900 if lum > 150 else Palette.WHITE
        ts = 14 if is_apex else 12.5
        _step_text(sp, title, sub, title_size=ts, color=title_c, sub_color=sub_c)

        cy = int(y + row / 2)

        # ── left-gutter objective + leader rule into the step's left edge ──────
        if show_obj and obj:
            edge_x = x
            obj_x = left
            add_rect(slide, obj_x + obj_w, int(cy - Pt(0.6)),
                     max(int(Pt(2)), edge_x - (obj_x + obj_w)), Pt(1.2),
                     fill=Palette.ACCENT if is_apex else Palette.GREY_400)
            add_text(slide, obj_x, y, obj_w, row, obj,
                     size=10, color=Palette.ACCENT if is_apex else Palette.GREY_900,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        # ── right-edge customer question (the question each step answers) ──────
        if show_q and ques:
            q_x = left + width - q_w
            add_text(slide, q_x, y, q_w, row, ques,
                     size=10, bold=is_apex,
                     color=Palette.ACCENT if is_apex else Palette.GREY_600,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


# Keller's canonical four stages, BOTTOM(Identity)→TOP(Resonance).
# (title, sub-blocks, brand-building objective, customer question)
_DEFAULT_STEPS = [
    ("아이덴티티", "현저성(Salience)",
     "깊고 넓은\n브랜드 인지", "당신은 누구인가?"),
    ("의미", "성능 · 이미지",
     "충족된 브랜드\n연상의 형성", "당신은 무엇인가?"),
    ("반응", "판단 · 감정",
     "긍정적이고\n접근가능한 반응", "당신은 어떠한가?"),
    ("공명", "Resonance",
     "강력하고 적극적인\n충성 관계", "당신과 나의 관계는?"),
]


def demo(slide):
    add_action_title(slide, "브랜드 자산은 인지에서 출발해 충성 관계(공명)로 쌓아 올려야 한다",
                     kicker="브랜드 전략", source="출처: 예시 데이터 · Keller CBBE Model")
    # BOTTOM(아이덴티티) → TOP(공명): (라벨, 보조 라벨, 좌측 목표, 우측 고객 질문)
    steps = [
        ("아이덴티티", "현저성(Salience)",
         "깊고 넓은\n브랜드 인지", "당신은 누구인가?"),
        ("의미", "성능 · 이미지",
         "충족된 브랜드\n연상 형성", "당신은 무엇인가?"),
        ("반응", "판단 · 감정",
         "긍정적이고\n접근가능한 반응", "당신은 어떠한가?"),
        ("공명", "충성 · 애착 · 커뮤니티",
         "강력하고 적극적인\n충성 관계", "당신과 나의 관계는?"),
    ]
    add_cbbe_pyramid(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.5), steps)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.6),
                "최상단의 공명(충성 관계)은 아래 세 단계가 순서대로 충족될 때만 도달한다. "
                "인지 기반을 넓힌 뒤 의미·반응을 설계해 고객과의 능동적 관계로 끌어올려라.")
