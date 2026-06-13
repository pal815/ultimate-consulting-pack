"""AIDA 모델 — a marketing funnel narrowing through Attention → Interest → Desire → Action.

The classic purchase-decision funnel: prospects enter wide at the top (Attention) and the
audience narrows at every step until the few who Act fall out the bottom. Four equal-height
bands stack with a hairline gap; each band is a TRAPEZOID that narrows DOWNWARD (its top edge
wider than its bottom edge), so the outer edges trace one continuous funnel slope and the
shrinking width reads as the falling audience. The decisive last stage — ACTION, the only one
that converts — carries the message in ACCENT; the earlier stages recede to navy/greys so the
eye lands on the conversion goal (data-ink discipline). An optional per-stage note sits in the
right gutter, joined by a thin leader rule. python-pptx's TRAPEZOID narrows toward the TOP, so
each band is vertically flipped (flipV) to narrow downward instead.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)

# Canonical AIDA stages (label + the marketing question each step answers)
_STAGES = [
    ("Attention", "주의"),
    ("Interest", "관심"),
    ("Desire", "욕구"),
    ("Action", "행동"),
]


def _band_label(slide, x, y, w, h, title, sub=None, title_size=13,
                color=None, sub_color=None):
    """Bold stage title (and optional muted sub-line) centred inside an UPRIGHT
    textbox overlaid on the band.

    The band shape itself is vertically flipped so it tapers downward, and a flipV
    flips the shape's own text frame too — drawing the label there would render every
    glyph upside-down. So the label lives in this separate, un-flipped textbox placed
    over the band's centred rect; the title stays on top, the muted sub-line below it,
    both upright and vertically centred.
    """
    color = color or Palette.WHITE
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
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
    return box


def add_aida(slide, left, top, width, height, stages=None, colors=None,
             highlight=None, neck_frac=0.34, gap=Pt(4), notes=True):
    """Draw an AIDA marketing funnel inside the (left, top, width, height) box.

    stages: list ordered TOP→BOTTOM (Attention→Action). Each item is either a str
        (title) or a tuple of (title, sub) or (title, sub, note):
          title — the stage label drawn inside the band (bold)
          sub   — optional muted second line inside the band
          note  — optional descriptive text shown in the right gutter
        Defaults to the canonical four AIDA stages (Attention / Interest / Desire /
        Action) with Korean sub-labels.
    highlight: index of the band drawn in ACCENT (default the LAST stage / Action — the
        only step that converts); the rest mute to navy/greys so the eye lands on the goal.
    neck_frac: width of the funnel's flat BOTTOM edge (the Action neck) as a fraction of
        the top width; sets how sharp the taper is (smaller = tighter neck). The whole
        stack sits on one linear slope so the band edges line up into a single clean funnel.
    gap: vertical hairline gap between bands.
    notes: if True, render each stage's note in the right gutter with a leader rule.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or _STAGES
    colors = colors or SERIES
    gap = int(gap)
    n = max(1, len(stages))
    if highlight is None:
        highlight = n - 1                       # Action — the conversion goal

    # ── normalize stages to (title, sub, note) triples ────────────────────────
    norm = []
    have_notes = False
    for s in stages:
        if isinstance(s, (tuple, list)):
            title = s[0]
            sub = s[1] if len(s) > 1 else None
            note = s[2] if len(s) > 2 else None
        else:
            title, sub, note = s, None, None
        if note:
            have_notes = True
        norm.append((title, sub, note))
    show_notes = notes and have_notes

    # ── carve a right gutter for the notes (only when some stage has one) ──────
    note_w = int(min(width * 0.34, Inches(3.7))) if show_notes else 0
    note_gap = int(Inches(0.18)) if show_notes else 0
    fun_w = width - note_w - note_gap           # width the funnel itself spans
    top_cx = left + fun_w // 2                   # the funnel's vertical centerline

    # ── each band gets an equal-height row; widths sit on ONE linear ramp so the
    # outer edges form a single continuous funnel slope. Width at vertical depth d
    # (0 = top edge … n = bottom neck): w(d) = top_w - (top_w - neck_w) * d/n. Band i
    # then spans top edge w(i) → bottom edge w(i+1); adjacent bands share an edge exactly,
    # so there is no ledge between shapes. The funnel keeps a flat bottom neck (neck_frac
    # of the top) so the decisive ACTION label stays readable.
    row = (height - gap * (n - 1)) // n
    top_w = fun_w
    neck_w = int(top_w * max(0.12, min(0.9, neck_frac)))

    def w_at(depth):
        return int(top_w - (top_w - neck_w) * depth / n)

    # muted ramp for the upper stages (navy/greys); the message band gets ACCENT
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
           Palette.GREY_600, Palette.GREY_400]

    for i, (title, sub, note) in enumerate(norm):
        w_top = w_at(i)              # this band's upper edge (wider)
        w_bot = w_at(i + 1)          # this band's lower edge (narrower)
        y = top + i * (row + gap)
        x = top_cx - w_top // 2      # position by the wider (top) edge, then center

        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[i % len(mut)]

        # pick a sub-line colour that actually contrasts with THIS band's fill: on the
        # dark bands (navy / dark-grey / accent) a light grey reads as crisp white-on-dark,
        # but on a light band (e.g. GREY_400) that same light grey washes out — there it
        # must flip to a mid/dark navy-grey so its contrast matches the other bands.
        lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
        sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200

        # A TRAPEZOID narrows toward the TOP; we want each band to narrow DOWNWARD, so
        # draw it at the wider TOP width and vertically flip it (flipV) — the flip turns
        # the narrow top into a narrow bottom. adjustments[0] is the (pre-flip top, post-
        # flip bottom) edge inset as a fraction of width — set it to this band's
        # (w_top - w_bot) gap so the slope is exact and continuous with its neighbours.
        sp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w_top, row)
        try:
            inset = max(0.0, min(0.5, (w_top - w_bot) / (2.0 * w_top)))
            sp.adjustments[0] = inset
        except (IndexError, ValueError):
            pass
        xfrm = sp._element.spPr.xfrm    # flip vertically → narrows downward
        if xfrm is not None:
            xfrm.set("flipV", "1")

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # label centred inside the band via a SEPARATE un-flipped textbox (the band
        # shape is flipV-ed to taper downward, which would invert its own text frame).
        # Size the overlay to the band's narrower BOTTOM edge and centre it on the
        # funnel axis, so the text stays inside the tapering shape at every height.
        ts = 13 if is_msg else 12
        lbl_w = max(int(Inches(1.2)), w_bot)
        _band_label(slide, top_cx - lbl_w // 2, y, lbl_w, row,
                    title, sub, title_size=ts, color=Palette.WHITE,
                    sub_color=sub_c)

        # ── right-gutter note + leader rule from the band's right edge ─────────
        if show_notes and note:
            cy = int(y + row / 2)
            # leader leaves from the band's right edge at its vertical mid-height; the
            # band tapers, so the edge x at mid-height is the average of top/bottom edges
            edge_x = int(top_cx + (w_top + w_bot) / 4.0)
            note_x = left + fun_w + note_gap
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), note_x - edge_x), Pt(1.2),
                     fill=Palette.ACCENT if is_msg else Palette.GREY_400)
            add_text(slide, note_x, y, note_w, row, note,
                     size=10.5, color=Palette.ACCENT if is_msg else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "주의에서 행동까지 고객이 좁혀지므로 단계별 메시지를 달리해야 한다",
                     kicker="AIDA 모델", source="출처: 예시 데이터 · AIDA Funnel")
    # TOP → BOTTOM: (영문 단계, 한글 보조 라벨, 우측 설명) — 4단계 퍼널
    stages = [
        ("Attention", "주의 — 인지",
         "광고·콘텐츠로 잠재 고객의 시선을 처음 사로잡는 최상단 단계"),
        ("Interest", "관심 — 흥미",
         "혜택·차별점을 전달해 더 알고 싶게 만드는 단계"),
        ("Desire", "욕구 — 선호",
         "후기·증거로 '갖고 싶다'는 구매 욕구를 키우는 단계"),
        ("Action", "행동 — 전환",
         "명확한 CTA로 실제 구매·가입을 이끌어내는 전환 단계"),
    ]
    add_aida(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.5), stages)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.4),
                "각 단계에서 고객 수가 줄어드는 만큼 메시지도 달라져야 한다. "
                "특히 마지막 행동(Action) 단계의 전환율을 끌어올리는 데 자원을 집중하라.")
