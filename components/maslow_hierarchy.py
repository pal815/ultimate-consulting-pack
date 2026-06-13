"""Maslow's hierarchy of needs — a 5-level motivational pyramid (매슬로 욕구단계).

A bottom-up pyramid of human needs: each layer must be largely satisfied before the
one above it becomes a primary motivator. From the BASE up: Physiological → Safety →
Love/Belonging → Esteem → Self-Actualization. The base is the widest (the broadest,
most universal need); layers narrow toward the apex (self-actualization, the rarest).

Unlike a Minto logic pyramid (top-down), the Maslow reading is BOTTOM-UP — so the
highlighted layer (the level a strategy targets) gets ACCENT teal while the rest recede
to navy/greys (data-ink discipline). Layers are TRAPEZOID autoshapes (the apex a
narrow trapezoid, the base a RECTANGLE), centered and stacked with a hairline gap; an
optional per-layer note sits in the right gutter, joined by a thin leader rule.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _layer_text(sp, title, sub=None, title_size=13, color=None, sub_color=None):
    """Center a bold layer title (and optional muted sub-line) inside an autoshape."""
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


def add_maslow(slide, left, top, width, height, levels, colors=None,
               highlight=4, apex_frac=0.34, gap=Pt(4), notes=True):
    """Draw a 5-level Maslow needs pyramid inside the (left, top, width, height) box.

    levels: list ordered BASE→APEX (Physiological → … → Self-Actualization). Each item
        is either a str (title) or a tuple of (title, sub) or (title, sub, note):
          title — the level label drawn inside the shape (bold)
          sub   — optional muted second line inside the shape
          note  — optional descriptive text shown in the right gutter
        The first level is the foundation (the widest base); the last is the apex.
    highlight: index of the level drawn in ACCENT (default the apex / self-actualization);
        the rest mute to navy/greys so one target level stands out.
    apex_frac: width of the apex's flat top edge as a fraction of the base width; sets
        how sharp the taper is (smaller = pointier). The whole stack sits on one linear
        slope so the layer edges line up into a single clean triangle.
    gap: vertical hairline gap between layers.
    notes: if True, render each level's note in the right gutter with a leader rule.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    n = max(1, len(levels))

    # ── normalize levels to (title, sub, note) triples ────────────────────────
    norm = []
    have_notes = False
    for lv in levels:
        if isinstance(lv, (tuple, list)):
            title = lv[0]
            sub = lv[1] if len(lv) > 1 else None
            note = lv[2] if len(lv) > 2 else None
        else:
            title, sub, note = lv, None, None
        if note:
            have_notes = True
        norm.append((title, sub, note))
    show_notes = notes and have_notes

    # ── carve a right gutter for the notes (only when some level has one) ──────
    note_w = int(min(width * 0.34, Inches(3.7))) if show_notes else 0
    note_gap = int(Inches(0.18)) if show_notes else 0
    pyr_w = width - note_w - note_gap          # width the triangle itself spans
    base_cx = left + pyr_w // 2                 # the triangle's vertical centerline

    # ── each level gets an equal-height band; widths sit on ONE linear ramp so the
    # outer edges form a single continuous slope. Width at vertical depth d (0 = apex
    # top edge … n = base bottom edge): w(d) = top_w + (base_w - top_w) * d/n. Because
    # Maslow reads BASE→APEX, level i (counted from the base) occupies depth band
    # (n-1-i) → (n-i): its bottom edge is wider than its top edge, and the base level
    # (i=0) is the widest rectangle. Adjacent levels share an edge exactly, so there is
    # no ledge between shapes. The apex keeps a small flat top (apex_frac of the base)
    # so a multi-word label stays readable.
    row = (height - gap * (n - 1)) // n
    base_w = pyr_w
    top_w = int(base_w * max(0.12, min(0.9, apex_frac)))

    def w_at(depth):
        return int(top_w + (base_w - top_w) * depth / n)

    # muted ramp for the supporting levels (navy/greys); the target level gets ACCENT
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
           Palette.GREY_600, Palette.GREY_400]

    for i, (title, sub, note) in enumerate(norm):
        # depth measured from the apex: base level (i=0) is the deepest band
        depth_top = n - 1 - i        # this level's upper edge depth
        depth_bot = n - i            # this level's lower edge depth (wider)
        w_top = w_at(depth_top)      # this level's upper edge (narrower)
        w_bot = w_at(depth_bot)      # this level's lower edge (wider)
        # stack visually top→bottom: apex (last item) at the top of the box
        y = top + (n - 1 - i) * (row + gap)
        x = base_cx - w_bot // 2     # position by the wider (bottom) edge, then center

        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[i % len(mut)]

        # pick a sub-line colour that actually contrasts with THIS level's fill: on the
        # dark levels (navy / dark-grey / accent) a light grey reads as crisp white-on-dark,
        # but on a light level (e.g. GREY_400) that same light grey washes out — there it
        # must flip to a mid/dark navy-grey so its contrast matches the other levels.
        lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
        sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200

        if i == 0:
            # base: a plain rectangle (the foundation — the widest, most universal need)
            sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w_bot, row)
        else:
            # middle levels + apex: a trapezoid widening downward. TRAPEZOID narrows
            # toward the TOP; adjustments[0] is the top-edge inset as a fraction of
            # width — set it to this level's (w_bot - w_top) gap so the slope is exact.
            sp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w_bot, row)
            try:
                inset = max(0.0, min(0.5, (w_bot - w_top) / (2.0 * w_bot)))
                sp.adjustments[0] = inset
            except (IndexError, ValueError):
                pass

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # label centered inside the shape (the trapezoid's bottom width gives room)
        ts = 13 if is_msg else 12
        _layer_text(sp, title, sub, title_size=ts, color=Palette.WHITE,
                    sub_color=sub_c)

        # ── right-gutter note + leader rule from the level's right edge ────────
        if show_notes and note:
            cy = int(y + row / 2)
            edge_x = x + w_bot
            note_x = left + pyr_w + note_gap
            # thin leader from the level edge to the note block
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), note_x - edge_x), Pt(1.2),
                     fill=Palette.GREY_400 if not is_msg else Palette.ACCENT)
            add_text(slide, note_x, y, note_w, row, note,
                     size=10.5, color=Palette.GREY_900 if not is_msg else Palette.ACCENT,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "기본 욕구가 충족되어야 상위 단계의 동기가 작동한다",
                     kicker="매슬로 욕구단계", source="출처: 예시 데이터 · Maslow's Hierarchy of Needs")
    # BASE → APEX: (라벨, 보조 라벨, 우측 설명)
    levels = [
        ("생리적 욕구", "Physiological",
         "의식주 · 수면 — 생존을 위한 가장 기본적이고 보편적인 욕구"),
        ("안전 욕구", "Safety",
         "신체 · 고용 · 자산의 안정과 위험으로부터의 보호"),
        ("애정 · 소속 욕구", "Love / Belonging",
         "가족 · 친구 · 조직 안에서의 관계와 유대감"),
        ("존중 욕구", "Esteem",
         "성취 · 인정 · 지위 — 타인의 존중과 자기 존중"),
        ("자아실현 욕구", "Self-Actualization",
         "잠재력의 완전한 실현 — 가장 드물게 도달하는 최상위 동기"),
    ]
    add_maslow(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.55),
               levels, highlight=4)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "하위 욕구가 결핍되면 상위 동기는 작동하지 않는다. 구성원의 충족 단계를 "
                "먼저 진단하고, 그 위 단계를 겨냥한 처방을 설계하라.")
