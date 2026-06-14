"""Pyramid diagram — stacked tiers forming a triangle (Minto pyramid / hierarchy).

A top-down logic stack: horizontal tiers narrow toward the apex and widen to the base,
so the silhouette reads as a triangle. The APEX is the governing thought (the single
answer that everything below supports); each lower tier is one level of supporting
argument. The apex carries the message in ACCENT; the supporting tiers recede to
navy/greys so the eye climbs to the governing thought (data-ink discipline). Tiers are
TRAPEZOID autoshapes (the base tier a RECTANGLE), centered and stacked with a hairline
gap; an optional per-tier note sits in the right gutter, joined by a thin leader rule.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN, ink_on, lum)


def _tier_text(sp, title, sub=None, title_size=13, color=None, sub_color=None):
    """Center a bold tier title (and optional muted sub-line) inside an autoshape."""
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


def add_pyramid(slide, left, top, width, height, tiers, colors=None,
                highlight=0, apex_frac=0.30, gap=Pt(4), notes=True):
    """Draw a stacked-tier pyramid inside the (left, top, width, height) box.

    tiers: list ordered APEX→BASE. Each item is either a str (title) or a tuple of
        (title, sub) or (title, sub, note):
          title — the tier label drawn inside the shape (bold)
          sub   — optional muted second line inside the shape
          note  — optional descriptive text shown in the right gutter
        The first tier is the governing thought (the apex of the triangle).
    highlight: index of the tier drawn in ACCENT (default the apex / governing thought);
        the rest mute to navy/greys so the eye climbs to the message.
    apex_frac: width of the apex's flat top edge as a fraction of the base width; sets
        how sharp the taper is (smaller = pointier). The whole stack sits on one linear
        slope so the tier edges line up into a single clean triangle.
    gap: vertical hairline gap between tiers.
    notes: if True, render each tier's note in the right gutter with a leader rule.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    n = max(1, len(tiers))

    # ── normalize tiers to (title, sub, note) triples ─────────────────────────
    norm = []
    have_notes = False
    for t in tiers:
        if isinstance(t, (tuple, list)):
            title = t[0]
            sub = t[1] if len(t) > 1 else None
            note = t[2] if len(t) > 2 else None
        else:
            title, sub, note = t, None, None
        if note:
            have_notes = True
        norm.append((title, sub, note))
    show_notes = notes and have_notes

    # ── carve a right gutter for the notes (only when some tier has one) ───────
    note_w = int(min(width * 0.34, Inches(3.7))) if show_notes else 0
    note_gap = int(Inches(0.18)) if show_notes else 0
    pyr_w = width - note_w - note_gap          # width the triangle itself spans
    base_cx = left + pyr_w // 2                 # the triangle's vertical centerline

    # ── each tier gets an equal-height band; widths sit on ONE linear ramp so the
    # outer edges form a single continuous slope. Width at vertical depth d (0 = apex
    # top edge … n = base bottom edge): w(d) = top_w + (base_w - top_w) * d/n. Tier i
    # then spans top edge w(i) → bottom edge w(i+1); adjacent tiers share an edge exactly,
    # so there is no ledge between shapes. The apex keeps a small flat top (apex_frac of
    # the base) so a multi-word governing thought stays readable.
    row = (height - gap * (n - 1)) // n
    base_w = pyr_w
    top_w = int(base_w * max(0.12, min(0.9, apex_frac)))

    def w_at(depth):
        return int(top_w + (base_w - top_w) * depth / n)

    # muted ramp for the supporting tiers (navy/greys); the message tier gets ACCENT
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
           Palette.GREY_600, Palette.GREY_400]

    for i, (title, sub, note) in enumerate(norm):
        w_top = w_at(i)              # this tier's upper edge
        w_bot = w_at(i + 1)          # this tier's lower edge (wider)
        y = top + i * (row + gap)
        x = base_cx - w_bot // 2     # position by the wider (bottom) edge, then center

        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[i % len(mut)]

        # pick text colours that actually contrast with THIS tier's fill (single source of
        # truth = theme.ink_on / theme.lum, so re-skinning the palette can never strand a
        # tier with washed-out text). On dark tiers (navy / dark-grey / accent / black) the
        # bold title is white and the sub-line a light grey; on a LIGHT tier (e.g. GREY_400)
        # white washes out, so both flip to charcoal — the title to ink_on's dark ink, the
        # sub-line a touch lighter so the two-line hierarchy still reads.
        is_light = lum(fill) >= 0.52          # same threshold ink_on() uses internally
        title_c = ink_on(fill)                # WHITE on dark fills, GREY_900 on light fills
        sub_c = Palette.GREY_600 if is_light else Palette.GREY_200

        if i == n - 1:
            # base: a plain rectangle (the foundation)
            sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w_bot, row)
        else:
            # apex + middle tiers: a trapezoid widening downward. TRAPEZOID narrows
            # toward the TOP; adjustments[0] is the top-edge inset as a fraction of
            # width — set it to this tier's (w_bot - w_top) gap so the slope is exact.
            sp = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, x, y, w_bot, row)
            try:
                inset = max(0.0, min(0.5, (w_bot - w_top) / (2.0 * w_bot)))
                sp.adjustments[0] = inset
            except (IndexError, ValueError):
                pass

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # label centered inside the shape (the trapezoid's bottom width gives room).
        # title colour is luminance-driven (title_c) so it stays legible on light tiers too.
        ts = 13 if is_msg else 12
        _tier_text(sp, title, sub, title_size=ts, color=title_c,
                   sub_color=sub_c)

        # ── right-gutter note + leader rule from the tier's right edge ─────────
        if show_notes and note:
            cy = int(y + row / 2)
            edge_x = x + w_bot
            note_x = left + pyr_w + note_gap
            # thin leader from the tier edge to the note block
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), note_x - edge_x), Pt(1.2),
                     fill=Palette.GREY_400 if not is_msg else Palette.ACCENT)
            add_text(slide, note_x, y, note_w, row, note,
                     size=10.5, color=Palette.GREY_900 if not is_msg else Palette.ACCENT,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "성장은 단일 목표 아래 세 갈래 실행과제로 정렬되어야 한다",
                     kicker="전략 피라미드", source="출처: 예시 데이터 · Minto Pyramid")
    # APEX → BASE: (라벨, 보조 라벨, 우측 설명)
    tiers = [
        ("두 자릿수 성장", "지배 메시지",
         "전사가 합의한 단일 목표 — 아래 모든 논리가 향하는 결론"),
        ("핵심 전략 방향", "고객 · 제품 · 운영",
         "성장을 떠받치는 3대 상위 전략 축"),
        ("실행 과제", "Initiatives",
         "각 전략을 구체화하는 우선순위 과제와 KPI"),
        ("실행 기반", "People · Data · Process",
         "과제 실행을 가능케 하는 조직 · 데이터 · 프로세스 토대"),
    ]
    add_pyramid(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.55),
                tiers, highlight=0)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "최상단의 지배 메시지가 명확해야 아래 전략·과제·기반이 한 방향으로 "
                "정렬된다. 목표를 먼저 합의하고 그 아래로 논리를 전개하라.")
