"""GRPI 팀 효과성 모델 — a four-layer diagnostic pyramid (Rubin·Plovnick·Fry).

A team's effectiveness is read TOP-DOWN through four stacked layers:
  Goals (목표) → Roles (역할) → Processes (프로세스) → Interpersonal relationships (관계).
Goals sit at the APEX because every layer below only makes sense once the goal is
shared; when a team struggles you diagnose from the top — clarify Goals before
re-cutting Roles, fix Roles before re-engineering Processes, and treat Interpersonal
friction last (it is usually a SYMPTOM of unclear layers above). The apex (Goals) is the
governing layer and carries the message in ACCENT; the supporting layers recede to
navy/greys so the eye climbs to the goal (data-ink discipline). Layers are TRAPEZOID
autoshapes (the base a RECTANGLE), centered and stacked on one linear slope with a
hairline gap; a per-layer diagnostic note sits in the right gutter, joined by a leader rule.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _trapezoid(slide, cx, y, w_top, w_bot, row):
    """Build a downward-widening trapezoid as an exact FREEFORM (top edge w_top,
    bottom edge w_bot), centered on cx. Drawing the corners explicitly — rather than
    relying on a TRAPEZOID autoshape's adjustment handle (whose inset is clamped/
    nonlinear) — guarantees each layer's bottom edge equals the next layer's top edge
    exactly, so the stacked silhouette is one continuous apex→base slope with no ledge.
    Returns a shape that still exposes .text_frame/.fill/.line like an autoshape."""
    x_tl = int(cx - w_top / 2); x_tr = int(cx + w_top / 2)
    x_bl = int(cx - w_bot / 2); x_br = int(cx + w_bot / 2)
    y_top = int(y); y_bot = int(y + row)
    fb = slide.shapes.build_freeform(Emu(x_tl), Emu(y_top), scale=1.0)
    fb.add_line_segments(
        [(Emu(x_tr), Emu(y_top)),
         (Emu(x_br), Emu(y_bot)),
         (Emu(x_bl), Emu(y_bot))],
        close=True)
    return fb.convert_to_shape()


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


def add_grpi(slide, left, top, width, height, layers=None, colors=None,
             highlight=0, apex_frac=0.34, gap=Pt(4), notes=True):
    """Draw the GRPI team-effectiveness pyramid inside the (left, top, width, height) box.

    layers: list ordered APEX→BASE (Goals → Roles → Processes → Interpersonal). Each item
        is a str (title) or a tuple of (title, sub) or (title, sub, note):
          title — the layer label drawn inside the shape (bold), e.g. "목표 (Goals)"
          sub   — optional muted second line inside the shape
          note  — optional diagnostic prompt shown in the right gutter
        Defaults to the canonical four GRPI layers when None.
    highlight: index of the layer drawn in ACCENT — default the apex (Goals), the layer
        you diagnose first; the rest mute to navy/greys so the eye climbs to the goal.
    apex_frac: width of the apex's flat top edge as a fraction of the base width; sets how
        sharp the taper is (smaller = pointier). The whole stack sits on one linear slope
        so the layer edges line up into a single clean triangle.
    gap: vertical hairline gap between layers.
    notes: if True, render each layer's diagnostic note in the right gutter with a leader rule.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)

    # canonical GRPI layers (apex → base) when the caller passes nothing
    if layers is None:
        layers = [
            ("목표 (Goals)", "무엇을 달성하는가"),
            ("역할 (Roles)", "누가 무엇을 책임지는가"),
            ("프로세스 (Processes)", "어떻게 일하고 결정하는가"),
            ("관계 (Interpersonal)", "어떻게 신뢰하고 소통하는가"),
        ]
    n = max(1, len(layers))

    # ── normalize layers to (title, sub, note) triples ────────────────────────
    norm = []
    have_notes = False
    for t in layers:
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

    # ── carve a right gutter for the notes (only when some layer has one) ──────
    note_w = int(min(width * 0.34, Inches(3.7))) if show_notes else 0
    note_gap = int(Inches(0.18)) if show_notes else 0
    pyr_w = width - note_w - note_gap          # width the triangle itself spans
    base_cx = left + pyr_w // 2                 # the triangle's vertical centerline

    # ── each layer gets an equal-height band; widths sit on ONE linear ramp so the
    # outer edges form a single continuous slope. Width at vertical depth d (0 = apex
    # top edge … n = base bottom edge): w(d) = top_w + (base_w - top_w) * d/n. Layer i
    # then spans top edge w(i) → bottom edge w(i+1); adjacent layers share an edge exactly,
    # so there is no ledge between shapes. The apex keeps a small flat top (apex_frac of the
    # base) so the goal label stays readable.
    row = (height - gap * (n - 1)) // n
    base_w = pyr_w
    top_w = int(base_w * max(0.12, min(0.9, apex_frac)))

    def w_at(depth):
        return int(top_w + (base_w - top_w) * depth / n)

    # muted ramp for the supporting layers (navy/greys); the goal layer gets ACCENT
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
           Palette.GREY_600, Palette.GREY_400]

    for i, (title, sub, note) in enumerate(norm):
        w_top = w_at(i)              # this layer's upper edge
        w_bot = w_at(i + 1)          # this layer's lower edge (wider)
        y = top + i * (row + gap)
        x = base_cx - w_bot // 2     # position by the wider (bottom) edge, then center

        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[i % len(mut)]

        # pick a sub-line colour that actually contrasts with THIS layer's fill: on the
        # dark layers (navy / dark-grey / accent) a light grey reads as crisp white-on-dark,
        # but on a light layer (e.g. GREY_400) that same light grey washes out — there it
        # must flip to a mid/dark navy-grey so its contrast matches the other layers.
        lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
        sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200

        # every layer is an exact FREEFORM trapezoid on the shared linear ramp: its top
        # edge = w_at(i) and bottom edge = w_at(i+1), both centered on base_cx, so layer
        # i's bottom edge coincides exactly with layer i+1's top edge and the outer
        # profile is one continuous apex→base slope (no ledge). The relational base layer
        # is the widest trapezoid grounding the stack; its bottom edge spans pyr_w.
        sp = _trapezoid(slide, base_cx, y, w_top, w_bot, row)

        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1.25)

        # label centered inside the shape (the trapezoid's bottom width gives room)
        ts = 13 if is_msg else 12
        _layer_text(sp, title, sub, title_size=ts, color=Palette.WHITE,
                    sub_color=sub_c)

        # ── right-gutter diagnostic note + leader rule from the layer's right edge ─
        if show_notes and note:
            cy = int(y + row / 2)
            edge_x = x + w_bot
            note_x = left + pyr_w + note_gap
            # thin leader from the layer edge to the note block
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), note_x - edge_x), Pt(1.2),
                     fill=Palette.GREY_400 if not is_msg else Palette.ACCENT)
            add_text(slide, note_x, y, note_w, row, note,
                     size=10.5, color=Palette.GREY_900 if not is_msg else Palette.ACCENT,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── top-down diagnosis arrow in the left gutter (Goals first → relationships last) ─
    arrow_w = int(Inches(0.3))
    arrow_x = left - arrow_w - int(Inches(0.06))
    if arrow_x > int(Inches(0.05)):
        ar = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, arrow_x, top,
                                    arrow_w, height)
        ar.shadow.inherit = False
        ar.fill.solid(); ar.fill.fore_color.rgb = Palette.GREY_200
        ar.line.fill.background()
        add_text(slide, arrow_x - int(Inches(0.02)), top, arrow_w + int(Inches(0.04)),
                 height, "진단 순서 ▼", size=8.5, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "팀 성과 부진은 관계가 아니라 목표·역할의 모호함에서 비롯된다",
                     kicker="GRPI 팀 효과성 모델",
                     source="출처: 예시 데이터 · Rubin·Plovnick·Fry GRPI")
    # APEX → BASE: (라벨, 보조 라벨, 우측 진단 질문)
    layers = [
        ("목표 (Goals)", "방향 · 우선순위",
         "팀이 같은 결과를 향하는가 — 성공의 정의를 공유하는가"),
        ("역할 (Roles)", "책임 · 권한",
         "누가 무엇을 책임지는가 — R&R 중복·공백은 없는가"),
        ("프로세스 (Processes)", "의사결정 · 협업",
         "어떻게 일하고 결정하는가 — 정보 흐름은 원활한가"),
        ("관계 (Interpersonal)", "신뢰 · 소통",
         "서로 신뢰하고 솔직하게 소통하는가 — 갈등은 건강한가"),
    ]
    add_grpi(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
             layers, highlight=0)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "위에서 아래로 진단하라. 목표·역할이 명확하지 않은데 관계 개선에 "
                "투자하면 증상만 다룬다. 상위 층을 먼저 정렬하면 하위 갈등의 상당 "
                "부분이 함께 해소된다.")
