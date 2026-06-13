"""DMAIC (식스시그마) — the Six Sigma improvement cycle as a numbered chevron flow.

The canonical DMAIC view used to structure a Six Sigma / process-improvement project:
five phases read LEFT→RIGHT as an ordered sequence — Define → Measure → Analyze →
Improve → Control. Each phase is an interlocking chevron carrying a number badge, the
Korean + English phase name, and a one-line "what happens here" caption, so a partner
reads both the order of work and the purpose of each step at a glance. Following data-ink
discipline the IMPROVE phase — where the gains are actually realised — carries the message
in ACCENT (teal); the flanking phases mute to navy/greys. A faint key-deliverable strip
runs beneath the chevrons so the tangible output of each phase is unmistakable. python-pptx
has no DMAIC primitive, so the band is built from a leading pentagon + interlocking chevrons.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The five DMAIC phases, left→right: (number, English, default Korean name, default caption).
_PHASES = [
    ("D", "Define",  "정의", "문제·목표·범위 정의"),
    ("M", "Measure", "측정", "현재 성과·데이터 측정"),
    ("A", "Analyze", "분석", "근본원인 분석·검증"),
    ("I", "Improve", "개선", "해결책 도출·실행"),
    ("C", "Control", "관리", "개선효과 유지·표준화"),
]


def add_dmaic(slide, left, top, width, height, phases=None, highlight=3,
              deliverables=None, overlap=Pt(14)):
    """Draw the DMAIC (식스시그마) cycle as a numbered chevron flow inside the box.

    phases: list of 5 dicts (Define→Measure→Analyze→Improve→Control), each
        {"letter": str,   # the phase initial drawn in the badge (D/M/A/I/C)
         "en": str,       # English phase name (default Define/Measure/…)
         "name": str,     # Korean phase name (default 정의/측정/분석/개선/관리)
         "desc": str}     # one-line caption of what the phase does
        Pass None to use the canonical DMAIC defaults.
    highlight: index of the one phase filled in ACCENT (the message). Defaults to 3 /
        Improve — where the gains are realised; the rest mute to navy/greys.
    deliverables: optional list of 5 short strings shown in a faint strip beneath each
        chevron (the key output of that phase). Pass None to omit the strip.
    overlap: how far each chevron tucks under its predecessor (the interlock).

    Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    overlap = int(overlap)
    phases = phases or [dict(zip(("letter", "en", "name", "desc"), p)) for p in _PHASES]
    n = max(1, len(phases))

    # ── vertical carve: a chevron band on top, an optional deliverable strip below ──
    strip_h = int(Inches(0.62)) if deliverables else 0
    strip_gap = int(Inches(0.16)) if deliverables else 0
    band_h = height - strip_h - strip_gap
    strip_top = top + band_h + strip_gap

    # ── chevron geometry: equal slices that interlock by `overlap` ──────────────
    seg_w = (width + overlap * (n - 1)) // n

    # muted phases alternate navy / grey so adjacent non-key chevrons stay distinct
    mut = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
           Palette.NAVY, Palette.GREY_600]

    x = left
    for i, ph in enumerate(phases):
        is_key = (i == highlight)
        d_let, d_en, d_ko, d_desc = _PHASES[i] if i < len(_PHASES) else ("", "", "", "")
        letter = ph.get("letter", d_let)
        en = ph.get("en", d_en)
        name = ph.get("name", d_ko)
        desc = ph.get("desc", d_desc)

        fill = Palette.ACCENT if is_key else mut[i % len(mut)]

        # leading phase is a pentagon (flat back); the rest interlock as chevrons.
        shape = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        sp = slide.shapes.add_shape(shape, x, top, seg_w, band_h)
        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.fill.background()

        # Chevron/pentagon arrow geometry: the head point and (for chevrons) the left
        # V-notch eat HORIZONTAL space. In DrawingML that depth is adj * min(w, h); with
        # this tall band min(w, h) is the slice WIDTH, and the default adj (0.5) makes the
        # notch ~half a slice deep — which dropped the number badge into the white notch
        # and let the right arrowhead clip the name/caption. Pin adj so the notch/point
        # is a known, modest fraction of the slice width, then inset content past it.
        ss = min(seg_w, band_h)                  # the side the arrow depth scales from
        notch = int(seg_w * 0.20)                # target horizontal depth of point / notch
        try:
            sp.adjustments[0] = max(0.0, min(0.5, notch / ss)) if ss else 0.2
        except (IndexError, ValueError):
            pass

        # text content sits clear of the chevron's left notch so the badge lands on the
        # solid body, and clear of the right arrowhead so the name/caption never clip;
        # the leading pentagon has no left notch so it can start near its flat back.
        pad_l = int(Pt(10)) if i == 0 else int(notch + Pt(10))
        pad_r = int(notch + Pt(12)) if i < n - 1 else int(Pt(12))
        tx = x + pad_l
        tw = seg_w - pad_l - pad_r

        tf = sp.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0; tf.margin_right = 0
        tf.margin_top = 0; tf.margin_bottom = 0

        # number badge: a white circle carrying the phase initial in the phase colour,
        # seated on the solid chevron body (past the left notch) at its vertical centre.
        # A thin ring in the phase colour keeps the badge readable even where the body
        # is light, so the numbered-badge motif reads on all five phases.
        badge = int(min(Inches(0.42), band_h * 0.40))
        bx = tx
        by = int(top + (band_h - badge) / 2)
        add_rect(slide, bx, by, badge, badge, fill=Palette.WHITE, line=fill,
                 line_w=Pt(1.25), shape=MSO_SHAPE.OVAL)
        add_text(slide, bx, by, badge, badge, letter, size=15, bold=True,
                 color=fill, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # phase name (Korean, large) + English subtitle, stacked to the right of the badge.
        lx = bx + badge + int(Pt(8))
        lw = tx + tw - lx
        name_box = add_text(slide, lx, int(top + band_h * 0.24), lw, int(band_h * 0.30),
                            name, size=14.5, bold=True, color=Palette.WHITE,
                            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        name_box.text_frame.word_wrap = False
        en_box = add_text(slide, lx, int(top + band_h * 0.54), lw, int(band_h * 0.22),
                          en, size=9.5, bold=False, color=Palette.GREY_200,
                          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        en_box.text_frame.word_wrap = False
        # one-line purpose caption beneath the name. It spans the full body width (from
        # the badge's left, not just the post-badge column) and wraps cleanly to at most
        # two lines inside the chevron body — never reaching the right arrowhead notch.
        if desc:
            cap = add_text(slide, tx, int(top + band_h * 0.66), tw, int(band_h * 0.30),
                           desc, size=8.5, bold=False, color=Palette.GREY_100,
                           align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            cap.text_frame.word_wrap = True

        x += seg_w - overlap

    # ── key-deliverable strip: the tangible output of each phase, aligned beneath ──
    if deliverables:
        x = left
        for i in range(n):
            is_key = (i == highlight)
            # align each tile to the visible (non-overlapped) face of its chevron
            face_l = x + (0 if i == 0 else overlap)
            face_w = seg_w - (overlap if i == 0 else overlap) - (overlap if i < n - 1 else 0)
            face_w = max(int(Inches(0.6)), face_w)
            tile_fill = Palette.GREY_100
            line = Palette.ACCENT if is_key else Palette.GREY_200
            add_rect(slide, face_l, strip_top, face_w, strip_h, fill=tile_fill,
                     line=line, line_w=Pt(1.25) if is_key else Pt(0.75),
                     shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            # accent tick on the key tile's left edge keys it to the highlighted phase
            add_rect(slide, face_l, strip_top, int(Pt(3)), strip_h,
                     fill=Palette.ACCENT if is_key else Palette.GREY_400)
            txt = deliverables[i] if i < len(deliverables) else ""
            add_text(slide, face_l + int(Pt(9)), strip_top, face_w - int(Pt(12)), strip_h,
                     txt, size=9.5, bold=is_key,
                     color=Palette.ACCENT if is_key else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
            x += seg_w - overlap

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "DMAIC 5단계로 불량률을 진단하고 개선 단계에서 핵심 성과를 실현한다",
                     kicker="공정개선 프레임워크 · 식스시그마",
                     source="출처: 예시 데이터 · DMAIC 5단계")
    # 5단계: 정의 → 측정 → 분석 → 개선 → 관리 (개선 단계를 ACCENT로 강조)
    phases = [
        {"letter": "D", "en": "Define",  "name": "정의", "desc": "고객 요구·CTQ·범위 정의"},
        {"letter": "M", "en": "Measure", "name": "측정", "desc": "현재 불량률·공정능력 측정"},
        {"letter": "A", "en": "Analyze", "name": "분석", "desc": "근본원인 가설·검증"},
        {"letter": "I", "en": "Improve", "name": "개선", "desc": "해결책 도출·파일럿 실행"},
        {"letter": "C", "en": "Control", "name": "관리", "desc": "관리도·표준화로 유지"},
    ]
    deliverables = [
        "프로젝트 헌장",
        "공정능력(Cpk)",
        "핵심원인(X)",
        "개선안·파일럿",
        "관리계획서",
    ]
    add_dmaic(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
              phases, highlight=3, deliverables=deliverables)
    add_legend(slide, MARGIN, Inches(6.6),
               ["개선 단계 (핵심)", "DMAIC 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "분석 단계에서 검증된 핵심원인을 개선 단계에서 실제 성과로 전환하는 것이 관건이다. "
                "파일럿으로 효과를 입증한 뒤 관리도로 표준화해 개선효과를 지속시켜라.")
