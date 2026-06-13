"""Cynefin — four decision domains (+ central Disorder) by cause-and-effect clarity.

Snowden's sense-making framework, NOT a true 2x2: four organic domains arranged
around a small central Disorder. The right column is *ordered* (cause→effect is
knowable) — Clear/Obvious (best practice) and Complicated (good practice, needs
expertise); the left column is *un-ordered* (cause→effect only seen in hindsight) —
Complex (emergent practice) and Chaotic (novel practice). Each domain carries its own
decision heuristic — sense-categorize-respond / sense-analyze-respond /
probe-sense-respond / act-sense-respond — plus sample situations. Complex (where
strategy and innovation live, the act-now domain) is the single ACCENT highlight; the
other three stay muted navy/grey. The whole framework is self-contained autoshapes
(no native chart) so it always renders cleanly.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical domains keyed by grid (col, row), row 0 = top.
#   col 1 = ordered (right), col 0 = un-ordered (left).
#   (ko name, en name, decision heuristic, practice descriptor)
_DOMAINS = {
    (0, 0): ("복잡계", "Complex",     "탐색 → 감지 → 대응", "창발적 실천 (emergent)"),
    (1, 0): ("난해계", "Complicated", "감지 → 분석 → 대응", "우수 실천 (good practice)"),
    (0, 1): ("혼돈계", "Chaotic",     "행동 → 감지 → 대응", "새로운 실천 (novel)"),
    (1, 1): ("단순계", "Clear",       "감지 → 분류 → 대응", "모범 실천 (best practice)"),
}


def _domain(slide, left, top, width, height, ko, en, heuristic, practice,
            items, header_fill, body_fill, accent, is_hi):
    """One Cynefin domain panel: a colored header strip (KO name + EN), the decision
    heuristic and practice descriptor beneath it, then a short list of sample
    situations on a faint body fill."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the four domains read as one clean field
    add_rect(slide, left, top, width, height, fill=body_fill,
             line=(Palette.ACCENT if is_hi else Palette.GREY_200),
             line_w=Pt(1.5 if is_hi else 0.75))

    # ── header strip: KO domain name (large) + EN caption ──
    hdr_h = int(Inches(0.46))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    inset = int(Inches(0.16))
    add_text(slide, left + inset, top, int(width * 0.5), hdr_h, ko,
             size=15, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + int(width * 0.5) - inset, top,
             int(width * 0.5), hdr_h, en,
             size=10.5, bold=False, color=Palette.WHITE,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # ── decision heuristic chip (the canonical sense-respond verb chain) ──
    heur_t = top + hdr_h + int(Inches(0.1))
    heur_h = int(Inches(0.28))
    add_text(slide, left + inset, heur_t, width - 2 * inset, heur_h, heuristic,
             size=11.5, bold=True, color=accent,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # practice descriptor, one notch quieter
    prac_t = heur_t + heur_h
    add_text(slide, left + inset, prac_t, width - 2 * inset, int(Inches(0.24)),
             practice, size=9.5, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: bulleted sample-situation list ──
    body_t = prac_t + int(Inches(0.28))
    body = slide.shapes.add_textbox(left + inset, body_t,
                                    width - 2 * inset,
                                    top + height - body_t - int(Inches(0.08)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, it in enumerate(items):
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
        rb.text = it
        rb.font.size = Pt(10.5)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_cynefin(slide, left, top, width, height, domains=None, highlight="Complex",
                gap=Inches(0.5)):
    """Draw the Cynefin framework inside the (left, top, width, height) box.

    domains: optional dict mapping an EN domain name ("Clear"/"Obvious",
        "Complicated", "Complex", "Chaotic") to its list[str] of sample situations.
        Missing domains render with just their heuristic. Defaults to empty lists.
    highlight: the domain drawn in solid ACCENT (the act-now domain). Accepts an EN
        name; default = "Complex" (where strategy and innovation live). "Obvious" is
        accepted as an alias for "Clear". The other three stay muted navy/grey.
    gap: spacing left between the four panels — the central band that holds Disorder.
        The domains are deliberately *not* flush (this is not a matrix grid).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    domains = domains or {}
    gap = int(gap)

    # ── normalise the highlight to an EN domain name ──
    hi = (highlight or "Complex")
    if hi == "Obvious":
        hi = "Clear"

    def _items(en):
        return domains.get(en) or (domains.get("Obvious") if en == "Clear" else None) or []

    # ── header band naming the un-ordered / ordered split (the real Cynefin axis,
    #    shown as two captions rather than a drawn axis line) ──
    band_h = int(Inches(0.3))
    grid_t = top + band_h
    grid_h = height - band_h
    col_w = (width - gap) // 2
    row_h = (grid_h - gap) // 2

    add_text(slide, left, top, col_w, band_h, "비정형 · 원인-결과 불명확",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + col_w + gap, top, col_w, band_h, "정형 · 원인-결과 명확",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── four domain panels ──
    # The highlighted domain gets solid ACCENT; the rest are muted navy/grey, each on
    # a faint tinted body so the field reads as four organic zones, not a hard grid.
    _muted = {
        "Complicated": Palette.NAVY,
        "Chaotic":     Palette.GREY_900,
        "Clear":       Palette.GREY_600,
        "Complex":     Palette.NAVY,
    }
    for (col, row), (ko, en, heuristic, practice) in _DOMAINS.items():
        is_hi = (en == hi)
        cx = left + col * (col_w + gap)
        cy = grid_t + row * (row_h + gap)
        if is_hi:
            header_fill = Palette.ACCENT
            body_fill = Palette.GREY_100
            accent = Palette.ACCENT
        else:
            header_fill = _muted[en]
            body_fill = Palette.WHITE
            accent = header_fill
        _domain(slide, cx, cy, col_w, row_h, ko, en, heuristic, practice,
                _items(en), header_fill=header_fill, body_fill=body_fill,
                accent=accent, is_hi=is_hi)

    # ── central Disorder: a small rotated square (diamond) straddling the four-way
    #    intersection — the canonical "we don't yet know which domain we are in" core ──
    dis_d = int(min(col_w, row_h) * 0.42)
    dcx = left + col_w + gap // 2
    dcy = grid_t + row_h + gap // 2
    dis = add_rect(slide, dcx - dis_d // 2, dcy - dis_d // 2, dis_d, dis_d,
                   fill=Palette.WHITE, line=Palette.GREY_400, line_w=Pt(1.25))
    dis.rotation = 45
    # label sits upright on top of the diamond
    add_text(slide, dcx - dis_d, dcy - int(Inches(0.13)), dis_d * 2, int(Inches(0.26)),
             "무질서", size=10.5, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "신사업은 정답이 없는 '복잡계' 영역이므로 작게 실험하며 패턴을 찾는 탐색-감지-대응으로 접근하라",
                     kicker="Cynefin 프레임워크", source="출처: 예시 데이터 · 음영 = 핵심 대응 영역")
    add_cynefin(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                domains={
                    "Complex":     ["신규 시장 진입", "파괴적 혁신 대응", "조직 문화 변화"],
                    "Complicated": ["생산 라인 증설", "ERP 시스템 구축", "규제 인증 취득"],
                    "Clear":       ["급여 정산 처리", "표준 발주 프로세스", "정기 점검 업무"],
                    "Chaotic":     ["대형 보안 사고", "공급망 급단절", "긴급 리콜 사태"],
                },
                highlight="Complex")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.7),
                "단순계는 모범 사례를, 난해계는 전문가 분석을 적용하면 된다. "
                "그러나 신사업 같은 복잡계는 정답이 없어 작은 실험으로 패턴을 찾아야 하며, "
                "위기(혼돈계)에서는 먼저 행동해 질서를 회복하는 것이 우선이다.")
