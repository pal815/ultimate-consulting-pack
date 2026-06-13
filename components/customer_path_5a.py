"""5A 고객경로(Kotler) — the modern connected-age customer path (custom shapes).

Kotler's redefinition of the purchase journey for a connected world: customers move
Aware → Appeal → Ask → Act → Advocate. Unlike a classic top-down funnel, the 5A path
reads LEFT→RIGHT as a sequence of stages, and its whole point is the loop-back at the
end — the goal is no longer just the purchase (Act) but turning buyers into ADVOCATES
who feed the next cohort's Awareness. Each stage is a card carrying its A-letter badge,
the Korean + English stage name, and the ONE metric that defines it (label + value);
forward chevrons between cards read as motion down the path, and the stage-to-stage
conversion sits on each connector so a partner reads both "what happens" and "how many
survive" at a glance. Following data-ink discipline the decisive ADVOCATE stage carries
the message in ACCENT (teal) — it is the connected-age payoff that distinguishes 5A from
AIDA/AARRR — while the earlier stages mute to navy/greys. python-pptx has no path
primitive, so each stage is a plain rounded card and each link a small chevron.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The five Kotler 5A stages, left→right: (A-letter, English, default Korean name).
_STAGES = [
    ("A", "Aware",    "인지"),
    ("A", "Appeal",   "호감"),
    ("A", "Ask",      "질문"),
    ("A", "Act",      "행동"),
    ("A", "Advocate", "옹호"),
]


def add_path_5a(slide, left, top, width, height, stages=None, highlight=None,
                gap=Inches(0.42)):
    """Draw the Kotler 5A customer path inside the (left, top, width, height) box.

    stages: list of 5 dicts (Aware→Appeal→Ask→Act→Advocate), each
        {"name": str,          # stage name (Korean); defaults to 인지/호감/질문/행동/옹호
         "en": str,            # optional English label override (default Aware/Appeal/…)
         "metric": str,        # the metric that defines the stage (e.g. "브랜드 인지율")
         "value": int | str,   # the metric value; ints get thous-separated, str shown as-is
         "note": str}          # optional one-line caption under the value
    highlight: index of the one stage filled in ACCENT (the message). Defaults to the LAST
        stage / Advocate — the connected-age goal of the 5A path; the rest mute to
        navy/greys so the eye lands on the advocacy payoff.
    gap: horizontal space between cards, used to seat the forward chevron + conversion %.

    Cards sit on one equal-width row; a chevron in each gap reads as forward motion, and the
    stage-to-stage conversion (this stage's value vs. the prior stage) is annotated above it.
    Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    stages = stages or [dict(zip(("en", "name"), (e, k))) for _, e, k in _STAGES]
    n = max(1, len(stages))
    if highlight is None:
        highlight = n - 1                       # Advocate — the connected-age payoff

    card_w = (width - gap * (n - 1)) // n

    # numeric values drive the stage-to-stage conversion read on the connectors
    vals = []
    for st in stages:
        v = st.get("value", None)
        vals.append(float(v) if isinstance(v, (int, float)) else None)

    # vertical rhythm inside a card: A-badge + EN label band on top (dark), then the
    # Korean name, then a metric block (quiet label + big value) on a light body.
    head_h = int(height * 0.30)                 # dark top band (badge + English label)

    for i, st in enumerate(stages):
        is_key = (i == highlight)
        letter, def_en, def_ko = _STAGES[i] if i < len(_STAGES) else ("A", "", "")
        en = st.get("en", def_en)
        name = st.get("name", def_ko)

        cx = left + i * (card_w + gap)

        # ── card body: light card with a quiet rule; key stage gets a teal frame ──
        body_fill = Palette.GREY_100 if not is_key else Palette.WHITE
        body_line = Palette.ACCENT if is_key else Palette.GREY_200
        add_rect(slide, cx, top, card_w, height, fill=body_fill, line=body_line,
                 line_w=Pt(1.5) if is_key else Pt(1),
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)

        # ── dark top band carries the A-letter badge + the English stage label ────
        head_fill = Palette.ACCENT if is_key else (
            Palette.NAVY if i % 2 == 0 else Palette.GREY_600)
        add_rect(slide, cx, top, card_w, head_h, fill=head_fill,
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)

        bd = int(min(head_h * 0.72, Inches(0.42)))
        bx = cx + int(Pt(8))
        by = int(top + (head_h - bd) / 2)
        # white badge with the dark fill colour for its letter (teal-on-white on key)
        add_rect(slide, bx, by, bd, bd, fill=Palette.WHITE, shape=MSO_SHAPE.OVAL)
        add_text(slide, bx, by, bd, bd, letter, size=14, bold=True,
                 color=head_fill, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # English stage label on the dark band (white type). word_wrap off so multi-
        # syllable labels like "Advocate" stay on one line instead of breaking mid-word.
        # Long labels (e.g. "Advocate", 8 chars) would otherwise overrun the narrow text
        # column and breach the card's right edge — auto-shrink the font and tighten the
        # badge gap + right inset so every label keeps clear room before the border.
        en_gap = int(Pt(4))
        en_inset = int(Pt(10))
        en_size = 9.5 if len(en) >= 8 else 11
        en_x = bx + bd + en_gap
        en_box = add_text(slide, en_x, top,
                          cx + card_w - en_inset - en_x, head_h,
                          en, size=en_size, bold=True, color=Palette.WHITE,
                          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        en_box.text_frame.word_wrap = False

        # ── Korean stage name, just under the dark band ───────────────────────────
        pad = int(Pt(9))
        name_y = top + head_h + int(Inches(0.10))
        name_h = int(Inches(0.34))
        add_text(slide, cx + pad, name_y, card_w - 2 * pad, name_h, name,
                 size=14.5, bold=True,
                 color=Palette.ACCENT if is_key else Palette.INK,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # ── metric block: a quiet label over the big value (the stage's defining KPI) ─
        metric = st.get("metric", "")
        val = st.get("value", "")
        val_txt = f"{val:,}" if isinstance(val, int) else str(val)
        note = st.get("note", "")

        m_y = name_y + name_h + int(Inches(0.06))
        add_text(slide, cx + pad, m_y, card_w - 2 * pad, int(Inches(0.26)), metric,
                 size=10, bold=False, color=Palette.GREY_600,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        add_text(slide, cx + pad, m_y + int(Inches(0.24)), card_w - 2 * pad,
                 int(Inches(0.40)), val_txt, size=19, bold=True,
                 color=Palette.ACCENT if is_key else Palette.INK,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        if note:
            # Seat the note directly under the value block (not pinned to the card
            # bottom) so the card doesn't read as a tall, sparse panel with a big
            # empty band between the value and the caption.
            note_y = m_y + int(Inches(0.24)) + int(Inches(0.42))
            add_text(slide, cx + pad, note_y,
                     card_w - 2 * pad, int(Inches(0.24)), note, size=8.5,
                     color=Palette.GREY_600, align=PP_ALIGN.LEFT,
                     anchor=MSO_ANCHOR.TOP)

        # ── forward chevron in the gap + stage-to-stage conversion above it ───────
        if i < n - 1:
            aw = int(min(gap * 0.62, Inches(0.30)))
            ax = int(cx + card_w + (gap - aw) / 2)
            ay = int(top + head_h / 2 - aw / 2)
            add_rect(slide, ax, ay, aw, aw, fill=Palette.GREY_400,
                     shape=MSO_SHAPE.CHEVRON)
            # conversion = next stage's value / this stage's value (survival to next A)
            if vals[i] and vals[i + 1] is not None:
                conv = 100.0 * vals[i + 1] / vals[i]
                next_key = (i + 1 == highlight)
                add_text(slide, int(cx + card_w - gap * 0.5),
                         int(top + head_h + int(Inches(0.04))),
                         int(gap * 2), int(Inches(0.26)), f"{conv:.0f}%",
                         size=10, bold=True,
                         color=Palette.ACCENT if next_key else Palette.GREY_600,
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── advocacy loop: a faint return arrow from the last stage back to the first,
    # the signature of Kotler's 5A — advocates feed the next cohort's Awareness. ──
    loop_y = int(top + height + Inches(0.14))
    last_cx = left + (n - 1) * (card_w + gap)
    add_rect(slide, left + int(card_w * 0.5), loop_y,
             int(last_cx + card_w * 0.5 - (left + card_w * 0.5)), Pt(1.4),
             fill=Palette.GREY_400)
    # left arrowhead pointing back to Aware (the loop closes the path)
    ah = int(Inches(0.16))
    add_rect(slide, left + int(card_w * 0.5) - int(ah * 0.2),
             int(loop_y - ah / 2 + Pt(0.7)), ah, ah, fill=Palette.GREY_400,
             shape=MSO_SHAPE.LEFT_ARROW)
    add_text(slide, int(last_cx + card_w * 0.5 - Inches(2.4)),
             int(loop_y + Inches(0.04)), Inches(2.4), int(Inches(0.24)),
             "옹호 → 재인지 (입소문 루프)", size=9, bold=False,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "행동까지 도달한 고객을 옹호로 전환해 입소문 루프를 만드는 것이 5A의 핵심이다",
                     kicker="5A 고객경로 (Kotler)", source="출처: 예시 데이터 · 5단계 고객경로")
    # 5단계: 인지 → 호감 → 질문 → 행동 → 옹호, 단계별 전환 지표 (Advocate를 ACCENT로 강조)
    stages = [
        {"en": "Aware",    "name": "인지", "metric": "브랜드 인지", "value": 100000, "note": "도달 고객"},
        {"en": "Appeal",   "name": "호감", "metric": "관심·고려",   "value": 42000,  "note": "브랜드 상기"},
        {"en": "Ask",      "name": "질문", "metric": "탐색·문의",   "value": 19000,  "note": "검색·리뷰"},
        {"en": "Act",      "name": "행동", "metric": "구매 전환",   "value": 8200,   "note": "첫 구매"},
        {"en": "Advocate", "name": "옹호", "metric": "추천·재구매", "value": 3100,   "note": "재구매·추천"},
    ]
    add_path_5a(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages)
    add_legend(slide, MARGIN, Inches(6.7),
               ["옹호 단계 (목표)", "고객경로 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "구매(행동)는 끝이 아니라 통과점이다. 행동 고객의 38%만 옹호로 이어지는 만큼, "
                "추천·재구매 경험을 설계해 옹호가 다음 고객의 인지를 만드는 루프를 키워라.")
