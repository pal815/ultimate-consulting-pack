"""Belbin Team Roles — the nine roles grouped into three behavioural categories.

Belbin's premise: a high-performing team needs a balance across nine distinct team-role
contributions, which cluster into three families — Action-oriented, People-oriented, and
Thinking-oriented. Here the framework reads as three labeled columns (one per category),
each carrying a colored category header above its three role cards; every card shows the
Korean role name, its English caption, and a one-line contribution. One category is the
ACCENT highlight (the family the team most needs to strengthen); the other two recede to
muted navy/grey so the "which family is the gap" message reads at presentation size. The
whole framework is self-contained autoshapes (no native chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical Belbin structure: three categories, each with three roles.
# Each category is (KO category name, EN caption, [ (KO role, EN role, contribution) x3 ]).
_CATEGORIES = [
    ("행동 지향", "Action-oriented", [
        ("추진자",   "Shaper",              "압박 속에서도 추진력 제공"),
        ("실행자",   "Implementer",         "전략을 실행 계획으로 전환"),
        ("완결자",   "Completer-Finisher",  "오류 점검·마감 품질 확보"),
    ]),
    ("관계 지향", "People-oriented", [
        ("조정자",   "Coordinator",         "목표 정렬·역할 위임"),
        ("협력자",   "Teamworker",          "갈등 완화·협업 촉진"),
        ("탐색자",   "Resource Investigator","외부 자원·기회 발굴"),
    ]),
    ("사고 지향", "Thinking-oriented", [
        ("창조자",   "Plant",               "창의적 아이디어 창출"),
        ("분석자",   "Monitor Evaluator",   "냉정한 평가·의사결정"),
        ("전문가",   "Specialist",          "전문 지식·기술 제공"),
    ]),
]


def _role_card(slide, x, y, w, h, ko, en, desc, accent, light):
    """One role card: a thin accent left bar, the KO role name (bold) over its EN caption,
    and a one-line contribution below. `accent` colours the left bar + role name so the
    card visually belongs to its category column."""
    x, y, w, h = int(x), int(y), int(w), int(h)
    add_rect(slide, x, y, w, h, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))
    # category-colored left bar ties the card to its column header
    bar_w = int(Pt(3.2))
    add_rect(slide, x, y, bar_w, h, fill=accent)

    pad = int(Inches(0.12))
    tx = x + bar_w + pad
    tw = w - bar_w - 2 * pad
    # Stack role name (KO·EN, bold) over the one-line contribution as one centered block.
    # The name band is bottom-anchored and the descriptor top-anchored just beneath it, with
    # a small gap, so the two lines never collide regardless of card height.
    name_h = int(h * 0.40)
    desc_h = int(h * 0.34)
    blk_h = name_h + desc_h
    by = y + (h - blk_h) // 2
    nm = add_text(slide, tx, by, tw, name_h, f"{ko} · {en}",
                  size=11, bold=True, color=accent,
                  align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
    nm.text_frame.word_wrap = False
    add_text(slide, tx, by + name_h + int(Inches(0.03)), tw, desc_h, desc,
             size=9.5, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)


def add_belbin_roles(slide, left, top, width, height, categories=None,
                     colors=None, highlight=0, gap=Inches(0.22)):
    """Draw the Belbin Team Roles framework inside the (left, top, width, height) box.

    categories: list of (ko_name, en_caption, roles) of length 3 — the three behavioural
        families. `roles` is a list of (ko_role, en_role, contribution); the canonical set
        has three roles per family. Defaults to the canonical nine Belbin roles grouped as
        Action-oriented / People-oriented / Thinking-oriented.
    highlight: 0-based index (0..2) of the category drawn in ACCENT (the family the team
        most needs); the other two mute to navy/grey so the highlighted column reads as the
        single message. Defaults to 0.
    gap: horizontal gutter between the three columns.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    cats = list(categories) if categories else list(_CATEGORIES)
    gap = int(gap)

    n = len(cats)
    hi = 0 if highlight is None else max(0, min(n - 1, int(highlight)))

    # muted header fills for the non-highlight columns (navy first, then a mid-grey) so the
    # two recede together yet read apart, leaving teal as the sole accent.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400]

    col_w = (width - (n - 1) * gap) // n
    head_h = int(Inches(0.66))
    card_gap = int(Inches(0.14))

    mi = 0
    for c, (ko, en, roles) in enumerate(cats):
        x = left + c * (col_w + gap)
        is_hi = (c == hi)
        head = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1

        # ── category header: colored strip with KO name (bold) over EN caption ──
        add_rect(slide, x, top, col_w, head_h, fill=head)
        add_text(slide, x, top + int(Inches(0.08)), col_w, int(head_h * 0.52), ko,
                 size=13, bold=True, color=Palette.WHITE,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, x, top + int(head_h * 0.56), col_w, int(head_h * 0.40), en,
                 size=9.5, bold=False, color=Palette.GREY_100,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

        # ── role cards stacked beneath the header ──
        # the highlighted column's cards take the ACCENT; the rest take their muted header
        # colour so each card reads with its own column.
        card_accent = head
        cards_top = top + head_h + card_gap
        nr = len(roles)
        avail = height - head_h - card_gap
        card_h = (avail - (nr - 1) * card_gap) // nr if nr else avail
        for r, (rko, ren, desc) in enumerate(roles):
            cy = cards_top + r * (card_h + card_gap)
            _role_card(slide, x, cy, col_w, card_h, rko, ren, desc,
                       accent=card_accent, light=is_hi)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "우리 팀은 행동 지향 역할이 부족해 실행력 보강이 가장 시급하다",
                     kicker="벨빈 팀 역할", source="출처: 예시 데이터 · 3개 유형 9개 역할")
    add_belbin_roles(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     [("행동 지향", "Action-oriented", [
                          ("추진자",   "Shaper",               "압박 속에서도 추진력 제공"),
                          ("실행자",   "Implementer",          "전략을 실행 계획으로 전환"),
                          ("완결자",   "Completer-Finisher",   "오류 점검·마감 품질 확보"),
                      ]),
                      ("관계 지향", "People-oriented", [
                          ("조정자",   "Coordinator",          "목표 정렬·역할 위임"),
                          ("협력자",   "Teamworker",           "갈등 완화·협업 촉진"),
                          ("탐색자",   "Resource Investigator","외부 자원·기회 발굴"),
                      ]),
                      ("사고 지향", "Thinking-oriented", [
                          ("창조자",   "Plant",                "창의적 아이디어 창출"),
                          ("분석자",   "Monitor Evaluator",    "냉정한 평가·의사결정"),
                          ("전문가",   "Specialist",           "전문 지식·기술 제공"),
                      ])],
                     highlight=0)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "아이디어와 분석(사고형)은 충분하나 추진·실행 역할이 비어 있다. "
                "추진자·실행자 성향의 인력을 보강해 팀의 실행력 균형을 맞춰라.")
