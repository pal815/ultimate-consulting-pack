"""VRIO framework — resources × four questions decision table with a competitive-implication column.

The canonical resource-based-view tool: each resource (one per row) is run through the four VRIO
questions — Value? / Rarity? / Imitability? / Organization? — answered ✓ / ✗ across the columns. The
first ✗ along a row determines the competitive implication, drawn in a final outcome column that
escalates 경쟁열위 → 경쟁등위 → 일시적 우위 → 지속적 우위 as more questions are passed. Following
data-ink discipline, only the decisive outcome — a 지속적 우위 (sustained advantage) — is highlighted
in Palette.ACCENT; weaker implications stay muted in navy and greys, and the ✗ marks are quiet grey.
Use to land which resources actually confer durable advantage: the eye lands on the teal outcome.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN)

_GLYPH_FONT = "Segoe UI Symbol"   # renderer-stable check / cross marks (cf. comparison_table)

# the four VRIO questions, in order; each answer is ✓ (pass) or ✗ (fail)
# (4th English token shortened "Organization?"→"Organize?" so the header fits on
#  two lines like the others — avoids the "?" orphaning onto a third line)
_QUESTIONS = ["가치성\nValue?", "희소성\nRarity?", "모방가능성\nImitability?", "조직\nOrganize?"]

# competitive implication by how far down the chain a resource passes (index of the first ✗).
# 0 fails Value → 경쟁열위; 1 fails Rarity → 경쟁등위; 2 fails Imitability → 일시적 우위;
# all four pass → 지속적 우위. Only the strongest implication is the highlight (ACCENT).
_IMPLICATIONS = [
    ("경쟁열위", Palette.GREY_400, Palette.WHITE),      # fails Value?
    ("경쟁등위", Palette.GREY_600, Palette.WHITE),      # fails Rarity?
    ("일시적 우위", Palette.NAVY, Palette.WHITE),        # fails Imitability?
    ("일시적 우위", Palette.NAVY, Palette.WHITE),        # value+rarity+imitability pass, org fails
    ("지속적 우위", Palette.ACCENT, Palette.WHITE),      # all four pass — the highlight
]

# Legend ladder (weakest → strongest), derived from _IMPLICATIONS so the swatch colours
# are the SAME objects as the cell fills — a single source of truth, no hand-copied parallel
# list that could drift out of sync with the cells. Deduplicated by label (the two 일시적 우위
# rows collapse to one swatch) while preserving order.
def _legend_ladder():
    names, colors, seen = [], [], set()
    for label, fill, _ in _IMPLICATIONS:
        if label not in seen:
            seen.add(label)
            names.append(label)
            colors.append(fill)
    return names, colors


def _is_yes(v):
    """Recognize a ✓ (True) vs ✗ (False) answer token (cf. comparison_table._is_mark)."""
    if v is True:
        return True
    if v is False:
        return False
    s = str(v).strip().lower()
    if s in ("✓", "o", "y", "yes", "true", "1", "예", "유", "보유"):
        return True
    return False


def _implication(answers):
    """Map a row of four ✓/✗ answers to (label, fill, text_color).

    The competitive implication is decided by the first failed (✗) question:
    Value → 경쟁열위, Rarity → 경쟁등위, Imitability → 일시적 우위, Organization → 일시적 우위,
    none failed → 지속적 우위 (the highlight).
    """
    yes = [_is_yes(a) for a in answers]
    for idx in range(4):
        if idx < len(yes) and not yes[idx]:
            return _IMPLICATIONS[idx]
    return _IMPLICATIONS[4]


def add_vrio(slide, left, top, width, height, resources, answers,
             label_w=None, impl_w=None, header_h=None, gap=Pt(2)):
    """Draw a VRIO decision table inside the (left, top, width, height) box.

    resources: list[str]            (one resource per row, shown down the left edge)
    answers:   list[list]           (answers[r][c]; rows × 4 columns, one per VRIO question).
                                     Each entry is a ✓/✗ token (True/False, "✓"/"✗", "O"/"X",
                                     "예"/"아니오", …). The competitive implication column is
                                     derived automatically from the row's answers.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    nr, nc = len(resources), len(_QUESTIONS)
    label_w = int(label_w) if label_w else int(Inches(2.2))
    impl_w = int(impl_w) if impl_w else int(Inches(1.95))
    header_h = int(header_h) if header_h else int(Inches(0.6))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w - impl_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nc)
    row_h = grid_h // max(1, nr)
    impl_x = grid_x + nc * col_w

    # ── header row: corner label, the four question columns, the implication column ──
    add_text(slide, left + int(Inches(0.04)), top, label_w - int(Inches(0.08)), header_h,
             "자원 · 역량", size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    for j, q in enumerate(_QUESTIONS):
        cx = grid_x + j * col_w
        add_rect(slide, cx + gap, top, col_w - 2 * gap, header_h - gap, fill=Palette.NAVY)
        add_text(slide, cx + gap, top, col_w - 2 * gap, header_h, q, size=10, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # implication header (accent — it carries the conclusion)
    add_rect(slide, impl_x + gap, top, impl_w - 2 * gap, header_h - gap, fill=Palette.ACCENT)
    add_text(slide, impl_x + gap, top, impl_w - 2 * gap, header_h, "경쟁적 함의\nImplication",
             size=10, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── rows: resource label, four ✓/✗ cells, derived implication chip ──
    for i, res in enumerate(resources):
        ry = grid_y + i * row_h
        # zebra band across the question grid + label gutter to anchor the eye
        if i % 2 == 0:
            add_rect(slide, left, ry, label_w + grid_w, row_h, fill=Palette.GREY_100)
        add_text(slide, left + int(Inches(0.1)), ry, label_w - int(Inches(0.16)), row_h,
                 res, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        row = answers[i] if i < len(answers) else []
        for j in range(nc):
            cx = grid_x + j * col_w
            if _is_yes(row[j] if j < len(row) else False):
                add_text(slide, cx, ry, col_w, row_h, "✓", size=15, bold=True,
                         color=Palette.NAVY, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE, font=_GLYPH_FONT)
            else:
                add_text(slide, cx, ry, col_w, row_h, "✗", size=14, bold=True,
                         color=Palette.GREY_400, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE, font=_GLYPH_FONT)
        # implication chip — fill encodes the strength; teal only for 지속적 우위
        label, fill, txt_color = _implication(row)
        chip_h = row_h - 2 * gap
        add_rect(slide, impl_x + gap, ry + gap, impl_w - 2 * gap, chip_h, fill=fill,
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(slide, impl_x + gap, ry + gap, impl_w - 2 * gap, chip_h, label,
                 size=10.5, bold=True, color=txt_color,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── thin white separators over the question grid for a crisp, ruled look ──
    for j in range(1, nc):
        sx = grid_x + j * col_w
        add_rect(slide, sx, grid_y, Pt(0.75), grid_h, fill=Palette.WHITE)
    for i in range(1, nr):
        sy = grid_y + i * row_h
        add_rect(slide, grid_x, sy, grid_w, Pt(0.75), fill=Palette.WHITE)

    # legend reading the implication ladder left→right (weakest → strongest).
    # Pull names+colours straight from _IMPLICATIONS so each swatch is the exact same
    # fill object as the matching cell — guaranteeing the legend and the result chips
    # never disagree on colour. A larger swatch (vs the 10pt default) also keeps the
    # dark-navy 일시적 우위 reading as navy rather than collapsing to near-black at a
    # tiny size, so it matches its (large-area) cell to the eye.
    leg_names, leg_colors = _legend_ladder()
    add_legend(slide, left, top + height + int(Inches(0.12)),
               leg_names, leg_colors, swatch=Pt(13), size=10)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "독점 데이터 자산만이 모방 불가능하며 지속적 경쟁우위를 만든다",
                     kicker="VRIO 프레임워크", source="출처: 예시 데이터 · Barney VRIO")
    resources = ["브랜드 인지도", "최신 생산설비", "독점 데이터 자산"]
    # answers[r] = [Value?, Rarity?, Imitability?, Organization?]  (True=✓, False=✗)
    answers = [
        [True,  False, False, True],    # 가치는 있으나 희소하지 않음 → 경쟁등위
        [True,  True,  False, True],    # 모방 가능 → 일시적 우위
        [True,  True,  True,  True],    # 네 질문 모두 통과 → 지속적 우위
    ]
    add_vrio(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
             resources, answers)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "세 자원 중 독점 데이터 자산만 네 질문을 모두 통과해 지속적 우위를 만든다. "
                "브랜드는 희소성, 생산설비는 모방가능성에서 막힌다. 데이터 자산 보호와 "
                "활용 조직에 투자를 집중하라.")
