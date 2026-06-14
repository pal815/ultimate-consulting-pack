"""Innovation Ambition Matrix (Nagji–Tuff) — where to innovate across assets × markets.

A 3x3 ambition grid: products/assets (existing → incremental → new) run left→right and
markets/customers (existing → adjacent → new) run bottom→top. The grid splits into three
diagonal innovation zones — Core (use what you have, serve who you serve), Adjacent (step
out one notch on either axis), and Transformational (new for the world, new markets). Each
zone carries its target ambition allocation (the classic 70 / 20 / 10 of resources). The
Core zone is the broad base, Transformational the high-payoff corner; here Transformational
is the message zone, drawn in solid teal ACCENT while Core/Adjacent recede to navy/grey
(data-ink discipline). The whole framework is self-contained autoshapes (no native chart)
so it always renders cleanly at presentation size.
"""
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, lum, ink_on, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _tint(rgb, amount):
    """Blend `rgb` toward white by `amount` (0..1). amount=0 → unchanged, 1 → white.
    Used to soften the non-anchor cells of the highlight zone so they read as an
    'emphasis region, no data here' wash rather than saturated empty placeholders."""
    return RGBColor(*(round(c + (255 - c) * amount) for c in rgb))


# Zone band, outermost (Core) → innermost (Transformational):
#   (ko name, en caption) — the allocation % is supplied via `zones` so demos can vary it.
_ZONES = [
    ("핵심 혁신", "Core"),
    ("인접 혁신", "Adjacent"),
    ("변혁적 혁신", "Transformational"),
]

# Which (col, row) cells belong to each zone, on a 3x3 grid where
#   col 0..2 = existing / incremental / new asset  (left→right)
#   row 0..2 = new / adjacent / existing market    (top→bottom, so row 2 = existing)
# Zone index = how far the cell steps away from the existing/existing core corner
# (bottom-left). Core = corner cell; Transformational = top-right corner; Adjacent = the
# diagonal band between them.
def _zone_of(col, row):
    step = col + (2 - row)          # 0 at existing/existing corner … 4 at new/new corner
    if step <= 1:
        return 0                    # Core
    if step <= 2:
        return 1                    # Adjacent
    return 2                        # Transformational


def add_innovation_ambition(slide, left, top, width, height, zones=None,
                            highlight=2,
                            x_title="제품 / 자산 →", y_title="시장 / 고객 →",
                            x_labels=("기존", "점진적 변화", "신규"),
                            y_labels=("신규 시장", "인접 시장", "기존 시장")):
    """Draw a Nagji–Tuff Innovation Ambition Matrix inside the (left, top, width, height) box.

    zones: optional list of (ko, en, alloc) for the three innovation zones, ordered
        Core → Adjacent → Transformational. `alloc` is an integer percent of the ambition
        budget (the canonical 70 / 20 / 10). Defaults to the standard 70/20/10 split.
    highlight: zone index drawn in solid ACCENT (the message zone); the rest mute to
        navy/grey. Default = 2 (Transformational).
    x_labels: asset tick captions, left→right (existing → new).
    y_labels: market tick captions, top→bottom (new market on top → existing market).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    if zones is None:
        zones = [(ko, en, alloc) for (ko, en), alloc
                 in zip(_ZONES, (70, 20, 10))]

    # zone visual styling: one teal ACCENT for the message zone, navy/grey for the rest.
    # Core (broad base) reads quietest; Transformational (corner) carries the contrast.
    muted = [Palette.GREY_100, Palette.GREY_200, Palette.NAVY]
    text_on = [Palette.INK, Palette.INK, Palette.WHITE]      # ink on light, white on dark

    def zone_fill(i):
        return Palette.ACCENT if i == highlight else muted[i % len(muted)]

    def zone_text(i):
        if i == highlight:
            return Palette.WHITE
        return text_on[i % len(text_on)]

    # ── plot frame: gutters for the rotated Y title, Y ticks, X title + X ticks ──
    pad_l = int(Inches(0.34))      # Y-axis title (rotated)
    pad_yt = int(Inches(0.98))     # Y tick captions (market levels)
    pad_b = int(Inches(0.34))      # X-axis title
    pad_xt = int(Inches(0.30))     # X tick captions (asset levels)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 3
    row_h = ph // 3

    # anchor cells: each zone's label/number lives on exactly one representative cell
    # (Core = bottom-left, Adjacent = centre, Transf = top-right). The other cells of a
    # zone carry the same fill family but no data.
    anchor = {0: (0, 2), 1: (1, 1), 2: (2, 0)}

    # The highlight (message) zone spans several cells but only its anchor carries the
    # allocation number; the others would otherwise be saturated ACCENT with no label,
    # reading as empty placeholders (QA defect). So the anchor stays full-strength ACCENT
    # and the rest of the highlight zone is washed to a light tint of the same hue — same
    # colour identity, but unmistakably a "data-free emphasis region", not a missing label.
    hi_anchor = anchor[highlight]
    accent_wash = _tint(Palette.ACCENT, 0.78)        # ≈ light teal wash, well above 0.52 lum

    def cell_fill(col, row, zi):
        if zi == highlight and (col, row) != hi_anchor:
            return accent_wash
        return zone_fill(zi)

    # ── 3x3 cells: every cell is tinted by its zone; the message zone's anchor is solid
    #    teal, its companion cells a light teal wash (emphasis region, no data) ──
    for col in (0, 1, 2):
        for row in (0, 1, 2):
            zi = _zone_of(col, row)
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 2 else col_w
            ch = (pb - cy) if row == 2 else row_h
            add_rect(slide, cx, cy, cw, ch, fill=cell_fill(col, row, zi),
                     line=Palette.WHITE, line_w=Pt(2))

    # ── zone labels: one name+allocation chip per zone, centred on its anchor cell ──
    for zi, (ko, en, alloc) in enumerate(zones):
        col, row = anchor[zi]
        cx = pl + col * col_w
        cy = pt + row * row_h
        is_hi = (zi == highlight)
        tcol = zone_text(zi)
        inset = int(Inches(0.10))
        tw = col_w - 2 * inset
        # zone name (KO bold) + EN caption, stacked above the big allocation number
        add_text(slide, cx + inset, cy + int(Inches(0.16)), tw, int(Inches(0.30)),
                 ko, size=13.5, bold=True, color=tcol,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        add_text(slide, cx + inset, cy + int(Inches(0.46)), tw, int(Inches(0.22)),
                 en, size=9.5, bold=False,
                 color=(Palette.WHITE if is_hi else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        # the headline ambition allocation, big and centred in the anchor cell.
        # Number block is raised into a tighter box and the "투자 배분" caption is
        # pinned to the cell floor so the two text bands never overlap (row_h≈1.22in).
        add_text(slide, cx + inset, cy + int(Inches(0.56)), tw, int(Inches(0.40)),
                 "{}%".format(alloc), size=30, bold=True, color=tcol,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, cx + inset, cy + ch - int(Inches(0.20)), tw, int(Inches(0.18)),
                 "투자 배분", size=9, bold=False,
                 color=(Palette.WHITE if is_hi else Palette.GREY_600),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── frame outline over the cells (covers the inner seams cleanly) ────────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))

    # ── X tick captions (asset: existing → incremental → new) below the grid ─────
    for col, cap in enumerate(x_labels):
        add_text(slide, pl + col * col_w, pb + int(Inches(0.02)), col_w,
                 pad_xt, cap, size=10.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── Y tick captions (new market on top, existing at the bottom) ──────────────
    for row, cap in enumerate(y_labels):
        add_text(slide, left + pad_l, pt + row * row_h,
                 pad_yt - int(Inches(0.06)), row_h, cap, size=10.5, bold=True,
                 color=Palette.GREY_900, align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)

    # ── axis titles: Y rotated up the far-left gutter, X along the bottom ─────────
    if y_title:
        bw, bh = ph, int(Inches(0.4))
        bx = left + int(pad_l / 2) - int(bw / 2)
        by = pt + int(ph / 2) - int(bh / 2)
        yt = add_text(slide, bx, by, bw, bh, y_title, size=11, bold=True,
                      color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        yt.text_frame.word_wrap = False          # keep "시장 / 고객 →" on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.26)),
                 x_title, size=11, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "핵심 혁신에 자원의 70%를 묶어 두면서도, 변혁적 혁신에 10%를 선제 투자해 미래 성장을 준비해야 한다",
                     kicker="혁신 야망 매트릭스", source="출처: 예시 데이터 · Nagji & Tuff, 투자 배분 70/20/10")
    add_innovation_ambition(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                            zones=[("핵심 혁신",   "Core",             70),
                                   ("인접 혁신",   "Adjacent",         20),
                                   ("변혁적 혁신", "Transformational", 10)],
                            highlight=2)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.5),
                "핵심(70%)은 안정적 현금흐름을 지키고 인접(20%)은 성장을 잇는다. "
                "수익률이 가장 높은 변혁적 혁신(10%)에 지금 씨앗 투자를 시작해 다음 곡선을 준비하라.")
