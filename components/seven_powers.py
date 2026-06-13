"""7 Powers (Hamilton Helmer) — the seven sources of durable competitive advantage.

Helmer's framework names the only seven "Powers" that can sustain differential returns:
Scale Economies, Network Economies, Counter-Positioning, Switching Costs, Branding,
Cornered Resource, Process Power. Here they are laid out as a clean 4×2 grid of tiles —
one per Power — anchored by a ACCENT "7 Powers" hero tile so the grid reads as one
framework rather than seven loose boxes. Each tile carries a numbered badge, the Power
name (KO + EN caption) and a one-line note. The hero tile is the single teal highlight;
the seven Power tiles are muted navy/grey (data-ink discipline). All self-contained
autoshapes (no native chart) so it always renders cleanly inside its box.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical 7 Powers: (number, KO name, EN caption)
_POWERS = [
    ("1", "규모의 경제",  "Scale Economies"),
    ("2", "네트워크 효과", "Network Economies"),
    ("3", "역포지셔닝",   "Counter-Positioning"),
    ("4", "전환비용",     "Switching Costs"),
    ("5", "브랜딩",       "Branding"),
    ("6", "독점 자원",    "Cornered Resource"),
    ("7", "프로세스 파워", "Process Power"),
]


def add_seven_powers(slide, left, top, width, height, notes, colors=None,
                     highlight=None, cols=4, gap=Inches(0.18)):
    """Draw the 7 Powers framework inside the (left, top, width, height) box.

    notes: list[str] of length 7 — one short note per Power, in canonical order
           (Scale Economies, Network Economies, Counter-Positioning, Switching
           Costs, Branding, Cornered Resource, Process Power).
    highlight: 0-based index (0..6) of the Power to draw in ACCENT (the one that
               carries the strategy); defaults to 0 (Scale Economies). Others are
               muted navy/grey. The 8th grid cell is an ACCENT "7 Powers" hero tile.
    cols: tiles per row (default 4 → a 4×2 grid with a hero tile in the last cell).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    notes = list(notes) + [""] * (len(_POWERS) - len(notes))

    n = len(_POWERS)
    cols = max(1, int(cols))
    # one extra cell for the hero/anchor tile so the grid is complete (4×2 = 8)
    rows = (n + 1 + cols - 1) // cols
    hi = 0 if highlight is None else max(0, min(n - 1, int(highlight)))

    # tile geometry: even columns/rows with a gutter between tiles
    tile_w = (width - (cols - 1) * gap) // cols
    tile_h = (height - (rows - 1) * gap) // rows
    # header is a touch taller than PESTEL's because each Power name carries a two-line
    # KO + EN label (the EN captions are long, e.g. "Counter-Positioning") that we stack
    # rather than overflow, so every caption stays fully readable at the same head height.
    head_h = int(min(int(Inches(0.72)), tile_h * 0.40))   # colored header strip
    badge = int(min(head_h - int(Inches(0.20)), int(Inches(0.40))))
    pad = int(Inches(0.11))

    # muted palette for the non-highlight Power tiles — alternate NAVY and GREY_600
    # only. Both host WHITE header text well above WCAG (navy 16.5:1, GREY_600 5.05:1);
    # the lighter GREY_400 (2.25:1) is intentionally excluded so no header washes out.
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY,
             Palette.GREY_600, Palette.NAVY, Palette.GREY_600]

    mi = 0
    for i, (num, ko, en) in enumerate(_POWERS):
        r, c = divmod(i, cols)
        x = left + c * (tile_w + gap)
        y = top + r * (tile_h + gap)
        is_hi = (i == hi)
        head = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1

        # ── tile body: light fill, hairline border (accent border when highlighted) ──
        body_fill = Palette.GREY_100 if is_hi else Palette.WHITE
        add_rect(slide, x, y, tile_w, tile_h, fill=body_fill,
                 line=(Palette.ACCENT if is_hi else Palette.GREY_200),
                 line_w=Pt(1.25) if is_hi else Pt(0.75))

        # ── colored header strip ──
        add_rect(slide, x, y, tile_w, head_h, fill=head)

        # ── number badge: white square on the header, digit centered ──
        # All seven badge digits use the same dark navy so none washes out on a light
        # header (e.g. the grey tiles), regardless of the header colour.
        bx = x + pad
        by = y + (head_h - badge) // 2
        add_rect(slide, bx, by, badge, badge, fill=Palette.WHITE)
        add_text(slide, bx, by, badge, badge, num, size=13, bold=True,
                 color=Palette.NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # ── Power name (KO) over EN caption, on the header to the right of the badge ──
        # Stacked on two lines (KO bold, EN smaller) so even the longest captions
        # ("Counter-Positioning", "Network Economies") fit fully inside the narrow tile
        # without overflowing; the header height is fixed so the 4×2 grid stays aligned.
        name_x = bx + badge + pad
        name_w = x + tile_w - name_x - pad
        add_text(slide, name_x, y, name_w, head_h, ko, size=10.5, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, name_x, y + head_h // 2, name_w, head_h // 2, en,
                 size=8, bold=False, color=Palette.WHITE,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

        # ── note body: short Power note below the header ──
        note_y = y + head_h + pad
        note_h = tile_h - head_h - 2 * pad
        add_text(slide, x + pad, note_y, tile_w - 2 * pad, note_h, notes[i],
                 size=10, bold=False,
                 color=(Palette.GREY_900 if is_hi else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── hero/anchor tile: fills the 8th cell so the 4×2 grid is complete. This is the
    # single ACCENT block that names the framework and ties the seven tiles together. ──
    r, c = divmod(n, cols)
    hx = left + c * (tile_w + gap)
    hy = top + r * (tile_h + gap)
    add_rect(slide, hx, hy, tile_w, tile_h, fill=Palette.ACCENT)
    add_text(slide, hx + pad, hy + pad, tile_w - 2 * pad, head_h, "7 POWERS",
             size=14, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, hx + pad, hy + head_h + pad, tile_w - 2 * pad,
             tile_h - head_h - 2 * pad,
             "지속 가능한 경쟁우위의 7가지 원천\n— Hamilton Helmer",
             size=9.5, bold=False, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "네트워크 효과를 핵심 파워로 키워야 지속 가능한 경쟁우위를 확보한다",
                     kicker="경쟁우위 분석 (7 Powers)", source="출처: 예시 데이터 · 파워 7개")
    add_seven_powers(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.6),
                     ["생산량 증가로 단위원가 하락, 후발주자 추격 어려움",
                      "사용자가 늘수록 가치 상승, 양면 플랫폼 선순환 형성",
                      "기존 강자가 모방 시 자기잠식 부담, 반격 지연 유도",
                      "데이터·워크플로 종속으로 이탈 시 비용·위험 발생",
                      "신뢰·프리미엄 인식으로 가격결정력과 재구매 확보",
                      "희소 핵심 자원(특허·독점 계약)에 대한 우선 접근권",
                      "장기간 누적된 운영 노하우, 단기간 복제 불가"],
                     highlight=1)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "현재 우위는 규모·전환비용에 기대고 있으나 모방 가능하다. "
                "양면 네트워크 효과를 선점해 후발주자가 넘기 힘든 해자를 구축하라.")
