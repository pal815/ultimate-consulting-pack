"""PESTEL — six macro-environment factors as labeled blocks (custom shapes).

The classic external-scan framework laid out as a clean 3×2 grid of tiles, one per
factor: Political / Economic / Social / Technological / Environmental / Legal. Each tile
carries an initial badge (P/E/S/T/E/L), the factor name (KO + EN caption), and a short
note. One factor is highlighted in ACCENT (the dominant force); the rest are muted navy/
grey so the "which factor moves the needle" message reads at presentation size. The whole
framework is self-contained autoshapes (no native chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical PESTEL factors: (initial, KO name, EN caption)
_FACTORS = [
    ("P", "정치",   "Political"),
    ("E", "경제",   "Economic"),
    ("S", "사회",   "Social"),
    ("T", "기술",   "Technological"),
    ("E", "환경",   "Environmental"),
    ("L", "법률",   "Legal"),
]


def add_pestel(slide, left, top, width, height, notes, colors=None,
               highlight=None, cols=3, gap=Inches(0.2)):
    """Draw a PESTEL scan inside the (left, top, width, height) box.

    notes: list[str] of length 6 — one short note per factor, in PESTEL order
           (Political, Economic, Social, Technological, Environmental, Legal).
    highlight: 0-based index (0..5) of the factor to draw in ACCENT (the dominant
               force); defaults to 0 (Political). Others are muted navy/grey.
    cols: tiles per row (default 3 → a 3×2 grid).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    notes = list(notes) + [""] * (len(_FACTORS) - len(notes))

    n = len(_FACTORS)
    cols = max(1, int(cols))
    rows = (n + cols - 1) // cols
    hi = 0 if highlight is None else max(0, min(n - 1, int(highlight)))

    # tile geometry: even columns/rows with a gutter between tiles
    tile_w = (width - (cols - 1) * gap) // cols
    tile_h = (height - (rows - 1) * gap) // rows
    head_h = int(min(int(Inches(0.62)), tile_h * 0.32))   # colored header strip
    badge = int(min(head_h - int(Inches(0.12)), int(Inches(0.46))))
    pad = int(Inches(0.12))

    # muted palette for the non-highlight tiles (navy first, then greys)
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400,
             Palette.GREY_600, Palette.NAVY]

    mi = 0
    for i, (initial, ko, en) in enumerate(_FACTORS):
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

        # ── initial badge: white square on the header, letter centered ──
        # All six badge letters use the same dark navy so none washes out on a light
        # header (e.g. the grey Technological tile), regardless of the header colour.
        bx = x + pad
        by = y + (head_h - badge) // 2
        add_rect(slide, bx, by, badge, badge, fill=Palette.WHITE)
        add_text(slide, bx, by, badge, badge, initial, size=15, bold=True,
                 color=Palette.NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # ── factor name (KO) + EN caption, on the header to the right of the badge ──
        # Font is sized so the longest caption ("Technological"/"Environmental") stays
        # on a single line, keeping every header bar the same fixed height (head_h) so
        # the 3×2 grid stays aligned.
        name_x = bx + badge + pad
        name_w = x + tile_w - name_x - pad
        name_tb = add_text(slide, name_x, y, name_w, head_h, f"{ko} · {en}",
                           size=11, bold=True, color=Palette.WHITE,
                           align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        # never wrap: a long caption overflows on one line rather than growing the bar
        name_tb.text_frame.word_wrap = False

        # ── note body: short factor note below the header ──
        note_y = y + head_h + pad
        note_h = tile_h - head_h - 2 * pad
        add_text(slide, x + pad, note_y, tile_w - 2 * pad, note_h, notes[i],
                 size=11, bold=False,
                 color=(Palette.GREY_900 if is_hi else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "AI 규제 강화라는 정치 변수가 사업 환경을 좌우하는 핵심 요인이다",
                     kicker="거시환경 분석 (PESTEL)", source="출처: 예시 데이터 (요인 6개)")
    add_pestel(slide, MARGIN, Inches(2.0), Inches(8.1), Inches(4.6),
               ["AI·데이터 규제 강화, 미·중 기술 패권 갈등 심화",
                "고금리 장기화로 IT 투자 위축, 환율 변동성 확대",
                "MZ세대 중심 구독·경험 소비, 원격근무 정착",
                "생성형 AI 대중화, 클라우드·엣지 컴퓨팅 확산",
                "탄소중립 의무화, ESG 공시 기준 강화",
                "개인정보보호법 개정, 플랫폼 공정거래 규제 신설"],
               highlight=0)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "AI 규제(정치)와 생성형 AI 확산(기술)이 가장 큰 변수다. "
                "규제 대응 체계를 선제적으로 구축하고 AI 역량에 투자하라.")
