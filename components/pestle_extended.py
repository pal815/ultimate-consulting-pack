"""STEEPLE — seven macro-environment factors as labeled blocks (custom shapes).

STEEPLE extends the classic PESTEL external scan with a seventh factor, Ethics, to force
an explicit read on the moral/societal-license dimension alongside the usual six. It is
laid out as a clean row of seven tiles, one per factor: Social / Technological / Economic /
Environmental / Political / Legal / Ethical. Each tile carries an initial badge (S/T/E/E/
P/L/E), the factor name (KO + EN caption), and a short note. One factor — Ethical, the
extension that distinguishes STEEPLE from PESTEL — is highlighted in ACCENT (teal); the
rest are muted navy/grey so the "which factor moves the needle" message reads at
presentation size. The whole framework is self-contained autoshapes (no native chart) so
it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical STEEPLE factors: (initial, KO name, EN caption). PESTEL + Ethics, in the
# conventional STEEPLE spelling order (Social, Technological, Economic, Environmental,
# Political, Legal, Ethical).
_FACTORS = [
    ("S", "사회",   "Social"),
    ("T", "기술",   "Technological"),
    ("E", "경제",   "Economic"),
    ("E", "환경",   "Environmental"),
    ("P", "정치",   "Political"),
    ("L", "법률",   "Legal"),
    ("E", "윤리",   "Ethical"),
]


def add_steeple(slide, left, top, width, height, notes, colors=None,
                highlight=6, cols=7, gap=Inches(0.16)):
    """Draw a STEEPLE scan inside the (left, top, width, height) box.

    notes: list[str] of length 7 — one short note per factor, in STEEPLE order
           (Social, Technological, Economic, Environmental, Political, Legal, Ethical).
    highlight: 0-based index (0..6) of the factor to draw in ACCENT; defaults to 6
               (Ethical — the factor that extends PESTEL into STEEPLE). Others are
               muted navy/grey.
    cols: tiles per row (default 7 → a single row of seven factor blocks).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)
    notes = list(notes) + [""] * (len(_FACTORS) - len(notes))

    n = len(_FACTORS)
    cols = max(1, int(cols))
    rows = (n + cols - 1) // cols
    hi = 6 if highlight is None else max(0, min(n - 1, int(highlight)))

    # When n isn't a multiple of cols, the final row is short (e.g. 7 over 4 cols → 4+3).
    # Left-packing it leaves an empty trailing cell, so the last tile reads like a corner
    # emphasis and the grid looks lopsided. Center the short last row instead so the block
    # stays symmetric and the highlighted factor never lands as an orphan in a corner.
    last_row = rows - 1
    last_count = n - last_row * cols          # tiles in the final row (== cols if exact)

    # tile geometry: even columns/rows with a gutter between tiles
    tile_w = (width - (cols - 1) * gap) // cols
    tile_h = (height - (rows - 1) * gap) // rows
    # half-cell indent that centers a short final row under the full rows above it
    last_row_off = ((cols - last_count) * (tile_w + gap)) // 2
    head_h = int(min(int(Inches(0.58)), tile_h * 0.26))   # colored header strip
    badge = int(min(head_h - int(Inches(0.10)), int(Inches(0.42))))
    pad = int(Inches(0.10))

    # muted palette for the non-highlight tiles (navy first, then greys)
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400,
             Palette.GREY_600, Palette.NAVY, Palette.GREY_400]

    mi = 0
    for i, (initial, ko, en) in enumerate(_FACTORS):
        r, c = divmod(i, cols)
        row_off = last_row_off if r == last_row else 0
        x = left + row_off + c * (tile_w + gap)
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
        # All seven badge letters use the same dark navy so none washes out on a light
        # header (e.g. the grey tiles), regardless of the header colour.
        bx = x + pad
        by = y + (head_h - badge) // 2
        add_rect(slide, bx, by, badge, badge, fill=Palette.WHITE)
        add_text(slide, bx, by, badge, badge, initial, size=14, bold=True,
                 color=Palette.NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # ── factor name (KO) on the header to the right of the badge ──
        # In a single-row layout the tiles are narrow, so the KO name rides the header
        # bar next to the badge and the EN caption drops to the body below.
        name_x = bx + badge + pad
        name_w = x + tile_w - name_x - pad
        name_tb = add_text(slide, name_x, y, name_w, head_h, ko,
                           size=11, bold=True, color=Palette.WHITE,
                           align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        # never wrap: a long caption overflows on one line rather than growing the bar
        name_tb.text_frame.word_wrap = False

        # ── EN caption + note body, below the header ──
        body_y = y + head_h + pad
        body_h = tile_h - head_h - 2 * pad
        cap_tb = add_text(slide, x + pad, body_y, tile_w - 2 * pad, int(Inches(0.22)),
                          en.upper(), size=8, bold=True,
                          color=(Palette.ACCENT if is_hi else Palette.GREY_600),
                          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        # wrap inside the tile rather than overflowing the border: the wider two-row
        # tiles keep every caption on one line, but allowing a wrap guards the longest
        # EN captions (TECHNOLOGICAL / ENVIRONMENTAL) from ever clipping the tile edge.
        cap_tb.text_frame.word_wrap = True
        note_y = body_y + int(Inches(0.24))
        add_text(slide, x + pad, note_y, tile_w - 2 * pad, body_h - int(Inches(0.24)),
                 notes[i], size=10, bold=False,
                 color=(Palette.GREY_900 if is_hi else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "윤리(Ethical) 리스크가 PESTEL을 넘어 사업 지속가능성을 좌우하는 새 변수로 부상한다",
                     kicker="거시환경 분석 (STEEPLE)", source="출처: 예시 데이터 (요인 7개)")
    # Two-row 4+3 layout: wider tiles give the EN captions room (no border clip) and
    # let the KO notes wrap to two clean lines without mid-word breaks. Height is sized
    # to the content (~2-3 lines/tile) so there is no large empty band below the tiles.
    add_steeple(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(2.9),
                ["MZ세대 가치소비 확산, 1인 가구 증가",
                 "생성형 AI 대중화, 자동화 가속",
                 "고금리 장기화, 환율 변동성 확대",
                 "탄소중립 의무화, ESG 공시 강화",
                 "AI·플랫폼 규제 강화, 보호무역 확대",
                 "개인정보보호법 개정, 공정거래 규제",
                 "AI 윤리·데이터 편향 책임, 공급망 인권"],
                highlight=6, cols=4)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.6),
                "AI 윤리·데이터 편향·공급망 인권 등 윤리 변수가 규제·평판 리스크로 직결된다. "
                "PESTEL 6대 요인에 윤리 점검을 더한 STEEPLE로 사회적 신뢰를 선제 관리하라.")
