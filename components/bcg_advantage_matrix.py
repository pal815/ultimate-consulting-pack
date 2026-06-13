"""BCG Advantage Matrix — four competitive environments on two strategic axes.

The classic BCG framing of *where* a business can win: a 2x2 plot crossing the
NUMBER OF APPROACHES to advantage (few vs many) against the SIZE OF THE potential
ADVANTAGE (small vs large). The crossing yields four environment archetypes —
Volume, Stalemate, Fragmented, Specialised — each a tile with a name, a one-line
descriptor, and an example. One environment is highlighted in ACCENT (the target
to play for); the rest are muted navy/grey. The whole framework is self-contained
autoshapes (no native chart) so it always renders cleanly.

Canonical quadrant map (X = number of approaches →, Y = size of advantage ↑):
    Few + Large  = Volume (규모형)        Many + Large = Specialised (특화형)
    Few + Small  = Stalemate (교착형)     Many + Small = Fragmented (분산형)
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_bcg_advantage_matrix(slide, left, top, width, height, environments=None,
                             x_title="우위를 확보하는 접근법의 수",
                             y_title="확보 가능한 우위의 크기",
                             highlight=None):
    """Draw the BCG Advantage Matrix inside the (left, top, width, height) box.

    environments: list of 4 dicts, ordered [Volume, Stalemate, Fragmented, Specialised]
        i.e. [BL, TL, BR, TR] in plot terms. Each dict:
            {"name": str, "desc": str, "example": str}
        Defaults to the canonical four environments with Korean labels.
    x_title / y_title: axis captions (X = number of approaches, Y = size of advantage).
    highlight: name of the environment tile to draw in ACCENT (others muted).
               Defaults to "특화형" (Specialised) — the play-to-win environment.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)

    # ── canonical four environments (plot order: BL, TL, BR, TR) ──
    if environments is None:
        environments = [
            {"name": "규모형",   "desc": "소수의 길 · 큰 우위",   "example": "예: 대형 항공기"},
            {"name": "교착형",   "desc": "소수의 길 · 작은 우위", "example": "예: 종이·철강"},
            {"name": "분산형",   "desc": "다수의 길 · 작은 우위", "example": "예: 음식점"},
            {"name": "특화형",   "desc": "다수의 길 · 큰 우위",   "example": "예: 명품·제약"},
        ]
    env_bl, env_tl, env_br, env_tr = (environments + [{}, {}, {}, {}])[:4]
    if highlight is None:
        highlight = "특화형"

    # ── reserve gutters for the axis labels + their arrow rails, leaving a
    #    square-ish plot area. Gutters are split into two lanes: the outer lane
    #    holds the axis title, the inner lane (next to the plot) holds the grey
    #    direction arrow so the rail clears the tile cards and reads cleanly. ──
    pad_l = int(Inches(0.62))          # left gutter: rotated Y-title + Y arrow rail
    pad_b = int(Inches(0.58))          # bottom gutter: X-title + X arrow rail
    plot_l = left + pad_l
    plot_t = top
    plot_w = width - pad_l
    plot_h = height - pad_b
    plot_r = plot_l + plot_w
    plot_b = plot_t + plot_h
    xmid = plot_l + plot_w // 2
    ymid = plot_t + plot_h // 2
    cell_w = plot_w // 2
    cell_h = plot_h // 2
    gap = int(Inches(0.05))            # hairline gutter between tiles

    # ── tile placements: (col, row, env) where row 0 = top ──
    # col 0 = few approaches (left), col 1 = many approaches (right)
    # row 0 = large advantage (top),  row 1 = small advantage (bottom)
    tiles = [
        (0, 0, env_bl),   # TL on screen = Few + Large = Volume (규모형)
        (1, 0, env_tr),   # TR = Many + Large = Specialised (특화형)
        (0, 1, env_tl),   # BL = Few + Small = Stalemate (교착형)
        (1, 1, env_br),   # BR = Many + Small = Fragmented (분산형)
    ]

    for col, row, env in tiles:
        # tile box, pulled in by the hairline gutter on its inner edges so the
        # dividing cross shows through between the four cards
        tx = plot_l + col * cell_w
        ty = plot_t + row * cell_h
        tw = cell_w - gap
        th = cell_h - gap
        if col == 1:
            tx += gap
        if row == 1:
            ty += gap

        name = env.get("name", "")
        is_hi = (name == highlight)
        # every non-highlight tile is a light card; the play-to-win tile is teal
        fill = Palette.ACCENT if is_hi else Palette.GREY_100
        line = Palette.ACCENT if is_hi else Palette.GREY_200
        add_rect(slide, tx, ty, tw, th, fill=fill, line=line, line_w=Pt(1.0))

        txt_col = Palette.WHITE if is_hi else Palette.NAVY
        sub_col = Palette.WHITE if is_hi else Palette.GREY_600
        ex_col = Palette.WHITE if is_hi else Palette.GREY_600
        inset = int(Inches(0.16))
        # environment name (bold, top of tile)
        add_text(slide, tx + inset, ty + inset, tw - 2 * inset, int(Inches(0.34)),
                 name, size=14, bold=True, color=txt_col,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        # one-line descriptor
        add_text(slide, tx + inset, ty + inset + int(Inches(0.36)), tw - 2 * inset,
                 int(Inches(0.30)), env.get("desc", ""), size=10.5, bold=False,
                 color=sub_col, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        # example, anchored at the tile foot
        add_text(slide, tx + inset, ty + th - int(Inches(0.32)), tw - 2 * inset,
                 int(Inches(0.26)), env.get("example", ""), size=10, bold=False,
                 color=ex_col, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)

    # ── center divider cross (sits in the hairline gutter) ──
    add_rect(slide, xmid - int(Pt(0.6)), plot_t, int(Pt(1.2)), plot_h, fill=Palette.GREY_400)
    add_rect(slide, plot_l, ymid - int(Pt(0.6)), plot_w, int(Pt(1.2)), fill=Palette.GREY_400)

    # ── axis arrows: X along the bottom (→), Y up the left side (↑) ──
    # Placed in the INNER lane of each gutter (a few px outside the plot) so the
    # rails sit on the white canvas and clear the tile borders instead of hiding
    # behind them. The arrow shaft is thin; the head gives the direction.
    ax_th = int(Inches(0.13))          # rail thickness (shaft + head extent)
    # X RIGHT_ARROW: just below plot_b, above the X-axis title
    xa_y = plot_b + int(Inches(0.03))
    xa = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, plot_l, xa_y,
                                plot_w, ax_th)
    xa.shadow.inherit = False
    xa.fill.solid(); xa.fill.fore_color.rgb = Palette.GREY_600
    xa.line.fill.background()
    # Y UP_ARROW: just left of plot_l, right of the rotated Y-axis title
    ya_x = plot_l - int(Inches(0.03)) - ax_th
    ya = slide.shapes.add_shape(MSO_SHAPE.UP_ARROW, ya_x, plot_t,
                                ax_th, plot_h)
    ya.shadow.inherit = False
    ya.fill.solid(); ya.fill.fore_color.rgb = Palette.GREY_600
    ya.line.fill.background()

    # ── axis titles (outer lane of each gutter, clear of the arrow rails) ──
    add_text(slide, plot_l, plot_b + int(Inches(0.20)), plot_w, int(Inches(0.3)),
             x_title, size=11.5, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # Y title: rotated 270° in the left gutter's OUTER lane, vertically centred.
    ybox_w = plot_h
    ybox_h = int(Inches(0.3))
    gutter_cx = left + int(Inches(0.22))
    plot_cy = plot_t + plot_h // 2
    yb = add_text(slide, gutter_cx - (ybox_w // 2),
                  plot_cy - (ybox_h // 2),
                  ybox_w, ybox_h, y_title, size=11.5, bold=True,
                  color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                  anchor=MSO_ANCHOR.MIDDLE)
    yb.text_frame.word_wrap = False
    yb.rotation = 270

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "다수의 차별화 기회와 큰 우위가 공존하는 '특화형' 환경에 자원을 집중하라",
                     kicker="경쟁 환경 진단", source="출처: 예시 데이터 (환경 유형 4개)")
    add_bcg_advantage_matrix(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                             [{"name": "규모형", "desc": "소수의 길 · 큰 우위",
                               "example": "예: 대형 항공기·반도체"},
                              {"name": "교착형", "desc": "소수의 길 · 작은 우위",
                               "example": "예: 종이·철강"},
                              {"name": "분산형", "desc": "다수의 길 · 작은 우위",
                               "example": "예: 음식점·의류 소매"},
                              {"name": "특화형", "desc": "다수의 길 · 큰 우위",
                               "example": "예: 명품·전문 제약"}],
                             x_title="우위를 확보하는 접근법의 수  →",
                             y_title="확보 가능한 우위의 크기  →",
                             highlight="특화형")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                "'특화형'은 차별화 경로가 많고 우위 폭도 커 수익성이 가장 높다. "
                "반면 '교착형'은 차별화 여지가 적어 비용 우위 외 승부처가 없다.")
