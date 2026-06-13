"""Blake-Mouton managerial grid — leadership style on two concerns (people × production).

The canonical leadership-style view: a 9x9 grid spanned by two independent concerns —
concern for production along the X-axis (1=Low → 9=High) and concern for people up the
Y-axis (1=Low → 9=High). The five textbook styles are plotted at their fixed grid
coordinates: (1,1) 무관심형(Impoverished) bottom-left, (9,1) 과업형(Authority-Compliance)
bottom-right, (1,9) 컨트리클럽형(Country Club) top-left, (5,5) 중도형(Middle-of-the-Road)
centre, and (9,9) 팀형(Team) top-right. The (9,9) team style — high on BOTH concerns —
is the target state and is drawn in solid teal ACCENT; the other four stay muted
navy/grey. The whole framework is self-contained autoshapes (faint gridlines, axis
arrows, OVAL markers), so it always renders cleanly at presentation size.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# the five canonical Blake-Mouton styles: (production x 1..9, people y 1..9, label)
_STYLES = [
    {"x": 1, "y": 1, "label": "1,1 무관심형"},
    {"x": 9, "y": 1, "label": "9,1 과업형"},
    {"x": 1, "y": 9, "label": "1,9 컨트리클럽형"},
    {"x": 5, "y": 5, "label": "5,5 중도형"},
    {"x": 9, "y": 9, "label": "9,9 팀형"},
]


def add_managerial_grid(slide, left, top, width, height, styles=None,
                        x_title="생산에 대한 관심", y_title="인간에 대한 관심",
                        highlight="9,9 팀형", dot=Pt(15)):
    """Draw a Blake-Mouton 9x9 managerial grid inside the (left, top, width, height) box.

    styles: list of dicts {"label": str, "x": int(1..9), "y": int(1..9)} — the leadership
            styles to plot. x = concern for production, y = concern for people. Defaults
            to the five canonical styles.
    highlight: label of the style drawn in ACCENT (the target state); defaults to the
            (9,9) team style. Others are muted navy/grey.
    x_title / y_title: the two concern axes (X = production, Y = people).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    styles = list(styles if styles is not None else _STYLES)
    dot = int(dot)

    # ── reserve gutters: left for the rotated Y title + ticks, bottom for X title ──
    pad_l = int(Inches(0.46))          # left gutter for the rotated Y-axis label + ticks
    pad_b = int(Inches(0.46))          # bottom gutter for the X-axis label + ticks
    grid_l = left + pad_l
    grid_t = top
    grid_w = width - pad_l
    grid_h = height - pad_b
    # snap to 9 equal cells so the inner gridlines land exactly on integer steps
    cw = grid_w // 9
    ch = grid_h // 9
    grid_w = cw * 9
    grid_h = ch * 9
    grid_r = grid_l + grid_w
    grid_b = grid_t + grid_h

    # ── plot background + faint 9x9 gridlines (low-ink lattice) ──────────────────
    add_rect(slide, grid_l, grid_t, grid_w, grid_h, fill=Palette.GREY_100,
             line=None)
    line_th = int(Pt(0.75))
    for i in range(1, 9):                       # 8 interior verticals / horizontals
        gx = grid_l + i * cw
        add_rect(slide, gx - line_th // 2, grid_t, line_th, grid_h,
                 fill=Palette.GREY_200)
        gy = grid_t + i * ch
        add_rect(slide, grid_l, gy - line_th // 2, grid_w, line_th,
                 fill=Palette.GREY_200)
    # outer frame on top of the lattice (clean single border)
    add_rect(slide, grid_l, grid_t, grid_w, grid_h, fill=None,
             line=Palette.GREY_400, line_w=Pt(1.25))

    # ── axis tick labels: 1 (저) and 9 (고) at the ends of each axis ──────────────
    tick_w = int(Inches(0.34))
    # Y ticks: 1 at bottom, 9 at top, in the left gutter just inside the title
    add_text(slide, grid_l - tick_w - int(Inches(0.02)), grid_t - int(Inches(0.04)),
             tick_w, int(Inches(0.24)), "9", size=10, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, grid_l - tick_w - int(Inches(0.02)),
             grid_b - int(Inches(0.20)), tick_w, int(Inches(0.24)), "1",
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)
    # X ticks: 1 at left, 9 at right, just below the grid
    add_text(slide, grid_l, grid_b + int(Inches(0.02)), tick_w, int(Inches(0.22)),
             "1", size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, grid_r - tick_w, grid_b + int(Inches(0.02)), tick_w,
             int(Inches(0.22)), "9", size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)

    # ── axis arrows: X along the bottom (→), Y up the left side (↑) ───────────────
    ax_th = int(Pt(1.4))
    xa = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, grid_l, grid_b - ax_th // 2,
                                grid_w, ax_th * 2)
    xa.shadow.inherit = False
    xa.fill.solid(); xa.fill.fore_color.rgb = Palette.GREY_600
    xa.line.fill.background()
    ya = slide.shapes.add_shape(MSO_SHAPE.UP_ARROW, grid_l - ax_th, grid_t,
                                ax_th * 2, grid_h)
    ya.shadow.inherit = False
    ya.fill.solid(); ya.fill.fore_color.rgb = Palette.GREY_600
    ya.line.fill.background()

    # ── axis titles: X centred below the grid, Y rotated up the left gutter ──────
    add_text(slide, grid_l, grid_b + int(Inches(0.20)), grid_w, int(Inches(0.26)),
             f"{x_title}  (저 → 고)", size=11.5, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # A textbox rotates about its own centre, so build a box whose CENTRE sits in the
    # middle of the left gutter, sized grid_h (long) x band (short); after a 270° turn
    # its long side runs vertically and fills the grid height.
    band = int(Inches(0.32))
    yc = grid_t + grid_h // 2                   # vertical centre of the grid
    xc = left + pad_l // 2                       # left-gutter column centre
    ytb = add_text(slide, int(xc - grid_h // 2), int(yc - band // 2),
                   grid_h, band, f"{y_title}  (저 → 고)", size=11.5, bold=True,
                   color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE)
    ytb.text_frame.word_wrap = False             # keep the title on one line
    ytb.rotation = 270

    # ── decide the highlight (explicit label, else the top-right-most style) ─────
    hi_label = highlight
    if hi_label is None and styles:
        hi_label = max(styles, key=lambda s: int(s["x"]) + int(s["y"]))["label"]

    # ── plot the styles as OVAL markers at their (x, y) grid coordinates ─────────
    # map a 1..9 value to the centre of its column/row band so dots sit on lattice nodes
    def _px(v):
        v = max(1, min(9, int(v)))
        return grid_l + int((v - 0.5) * cw)

    def _py(v):
        v = max(1, min(9, int(v)))
        return grid_b - int((v - 0.5) * ch)      # y inverted: 9 = top

    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
             Palette.GREY_600]
    mi = 0
    for s in styles:
        cx = _px(s["x"])
        cy = _py(s["y"])
        is_hi = (s["label"] == hi_label)
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = int(dot * 1.3) if is_hi else dot
        # keep the marker fully inside the grid frame
        mx = max(grid_l + d // 2, min(grid_r - d // 2, cx))
        my = max(grid_t + d // 2, min(grid_b - d // 2, cy))
        add_rect(slide, mx - d // 2, my - d // 2, d, d,
                 fill=col, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)

        # label placement: nudge inward at the four corners / centre so text stays
        # inside the grid and never collides with the axis frame.
        lab_w = int(Inches(1.7))
        lab_h = int(Inches(0.26))
        gap = int(Inches(0.06))
        right_room = cx + d // 2 + gap + lab_w <= grid_r
        if right_room:
            lx = cx + d // 2 + gap
            align = PP_ALIGN.LEFT
        else:
            lx = cx - d // 2 - gap - lab_w
            align = PP_ALIGN.RIGHT
        # vertical: push the label below the dot for bottom-row styles, above for the rest
        below = (cy + d // 2 + lab_h <= grid_b) and (s["y"] <= 1)
        ly = (my + d // 2 + int(Inches(0.02))) if below else (my - lab_h // 2)
        add_text(slide, lx, ly, lab_w, lab_h, s["label"], size=10.5, bold=is_hi,
                 color=(Palette.ACCENT if is_hi else Palette.GREY_900),
                 align=align, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "생산·인간 모두에 높은 관심을 두는 '9,9 팀형' 리더십을 목표 상태로 삼아라",
                     kicker="리더십 스타일 (블레이크-머튼 관리격자)",
                     source="출처: 예시 데이터 · 5개 스타일")
    add_managerial_grid(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        highlight="9,9 팀형")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "'9,9 팀형'은 생산성과 구성원 몰입을 동시에 높이는 이상적 리더십으로, "
                "조직이 지향해야 할 목표 상태다. 현재 다수 관리자가 '5,5 중도형'에 "
                "머물러 있다면, 위임·코칭 역량 강화로 우상단 이동을 추진하라.")
