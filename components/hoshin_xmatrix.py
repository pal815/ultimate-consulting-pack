"""Hoshin Kanri X-매트릭스 — 4대 전개 영역을 하나의 X로 정렬하는 방침관리 도구 (custom shapes).

The canonical Hoshin "X": a 3x3 board whose centre cell carries a bold diagonal X that
ties the four arms together. The four edge cells hold the cascade — long-term strategy
(bottom) → annual objectives (top) → improvement priorities (right) → targets & metrics
(left) — read clockwise around the X. The four corner cells are correlation grids: a dot
at an intersection means the two adjacent items are linked, so the board proves every
priority traces back to a strategy and forward to a measurable target. One arm — the
annual objectives the year turns on — is the teal ACCENT; the other three arms are quiet
navy/greys, and correlation dots are a filled ACCENT (strong link) or hollow navy ring
(weak link), keeping the eye on the alignment story. Self-contained autoshapes (no native
chart) so it always renders cleanly at presentation size.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    MARGIN)


# Canonical correlation strengths: 2 = strong (filled ACCENT dot), 1 = weak
# (hollow NAVY ring), 0/blank = none. A dot at (i, j) reads "item i links to item j".
_STRONG, _WEAK = 2, 1


def _arm_labels(slide, x, y, w, h, items, fill, txt_color, vertical=False,
                from_top=True):
    """Stack an arm's items as small chips inside its edge cell.

    Top/bottom arms read left→right (vertical=False, one column of rows running the
    cell width); left/right arms read as rows too but anchor toward the centre. Chips
    keep the same fill so each arm reads as one block; ACCENT carries the message arm.
    """
    x, y, w, h = int(x), int(y), int(w), int(h)
    n = max(1, len(items))
    gap = int(Pt(2.5))
    if vertical:
        # left / right arm: one chip per row, full cell width, stacked top→bottom
        ch = (h - (n - 1) * gap) // n
        for i, it in enumerate(items):
            cy = y + i * (ch + gap)
            add_rect(slide, x, cy, w, ch, fill=fill, line=Palette.WHITE, line_w=Pt(1.5))
            add_text(slide, x + int(Inches(0.06)), cy, w - int(Inches(0.12)), ch, it,
                     size=9.5, bold=False, color=txt_color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    else:
        # top / bottom arm: one chip per column, full cell height, laid left→right
        cw = (w - (n - 1) * gap) // n
        for i, it in enumerate(items):
            cx = x + i * (cw + gap)
            add_rect(slide, cx, y, cw, h, fill=fill, line=Palette.WHITE, line_w=Pt(1.5))
            add_text(slide, cx + int(Inches(0.04)), y + int(Inches(0.03)),
                     cw - int(Inches(0.08)), h - int(Inches(0.06)), it,
                     size=9.5, bold=False, color=txt_color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _corr_dot(slide, cx, cy, strength, d):
    """One correlation marker centred on (cx, cy): filled ACCENT (strong) or hollow
    NAVY ring (weak). Anything else draws nothing — an empty intersection."""
    s = int(strength or 0)
    if s <= 0:
        return
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    if s >= _STRONG:
        add_rect(slide, x, y, d, d, fill=Palette.ACCENT, shape=MSO_SHAPE.OVAL)
    else:
        add_rect(slide, x, y, d, d, fill=Palette.WHITE, line=Palette.NAVY,
                 line_w=Pt(1.75), shape=MSO_SHAPE.OVAL)


def _marker_legend(slide, left, top, entries, swatch=Pt(11), size=10):
    """Inline legend whose swatches are the SAME markers used on the board — a filled
    ACCENT dot for a strong link and a hollow NAVY ring for a weak one — so legend and
    grid encode correlation identically (no solid-square vs ring mismatch). `entries` is
    a list of (label, strength) where strength reuses _corr_dot's 2=strong / 1=weak."""
    x = int(left)
    sw = int(swatch)
    for name, strength in entries:
        # draw the marker exactly as _corr_dot would, centred in the swatch box
        _corr_dot(slide, x + sw / 2, int(top) + int(Pt(2)) + sw / 2, strength, sw)
        x += sw + int(Inches(0.08))
        w = int(Inches(0.12) + Inches(0.17) * len(name))   # wide enough for Hangul glyphs
        tb = add_text(slide, x, top, w, Inches(0.3), name, size=size,
                      color=Palette.GREY_600)
        tb.text_frame.word_wrap = False
        x += w + int(Inches(0.2))


def _corr_grid(slide, x, y, w, h, nrows, ncols, values):
    """A correlation grid filling a corner cell: nrows x ncols of dot slots, with a dot
    drawn per `values[r][c]` strength. values may be ragged/short; missing = empty."""
    x, y, w, h = int(x), int(y), int(w), int(h)
    if nrows <= 0 or ncols <= 0:
        return
    cell_w = w / ncols
    cell_h = h / nrows
    d = int(min(cell_w, cell_h) * 0.46)
    for r in range(nrows):
        row = values[r] if (values and r < len(values)) else []
        for c in range(ncols):
            v = row[c] if c < len(row) else 0
            cx = x + cell_w * (c + 0.5)
            cy = y + cell_h * (r + 0.5)
            _corr_dot(slide, cx, cy, v, d)


def add_hoshin_xmatrix(slide, left, top, width, height,
                       strategy, objectives, priorities, targets,
                       tl_corr=None, tr_corr=None, br_corr=None, bl_corr=None,
                       gap=Pt(3)):
    """Draw a Hoshin Kanri X-matrix inside the (left, top, width, height) box.

    The four arms (each a list[str]) sit on the four edges and the bold central X ties
    them together, read clockwise: bottom → left → top → right.

        strategy:   long-term strategy        (BOTTOM arm)
        objectives: annual objectives         (TOP arm — the ACCENT message arm)
        priorities: improvement priorities    (RIGHT arm)
        targets:    targets / metrics         (LEFT arm)

    Each of the four corners holds a correlation grid between its two adjacent arms — a
    list[list[int]] of 0/1/2 = none / weak / strong. A dot at [row][col] lines its row up
    with the side (left/right) arm and its column up with the band (top/bottom) arm, so a
    marker proves the two items are linked. 2 = filled ACCENT dot (strong), 1 = hollow
    navy ring (weak). Each corner is named for its position; rows × cols:
        tl_corr  top-left      targets(rows)    × objectives(cols)
        tr_corr  top-right     priorities(rows) × objectives(cols)
        br_corr  bottom-right  priorities(rows) × strategy(cols)
        bl_corr  bottom-left   targets(rows)    × strategy(cols)
    Any corner left None renders empty (dot-less).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    ns, no = len(strategy), len(objectives)
    npri, nt = len(priorities), len(targets)

    # ── 3x3 board: the centre square holds the X; the four edge cells hold the arms;
    #    the four corners hold the correlation grids. The centre column width tracks the
    #    top/bottom arm item count, the centre row height tracks the side arm count, so
    #    every dot can line up with its row arm and its column arm. ──────────────────
    side = int(Inches(1.35))                 # left/right arm cell width (column gutter)
    band = int(Inches(0.62))                 # top/bottom arm cell height (row gutter)
    cx0 = left + side                        # centre square: x
    cy0 = top + band                         # centre square: y
    cw = width - 2 * side                    # centre square: width
    chh = height - 2 * band                  # centre square: height
    cxr = cx0 + cw                           # centre square: right x
    cyb = cy0 + chh                          # centre square: bottom y

    # ── centre square: faint frame + the bold diagonal X (the spine of the tool) ─────
    add_rect(slide, cx0, cy0, cw, chh, fill=Palette.GREY_100,
             line=Palette.GREY_400, line_w=Pt(1.0))
    for (x1, y1, x2, y2) in (
        (cx0, cy0, cxr, cyb),                # ↘ diagonal
        (cxr, cy0, cx0, cyb),                # ↙ diagonal
    ):
        ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                        int(x1), int(y1), int(x2), int(y2))
        ln.shadow.inherit = False
        ln.line.color.rgb = Palette.NAVY
        ln.line.width = Pt(2.25)

    # ── four edge headers on small white pills at the centre-square edge midpoints, so
    #    they sit clear of the diagonals (which run to the corners) and read as the four
    #    labelled flows the X joins. The TOP arm is the ACCENT; the rest are navy/grey. ─
    hd = int(Inches(0.27))
    hd_v = hd + int(Inches(0.06))            # taller white box for the rotated L/R pills
    pill_w = int(Inches(1.55))               # horizontal pill (top/bottom)
    edge_in = int(Inches(0.05))              # pill's inward offset from the centre edge

    # ── Vertical run of the rotated L/R pills, sized so the navy X never crosses the
    # white box (QA fix: the diagonal was grazing "개선 우선과제"). The two diagonals run
    # corner→corner, so at horizontal distance dx inward from a centre edge they sit
    # ±(chh/2)·(1 − 2·dx/cw) off the midline. The pill's inner face reaches dx_in inward;
    # we cap the half-run at the diagonal's clearance there, minus a white margin, while
    # keeping enough run to hold the longest label without clipping. ──────────────────
    L_LABEL, R_LABEL = "핵심 지표", "개선 우선과제"   # rotated pill labels
    longest = max(len(L_LABEL), len(R_LABEL))
    need = int(Inches(0.16) + Inches(0.115) * longest)   # run to fit ~longest Hangul glyphs
    dx_in = edge_in + hd_v                   # inner face's inward reach from the edge
    clear = (chh / 2.0) * (1 - 2.0 * dx_in / cw) if cw else chh / 2.0
    cap = int(2 * (clear - int(Pt(3))))      # max run that keeps the X off the white box
    pill_v = max(int(Inches(0.7)), min(need, cap))

    def _pill_c(ccx, ccy, pw, ph, label, color, rot=0):
        """Place a pill by its VISUAL centre (ccx, ccy). The box is built pw×ph then
        rotated about its own centre, so giving the centre directly keeps placement
        correct for the rotated left/right pills (no fragile pre-rotation offset math)."""
        px, py = int(ccx - pw / 2), int(ccy - ph / 2)
        chip = add_rect(slide, px, py, int(pw), int(ph), fill=Palette.WHITE,
                        line=color, line_w=Pt(1.0), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        if rot:
            chip.rotation = rot
        tb = add_text(slide, px, py, int(pw), int(ph), label, size=10.5,
                      bold=True, color=color, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        tb.text_frame.word_wrap = False
        if rot:
            tb.rotation = rot

    midx = cx0 + cw // 2
    midy = cy0 + chh // 2
    # Rotated L/R pills carry the taller hd_v white box; its inner face sits dx_in inside
    # the centre edge, so the visual centre is dx_in − hd_v/2 from the edge.
    inset = dx_in - hd_v // 2
    # TOP — annual objectives (ACCENT)
    _pill_c(midx, cy0 + edge_in + hd // 2, pill_w, hd,
            "연간 목표", Palette.ACCENT)
    # BOTTOM — long-term strategy
    _pill_c(midx, cyb - edge_in - hd // 2, pill_w, hd,
            "장기 전략", Palette.GREY_600)
    # LEFT — targets / metrics (rotated 270°: box built wide-short, then rotated)
    _pill_c(cx0 + inset, midy, pill_v, hd_v, L_LABEL, Palette.NAVY, rot=270)
    # RIGHT — improvement priorities (rotated 90°)
    _pill_c(cxr - inset, midy, pill_v, hd_v, R_LABEL, Palette.NAVY, rot=90)

    # ── the four arms on the edge cells ──────────────────────────────────────────────
    # TOP (annual objectives) — the ACCENT message arm
    _arm_labels(slide, cx0 + gap, top + gap, cw - 2 * gap, band - 2 * gap,
                objectives, fill=Palette.ACCENT, txt_color=Palette.WHITE)
    # BOTTOM (long-term strategy)
    _arm_labels(slide, cx0 + gap, cyb + gap, cw - 2 * gap, band - 2 * gap,
                strategy, fill=Palette.GREY_600, txt_color=Palette.WHITE)
    # LEFT (targets / metrics)
    _arm_labels(slide, left + gap, cy0 + gap, side - 2 * gap, chh - 2 * gap,
                targets, fill=Palette.NAVY, txt_color=Palette.WHITE, vertical=True)
    # RIGHT (improvement priorities)
    _arm_labels(slide, cxr + gap, cy0 + gap, side - 2 * gap, chh - 2 * gap,
                priorities, fill=Palette.NAVY, txt_color=Palette.WHITE, vertical=True)

    # ── four corner correlation grids ────────────────────────────────────────────────
    # Each corner spans one side cell wide (its column = a band arm) by one band cell
    # tall (its row = a side arm), so a dot's column lines up with the top/bottom chip
    # above/below it and its row lines up with the left/right chip beside it.
    corners = [
        # (x,                y,         nrows, ncols, values)
        (left + gap,         top + gap, nt,    no,    tl_corr),   # top-left
        (cxr + gap,          top + gap, npri,  no,    tr_corr),   # top-right
        (cxr + gap,          cyb + gap, npri,  ns,    br_corr),   # bottom-right
        (left + gap,         cyb + gap, nt,    ns,    bl_corr),   # bottom-left
    ]
    for cgx, cgy, nrows, ncols, vals in corners:
        _corr_grid(slide, cgx, cgy, side - 2 * gap, band - 2 * gap,
                   nrows, ncols, vals or [])

    return left, top, width, height


def demo(slide):
    add_action_title(
        slide,
        "연간 목표를 축으로 장기 전략·개선과제·핵심지표를 한 장에 정렬해 방침을 전개한다",
        kicker="Hoshin Kanri X-매트릭스",
        source="출처: 예시 데이터 · ● 강한 상관 / ◦ 약한 상관")
    objectives = ["매출 +15%", "원가 –8%", "정시납기 98%"]      # TOP (ACCENT)
    priorities = ["라인 자동화", "공급망 재편", "품질 6시그마"]   # RIGHT
    strategy   = ["글로벌 점유 확대", "원가 경쟁력", "고객 신뢰"]  # BOTTOM
    targets    = ["영업이익률 12%", "불량률 50ppm", "리드타임 30%↓"]  # LEFT
    # corner correlation grids (2=강한 상관, 1=약한 상관, 0=없음)
    # top-left  — targets(rows) × objectives(cols)
    tl_corr = [[2, 2, 0],   # 영업이익률 ↔ (매출/원가/정시납기)
               [0, 2, 1],   # 불량률
               [1, 0, 2]]   # 리드타임
    # top-right — priorities(rows) × objectives(cols)
    tr_corr = [[1, 2, 2],   # 라인 자동화 ↔ (매출/원가/정시납기)
               [2, 1, 1],   # 공급망 재편
               [0, 2, 2]]   # 품질 6시그마
    # bottom-right — priorities(rows) × strategy(cols)
    br_corr = [[2, 2, 0],   # 라인 자동화 ↔ (글로벌/원가/신뢰)
               [2, 1, 1],   # 공급망 재편
               [0, 1, 2]]   # 품질 6시그마
    # bottom-left — targets(rows) × strategy(cols)
    bl_corr = [[1, 2, 1],   # 영업이익률 ↔ (글로벌/원가/신뢰)
               [0, 2, 2],   # 불량률
               [2, 1, 1]]   # 리드타임
    add_hoshin_xmatrix(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                       strategy, objectives, priorities, targets,
                       tl_corr=tl_corr, tr_corr=tr_corr,
                       br_corr=br_corr, bl_corr=bl_corr)
    # legend swatches mirror the on-board markers: filled teal dot = strong link,
    # hollow navy ring = weak link (matches _corr_dot, not two solid squares)
    _marker_legend(slide, MARGIN, Inches(6.55),
                   [("강한 상관", _STRONG), ("약한 상관", _WEAK)])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "모든 개선 우선과제가 연간 목표·장기 전략과 상관을 갖고, 핵심 지표로 측정된다. "
                "상관이 비어 있는 과제는 자원 배분에서 제외하거나 목표와 다시 연결하라.")
