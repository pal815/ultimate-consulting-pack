"""Swimlane process map — actors as horizontal lanes, sequential steps placed in lanes.

A cross-functional process read left→right: each ACTOR owns one horizontal lane (labelled in
the left gutter); each process STEP is a box placed in its owner's lane at its position in the
sequence. Consecutive steps are joined by arrows — a clean horizontal chevron when the next
step stays in the same lane, and a diagonal HANDOFF connector (the rotated-rectangle idiom)
when ownership changes lanes, so the cross-functional hand-offs become the dominant visual.
One step carries the message in ACCENT; the rest are muted navy/greys (data-ink discipline).
python-pptx has no line-segment primitive, so each diagonal handoff is a thin rotated
rectangle capped with a small arrowhead.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)


def _shape_text(sp, title, sub=None, title_size=11, color=None, sub_color=None):
    """Center a bold title (and optional muted sub-line) inside an autoshape."""
    color = color or Palette.WHITE
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(3)); tf.margin_right = int(Pt(3))
    tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(8.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color or Palette.GREY_200
    return sp


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Straight segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def add_swimlane(slide, left, top, width, height, lanes, steps,
                 label_w=Inches(1.9), highlight=0, colors=None):
    """Draw a swimlane process map inside the (left, top, width, height) box.

    lanes: list[str] — actor names, top→bottom (one horizontal lane each).
    steps: list of dicts, one per process step in sequence (left→right)
        {"lane": int,            # index into `lanes` — which actor owns this step
         "title": str,           # step label
         "sub": str?}            # optional sub-line (e.g. system / SLA)
      Steps are laid on a uniform column grid in sequence order; column j holds step j.
    label_w: width of the left gutter holding the lane (actor) labels.
    highlight: index into `steps` drawn in ACCENT (the message); the rest muted navy/grey.

    Arrows join consecutive steps: a horizontal chevron when the lane is unchanged, and a
    diagonal ACCENT2 handoff connector when ownership crosses lanes (the cross-functional
    hand-off — the thing a swimlane exists to show).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)
    colors = colors or SERIES
    nl = max(1, len(lanes))
    ns = max(1, len(steps))

    grid_x = left + label_w
    grid_w = width - label_w
    col_w = grid_w / ns
    lane_h = height / nl

    # box geometry inside each cell (leaves breathing room for lanes + arrows).
    # box_w stays strictly inside the column so a step box can never bleed past its
    # column centre line — keeps every box centred on its STEP header (see cell_cx).
    # box_w is forced even so box_w/2 is exact: with the integer cell_cx anchor below
    # the box centre lands on the gridline to the pixel (no half-EMU rounding bias).
    box_w = int(min(col_w * 0.74, col_w - Inches(0.18))) & ~1
    box_h = int(min(lane_h * 0.62, Inches(0.92)))

    def cell_cx(j):
        # single shared INTEGER horizontal anchor for column j: the STEP header label and
        # the step box are BOTH centred on this exact x, so the box sits dead-centre under
        # its header. Rounding once here (not per-derivation) keeps the two perfectly in sync.
        return int(round(grid_x + col_w * (j + 0.5)))

    def box_left(j):
        # left edge that centres a box of (even) width box_w on the column anchor cell_cx(j):
        # box_left + box_w/2 == cell_cx(j) exactly, so the centre is pixel-aligned to the header.
        return cell_cx(j) - box_w // 2

    def lane_cy(li):
        return int(top + lane_h * (li + 0.5))

    # ── lanes: alternating band + actor label in the left gutter ──────────────
    for li, name in enumerate(lanes):
        ly = int(top + lane_h * li)
        band = Palette.GREY_100 if li % 2 == 0 else Palette.WHITE
        # full-row band (spans gutter + grid) so the lane reads as one track
        add_rect(slide, left, ly, width, int(lane_h), fill=band,
                 line=Palette.GREY_200, line_w=Pt(0.75))
        # actor label sits in the gutter, separated by a faint rule
        add_rect(slide, grid_x - int(Pt(0.6)), ly, int(Pt(1.2)), int(lane_h),
                 fill=Palette.GREY_400)
        add_text(slide, left + int(Inches(0.1)), ly, label_w - int(Inches(0.22)),
                 int(lane_h), name, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # ── step number rail across the top of the grid (sequence cue) ────────────
    # The header label box is centred on the very same cell_cx(j) anchor the step box
    # uses below, so "STEP n" sits exactly above the centre of step n's box.
    for j in range(ns):
        cx = cell_cx(j)
        lbl_w = int(col_w) & ~1          # even width → symmetric centre on cx (no rounding bias)
        add_text(slide, cx - lbl_w // 2, top - int(Inches(0.3)),
                 lbl_w, int(Inches(0.26)), f"STEP {j + 1}", size=9, bold=True,
                 color=Palette.GREY_400, align=PP_ALIGN.CENTER)

    # precompute box rectangles (left, top, w, h) per step for arrow routing.
    # box_left(j) centres each box on cell_cx(j) — the same anchor as the header label.
    rects = []
    for j, st in enumerate(steps):
        li = max(0, min(int(st.get("lane", 0)), nl - 1))
        bx = box_left(j)
        by = int(lane_cy(li) - box_h / 2)
        rects.append((bx, by, box_w, box_h, li))

    # ── arrows between consecutive steps (draw under the boxes) ───────────────
    for j in range(ns - 1):
        x0, y0, w0, h0, l0 = rects[j]
        x1, y1, w1, h1, l1 = rects[j + 1]
        if l0 == l1:
            # same lane → horizontal chevron centered in the inter-box gap
            gap_l = x0 + w0
            gap_r = x1
            aw = int(min(Inches(0.26), max(Pt(8), (gap_r - gap_l) * 0.55)))
            ah = int(box_h * 0.42)
            ax = int((gap_l + gap_r) / 2 - aw / 2)
            ay = int(lane_cy(l0) - ah / 2)
            add_rect(slide, ax, ay, aw, ah, fill=Palette.GREY_400,
                     shape=MSO_SHAPE.CHEVRON)
        else:
            # cross-lane → diagonal handoff connector + arrowhead (ACCENT2)
            sx = x0 + w0 // 2
            sy = (y0 + h0) if l1 > l0 else y0          # leave from bottom/top edge
            ex = x1 + w1 // 2
            ey = y1 if l1 > l0 else (y1 + h1)          # enter top/bottom edge
            _connector(slide, sx, sy, ex, ey, Pt(2.2), Palette.ACCENT2)
            # arrowhead at the entry point, rotated to face the next box
            d = int(Inches(0.16))
            ang = math.degrees(math.atan2(ey - sy, ex - sx))
            head = add_rect(slide, int(ex - d / 2), int(ey - d / 2), d, d,
                            fill=Palette.ACCENT2, shape=MSO_SHAPE.ISOSCELES_TRIANGLE)
            head.rotation = ang + 90      # triangle points up by default

    # ── step boxes on top (one ACCENT highlight, rest navy) ───────────────────
    # Every non-highlight step is an ordinary "처리 단계" → all navy. (Earlier this
    # alternated navy/grey by index, but that grey carried no meaning and had no legend
    # key; collapsing to navy keeps the legend honest and the palette restrained:
    # one teal ACCENT highlight, navy everywhere else.)
    for j, st in enumerate(steps):
        bx, by, w, h, li = rects[j]
        accent = (j == highlight)
        fill = Palette.ACCENT if accent else Palette.NAVY
        sp = add_rect(slide, bx, by, w, h, fill=fill,
                      line=Palette.WHITE, line_w=Pt(1.25),
                      shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _shape_text(sp, st.get("title", ""), st.get("sub"),
                    title_size=11, color=Palette.WHITE,
                    sub_color=Palette.GREY_200)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "재고 확인 단계의 수기 처리가 주문 리드타임을 가장 크게 늘린다",
                     kicker="주문 처리 프로세스", source="출처: 예시 데이터 · As-Is 프로세스")
    lanes = ["고객", "주문관리팀", "물류센터"]
    # 3 lane x 5 step 주문 프로세스 (lane 인덱스로 담당 주체 지정)
    steps = [
        {"lane": 0, "title": "주문 접수",   "sub": "온라인몰"},
        {"lane": 1, "title": "결제 확인",   "sub": "PG 연동"},
        {"lane": 1, "title": "재고 확인",   "sub": "수기 대조"},
        {"lane": 2, "title": "피킹·출고",   "sub": "WMS"},
        {"lane": 0, "title": "배송 완료",   "sub": "수령 확인"},
    ]
    add_swimlane(slide, MARGIN, Inches(2.15), Inches(8.05), Inches(4.05),
                 lanes, steps, highlight=2)
    add_legend(slide, MARGIN + Inches(1.9), Inches(6.4),
               ["핵심 병목", "처리 단계", "팀 간 핸드오프"],
               [Palette.ACCENT, Palette.NAVY, Palette.ACCENT2])
    add_callout(slide, Inches(9.05), Inches(2.15), Inches(3.7), Inches(3.4),
                "재고 확인이 수기로 이뤄져 주문관리팀에서 병목이 발생한다. "
                "WMS 실시간 연동으로 이 단계를 자동화하면 리드타임을 단축할 수 있다.")
