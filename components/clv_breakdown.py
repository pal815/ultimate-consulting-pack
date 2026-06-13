"""Customer-lifetime-value (CLV) breakdown — the CLV identity drawn as a driver tree.

The canonical marketing decomposition, laid out as a left→right equation so the arithmetic
is explicit: the CLV result box sits on the left (the message, in ACCENT), an ``=`` joins it to
its drivers, and the value drivers read across as a product — average purchase value × purchase
frequency × customer lifespan — from which acquisition cost is subtracted (``−``). The three
multiplied drivers are grouped under a single bracket so the "(... × ... × ...) − CAC" structure
is unmistakable. The result carries the message in teal ACCENT; the drivers are muted navy, the
cost deduction a recessive grey, and the operators ride between the boxes on small charcoal
badges (data-ink discipline — one teal highlight, navy + greys for the rest).

Driver spec (list of dicts), in left→right multiply order:
    {"label": str, "value": str?, "sub": str?}
  - ``value`` is a pre-formatted caption shown under the label (e.g. "₩42,000", "3.2회/년").
  - ``sub`` is an optional small note under the value (e.g. the metric's definition).
The acquisition-cost deduction is passed separately (``cost``) with the same shape.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# Operator glyphs: map shorthand to the symbol drawn in the badge.
_OP_GLYPH = {"x": "×", "*": "×", "+": "+", "-": "−", "=": "="}


def _op_badge(slide, cx, cy, d, glyph):
    """A small charcoal-grey circle carrying an operator glyph, centered on (cx, cy).

    The operator is structural, not the message — so it stays a recessive neutral grey
    (white glyph) and never competes with the single teal ACCENT highlight on the CLV result."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=Palette.GREY_900, line=Palette.WHITE, line_w=Pt(1),
             shape=MSO_SHAPE.OVAL)
    add_text(slide, x, int(y - Pt(1)), d, d, glyph, size=13, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _node_box(slide, x, y, w, h, label, value, sub, fill, label_color, value_color,
              sub_color, line=None, label_size=12, value_size=12.5, sub_size=9):
    """One CLV term box: bold label on top, a big value caption, an optional sub-note."""
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1))
    pad = int(h * 0.12)
    lab_h = int(h * 0.33)
    add_text(slide, x, y + pad, w, lab_h, label, size=label_size, bold=True,
             color=label_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    if value:
        val_h = int(h * 0.34)
        add_text(slide, x, y + pad + lab_h, w, val_h, value, size=value_size, bold=True,
                 color=value_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if sub:
            add_text(slide, x, y + pad + lab_h + val_h, w, int(h * 0.20), sub,
                     size=sub_size, bold=False, color=sub_color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_clv(slide, left, top, width, height, drivers, cost,
            result=None, colors=None, op_d=Inches(0.38), gap=Inches(0.18),
            node_h=Inches(1.55)):
    """Draw a CLV breakdown identity inside the (left, top, width, height) box.

    The layout is a single left→right equation row, vertically centered:

        [CLV] = ( [avg value] × [frequency] × [lifespan] ) − [acquisition cost]

    drivers: list of 2-4 driver dicts (see module docstring), multiplied together and shown
        under one grouping bracket — these are the muted navy value drivers.
    cost: a single dict (same shape) for the acquisition-cost deduction (recessive grey).
    result: optional dict for the CLV result box (the ACCENT message); defaults to a plain
        "CLV" label. op_d: operator-badge diameter. gap: horizontal gap between elements.
        node_h: height of every term box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    op_d, gap, node_h = int(op_d), int(gap), int(node_h)
    result = result or {"label": "CLV", "value": None, "sub": None}

    # ── column model: result box | = | (driver × driver × driver) | − | cost box ──
    n_drv = max(1, len(drivers))
    # the equation has: 1 result box, 1 "=", n drivers with (n-1) "×" between, 1 "−", 1 cost box.
    # widths: give the result + cost boxes a touch more room than each driver column.
    n_box = n_drv + 2                               # result + drivers + cost
    n_op = 2 + (n_drv - 1)                           # "=", "−", and the "×" joiners
    box_space = width - n_op * (op_d + 2 * gap)      # width left for all the term boxes
    res_w = int(box_space * 0.245)                   # result + cost a bit wider for the big number
    cost_w = res_w
    drv_w = int((box_space - res_w - cost_w) / n_drv)

    cy = top + height // 2                            # equation centerline
    by = int(cy - node_h / 2)                         # box top

    # bracket geometry around the multiplied driver group
    brk_lw = max(1, int(Pt(1.6)))
    brk_h = int(node_h * 1.14)
    brk_top = int(cy - brk_h / 2)
    brk_tick = int(Inches(0.10))                      # little inward serifs on the bracket

    x = left

    # ── 1) CLV result box (the ACCENT message) ───────────────────────────────
    _node_box(slide, x, by, res_w, node_h, result.get("label", "CLV"),
              result.get("value"), result.get("sub"),
              Palette.ACCENT, Palette.WHITE, Palette.WHITE, Palette.GREY_100,
              line=Palette.WHITE, label_size=14, value_size=15)
    x += res_w + gap

    # ── 2) "=" operator ──────────────────────────────────────────────────────
    _op_badge(slide, int(x + op_d / 2), cy, op_d, _OP_GLYPH["="])
    x += op_d + gap

    # ── 3) opening bracket of the driver product ─────────────────────────────
    brk_l = x
    add_rect(slide, brk_l, brk_top, brk_lw, brk_h, fill=Palette.GREY_400)         # vertical
    add_rect(slide, brk_l, brk_top, brk_tick, brk_lw, fill=Palette.GREY_400)      # top serif
    add_rect(slide, brk_l, brk_top + brk_h - brk_lw, brk_tick, brk_lw,
             fill=Palette.GREY_400)                                               # bottom serif
    x += int(Inches(0.16))

    # ── 4) driver boxes joined by "×" ────────────────────────────────────────
    for i, d in enumerate(drivers):
        _node_box(slide, x, by, drv_w, node_h, d.get("label", ""),
                  d.get("value"), d.get("sub"),
                  Palette.NAVY, Palette.WHITE, Palette.WHITE, Palette.GREY_200,
                  line=Palette.WHITE, label_size=11)
        x += drv_w
        if i < n_drv - 1:                             # "×" joiner between drivers
            x += gap
            _op_badge(slide, int(x + op_d / 2), cy, op_d, _OP_GLYPH["x"])
            x += op_d + gap

    # ── 5) closing bracket of the driver product ─────────────────────────────
    x += int(Inches(0.16))
    brk_r = x
    add_rect(slide, brk_r - brk_lw, brk_top, brk_lw, brk_h, fill=Palette.GREY_400)
    add_rect(slide, brk_r - brk_tick, brk_top, brk_tick, brk_lw, fill=Palette.GREY_400)
    add_rect(slide, brk_r - brk_tick, brk_top + brk_h - brk_lw, brk_tick, brk_lw,
             fill=Palette.GREY_400)
    x += gap

    # ── 6) "−" operator (acquisition-cost deduction) ─────────────────────────
    _op_badge(slide, int(x + op_d / 2), cy, op_d, _OP_GLYPH["-"])
    x += op_d + gap

    # ── 7) acquisition-cost box (recessive grey deduction) ───────────────────
    _node_box(slide, x, by, cost_w, node_h, cost.get("label", "획득비용"),
              cost.get("value"), cost.get("sub"),
              Palette.GREY_600, Palette.WHITE, Palette.WHITE, Palette.GREY_200,
              line=Palette.WHITE, label_size=12, value_size=15)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "구매빈도가 CLV의 최대 레버이며, 획득비용 절감보다 재구매 유도가 효과적이다",
                     kicker="고객생애가치(CLV) 분해", source="출처: 예시 데이터 · CLV 분해 트리")
    # CLV = (평균 구매액 × 구매빈도 × 고객수명) − 고객획득비용
    drivers = [
        {"label": "평균구매액", "value": "₩42,000", "sub": "건당 결제액"},
        {"label": "구매빈도",   "value": "3.2회/년", "sub": "연간 구매 횟수"},
        {"label": "고객수명",   "value": "4.5년",   "sub": "평균 거래 기간"},
    ]
    cost = {"label": "고객획득비용", "value": "₩68,000", "sub": "CAC"}
    result = {"label": "CLV", "value": "₩537,000", "sub": "고객 1인당"}
    add_clv(slide, MARGIN, Inches(2.05), Inches(8.0), Inches(4.3),
            drivers, cost, result=result)
    add_legend(slide, MARGIN, Inches(6.35),
               ["CLV(결과)", "가치 동인", "획득비용 차감", "연산자"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_600, Palette.GREY_900])
    add_callout(slide, Inches(9.0), Inches(2.05), Inches(3.6), Inches(3.6),
                "구매빈도를 3.2→4.0회로 올리면 CLV가 25% 상승한다. 획득비용(₩68,000) "
                "절감 효과보다 재구매 유도의 레버가 훨씬 크므로 리텐션에 우선 투자하라.")
