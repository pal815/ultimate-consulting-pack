"""손익분기(CVP) 분석 — revenue vs. total-cost lines crossing at the break-even point.

The classic cost-volume-profit chart: a Revenue line (price × volume, through the origin) and
a Total-cost line (fixed cost + variable cost × volume) rise across a shared volume plane and
cross at the break-even point (BEP). Left of BEP revenue sits below cost — the 손실 (loss) wedge;
right of BEP revenue clears cost — the 이익 (profit) wedge. Revenue carries the message, so it is
the thick ACCENT teal line; Total cost is navy and Fixed cost a muted grey baseline. python-pptx
has no line/region primitive, so every line is a polyline of thin rotated rectangles (the library
connector idiom) and each wedge a run of thin vertical slivers spanning the gap between the lines.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from .theme import (Palette, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)


def _tint(target, frac):
    """Interpolate WHITE -> target by frac in [0,1]; returns an RGBColor (for the wedge fills)."""
    f = max(0.0, min(1.0, float(frac)))
    base = Palette.WHITE
    r = int(round(base[0] + (target[0] - base[0]) * f))
    g = int(round(base[1] + (target[1] - base[1]) * f))
    b = int(round(base[2] + (target[2] - base[2]) * f))
    return RGBColor(r, g, b)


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


def add_breakeven(slide, left, top, width, height,
                  price=None, var_cost=None, fixed_cost=None, q_max=None,
                  x_label="판매량 (단위)", y_label="금액 ($)",
                  bep_label="손익분기점(BEP)",
                  loss_label="손실", profit_label="이익", legend=True):
    """Draw a cost-volume-profit break-even chart inside the (left, top, width, height) box.

    price:      revenue per unit  → Revenue line = price · q (through origin)
    var_cost:   variable cost per unit
    fixed_cost: fixed cost (the Total-cost line's y-intercept)
    q_max:      right edge of the volume axis (defaults to ~2× break-even volume)

    Total cost = fixed_cost + var_cost · q. The break-even volume is
    fixed_cost / (price − var_cost); the chart shades 손실 below BEP and 이익 above it, marks
    the crossing point, and reserves a left gutter / bottom foot for the axis captions.
    Revenue is the ACCENT message line; Total cost navy; Fixed cost a muted grey baseline.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    price = float(price if price is not None else 100.0)
    var_cost = float(var_cost if var_cost is not None else 60.0)
    fixed_cost = float(fixed_cost if fixed_cost is not None else 4000.0)

    cm = price - var_cost                      # 단위당 공헌이익 (contribution margin)
    cm = cm if cm > 1e-9 else 1e-9
    bep_q = fixed_cost / cm                     # break-even volume
    bep_v = price * bep_q                        # break-even revenue ( = total cost )
    if q_max is None:
        q_max = bep_q * 2.0
    q_max = float(max(q_max, bep_q * 1.15))     # always keep the profit wedge in frame
    v_max = max(price * q_max, fixed_cost + var_cost * q_max) * 1.06   # headroom on Y

    # ── plot box: left gutter for the rotated y-caption, a foot for the x-axis/legend ──
    pad_l = int(Inches(0.62))                   # gutter for rotated y-axis label
    pad_b = int(Inches(0.78))                   # foot band: axis label + legend
    pad_t = int(Inches(0.22))                   # headroom so the top line never clips
    pad_r = int(Inches(0.12))
    plot_l = left + pad_l
    plot_r = left + width - pad_r
    plot_w = plot_r - plot_l
    plot_t = top + pad_t
    plot_b = top + height - pad_b
    plot_h = plot_b - plot_t

    def x_of(q):
        return plot_l + plot_w * (q / q_max)

    def y_of(v):
        return plot_b - plot_h * (v / v_max)

    rev_of = lambda q: price * q                  # noqa: E731  — revenue line
    tc_of = lambda q: fixed_cost + var_cost * q   # noqa: E731  — total-cost line

    bep_x = x_of(bep_q)

    # ── shaded loss / profit wedges between the Revenue and Total-cost lines ──────
    # Thin vertical slivers span the gap between the two lines; NEG-tinted left of BEP
    # (revenue < cost → 손실) and POS-tinted right of BEP (revenue > cost → 이익).
    samples = 96
    sliver_w = max(1, int(plot_w / samples) + int(Pt(0.6)))
    for i in range(samples + 1):
        q = q_max * i / samples
        yr = y_of(rev_of(q))
        yc = y_of(tc_of(q))
        y_hi, y_lo = min(yr, yc), max(yr, yc)
        h = int(y_lo - y_hi)
        if h <= 0:
            continue
        px = x_of(q)
        fill = _tint(Palette.POS, 0.16) if q >= bep_q else _tint(Palette.NEG, 0.16)
        add_rect(slide, int(px - sliver_w / 2), int(y_hi), sliver_w, h, fill=fill)

    # ── quiet frame: x baseline + y axis rule ────────────────────────────────────
    add_rect(slide, plot_l, int(plot_b - Pt(0.6)), plot_w, Pt(1.4),
             fill=Palette.GREY_400)
    add_rect(slide, int(plot_l - Pt(0.6)), plot_t, Pt(1.2), int(plot_h + Pt(0.6)),
             fill=Palette.GREY_200)

    # ── BEP guide lines: faint dotted-look drop to X and run to Y ─────────────────
    bep_y = y_of(bep_v)
    add_rect(slide, int(bep_x - Pt(0.6)), int(bep_y), Pt(1.2), int(plot_b - bep_y),
             fill=Palette.GREY_400)
    add_rect(slide, plot_l, int(bep_y - Pt(0.6)), int(bep_x - plot_l), Pt(1.2),
             fill=Palette.GREY_400)

    # ── the three lines (fixed → total cost → revenue, so revenue strokes on top) ──
    # Fixed cost: flat muted baseline.
    fc_y = y_of(fixed_cost)
    _connector(slide, plot_l, fc_y, x_of(q_max), fc_y, Pt(1.75), Palette.GREY_600)
    # Total cost: navy, from (0, fixed) up to (q_max, total).
    _connector(slide, x_of(0), y_of(tc_of(0)), x_of(q_max), y_of(tc_of(q_max)),
               Pt(2.5), Palette.NAVY)
    # Revenue: the ACCENT message line, from the origin up to (q_max, revenue).
    _connector(slide, x_of(0), y_of(0), x_of(q_max), y_of(rev_of(q_max)),
               Pt(3.0), Palette.ACCENT)

    # ── BEP marker + label chip at the crossing ──────────────────────────────────
    mk = int(Inches(0.16))
    add_rect(slide, int(bep_x - mk / 2), int(bep_y - mk / 2), mk, mk,
             fill=Palette.ACCENT, line=Palette.WHITE, line_w=Pt(1.5),
             shape=MSO_SHAPE.OVAL)
    chip_w = int(Inches(2.0))
    cx = int(min(max(bep_x - chip_w / 2, plot_l), plot_r - chip_w))
    cy = int(max(bep_y - Inches(0.52), plot_t - Inches(0.04)))
    add_text(slide, cx, cy, chip_w, Inches(0.26), bep_label, size=11, bold=True,
             color=Palette.ACCENT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, cx, int(cy + Inches(0.24)), chip_w, Inches(0.24),
             f"{int(round(bep_q)):,}단위", size=9.5, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── 손실 / 이익 region labels, centred in their wedges ─────────────────────────
    lbl_w = int(Inches(1.1))
    # loss wedge: midway between 0 and BEP, nudged toward the gap centre
    lq = bep_q * 0.45
    ly = (y_of(rev_of(lq)) + y_of(tc_of(lq))) / 2.0
    add_text(slide, int(x_of(lq) - lbl_w / 2), int(ly - Inches(0.13)), lbl_w,
             Inches(0.26), loss_label, size=11, bold=True, color=Palette.NEG,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # profit wedge: midway between BEP and q_max
    pq = bep_q + (q_max - bep_q) * 0.55
    py = (y_of(rev_of(pq)) + y_of(tc_of(pq))) / 2.0
    add_text(slide, int(x_of(pq) - lbl_w / 2), int(py - Inches(0.13)), lbl_w,
             Inches(0.26), profit_label, size=11, bold=True, color=Palette.POS,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── axis captions ─────────────────────────────────────────────────────────────
    add_text(slide, plot_l, int(plot_b + Pt(3)), plot_w, Inches(0.26), x_label,
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    ycap = add_text(slide, int(left - Inches(0.08)),
                    int(plot_t + plot_h / 2 - Inches(0.15)),
                    Inches(0.9), Inches(0.3), y_label, size=10, bold=True,
                    color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    ycap.rotation = 270

    # ── legend naming the three lines ──────────────────────────────────────────────
    if legend:
        add_legend(slide, plot_l, int(plot_b + Inches(0.34)),
                   ["매출", "총비용", "고정비"],
                   [Palette.ACCENT, Palette.NAVY, Palette.GREY_600])

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "월 5,000단위를 넘어서면 손익분기를 돌파해 이익 구간으로 진입한다",
                     kicker="손익분기(CVP) 분석",
                     source="출처: 예시 데이터 (단가 $100 · 단위변동비 $60 · 고정비 $200K)")
    # 단가 $100, 단위변동비 $60 → 공헌이익 $40; 고정비 $200,000 → BEP = 5,000단위
    add_breakeven(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                  price=100, var_cost=60, fixed_cost=200000, q_max=10000)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.2),
                "단위당 공헌이익이 $40이므로 고정비 $200K를 메우려면 5,000단위가 필요하다. "
                "판매량을 BEP 위로 끌어올리거나 고정비를 낮춰 손익분기를 앞당겨라.")
