"""DuPont 분해 — ROE decomposed top-down into the three levers that drive it.

The canonical DuPont identity, drawn as a top-down decomposition tree:

    ROE = 순이익률 (Net Profit Margin) × 총자산회전율 (Asset Turnover) × 재무레버리지 (Equity Multiplier)

The output metric ROE sits at the top in ACCENT (the message). Below it, a middle row holds
the three factors as muted navy boxes, joined left→right by × operator badges so the product
is explicit. Each factor then breaks down one more level into its component ratio — the
numerator-over-denominator that defines it (e.g. 순이익률 = 순이익 / 매출) — shown as quiet
grey leaf boxes. Connectors are thin grey rules drawn behind the boxes so the joins stay
clean; the operator badges are recessive charcoal circles (structure, not message), keeping
the single teal ACCENT highlight reserved for the ROE root (data-ink discipline).

factors: list of factor dicts, left→right:
    {"label": str, "value": str?, "ratio": str?}
  - ``value``  : pre-formatted factor value shown under the label (e.g. "7.5%", "1.4x").
  - ``ratio``  : the component identity displayed in the leaf below (e.g. "순이익 / 매출").
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _node_box(slide, x, y, w, h, label, value, fill, label_color, value_color,
              line=None, label_size=12, value_size=11):
    """One tree box: bold label centered, optional value caption stacked beneath it."""
    add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=Pt(1))
    if value:
        lh = int(h * 0.54)
        add_text(slide, x, int(y + h * 0.14), w, lh, label, size=label_size, bold=True,
                 color=label_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, x, int(y + h * 0.14) + lh, w, int(h * 0.34), value,
                 size=value_size, bold=True, color=value_color,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    else:
        add_text(slide, x, y, w, h, label, size=label_size, bold=True,
                 color=label_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _op_badge(slide, cx, cy, d, glyph="×"):
    """A small muted charcoal-grey circle carrying an operator glyph, centered on (cx, cy).

    The operator is structural, not the message — so it stays a recessive neutral grey
    (white glyph) and never competes with the single teal ACCENT highlight on the ROE root."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=Palette.GREY_900, line=Palette.WHITE, line_w=Pt(1),
             shape=MSO_SHAPE.OVAL)
    add_text(slide, x, int(y - Pt(1)), d, d, glyph, size=13, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_dupont(slide, left, top, width, height, root, factors, colors=None,
               root_w=Inches(2.7), node_h=Inches(0.86), leaf_h=Inches(0.7)):
    """Draw a DuPont decomposition tree inside the (left, top, width, height) box.

    root: dict for the output metric — {"label": str, "value": str?}. Drawn at top center
        in ACCENT (the message).
    factors: list of factor dicts (see module docstring), laid left→right in a middle row of
        muted navy boxes joined by × badges; each factor's component ``ratio`` is drawn in a
        quiet grey leaf box directly below it.
    root_w: width of the top ROE box. node_h: factor box height. leaf_h: component box height.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    root_w, node_h, leaf_h = int(root_w), int(node_h), int(leaf_h)
    n = len(factors)

    # ── three rows: ROE (top) | factors (middle) | component ratios (bottom) ──────
    # The factor column width: split the band evenly with a gutter between columns.
    col_gap = int(width * 0.045)
    col_w = int((width - col_gap * (n - 1)) / n) if n else width
    col_x = [left + i * (col_w + col_gap) for i in range(n)]
    col_cx = [x + col_w // 2 for x in col_x]

    # Row vertical anchors: root band at the top, factors in the middle, leaves at the foot.
    root_y = top
    factor_y = top + int(height * 0.42)
    leaf_y = top + height - leaf_h

    root_x = left + (width - root_w) // 2
    root_cx = root_x + root_w // 2

    lw = max(1, int(Pt(1.4)))                      # connector thickness
    grey = Palette.GREY_400

    # ── connectors first, so node boxes sit cleanly on top of the line ends ──────
    # ROE → factors: a horizontal trunk under the root, with a riser into each factor box.
    root_bottom = root_y + node_h
    trunk_y = int((root_bottom + factor_y) / 2)    # midline between root and factor row
    # riser straight down out of the root
    add_rect(slide, int(root_cx - lw / 2), root_bottom, lw, trunk_y - root_bottom, fill=grey)
    # horizontal trunk spanning the outermost factor columns
    t_left, t_right = min(col_cx), max(col_cx)
    add_rect(slide, t_left, int(trunk_y - lw / 2), t_right - t_left, lw, fill=grey)
    # riser from the trunk down into each factor box
    for cx in col_cx:
        add_rect(slide, int(cx - lw / 2), trunk_y, lw, factor_y - trunk_y, fill=grey)

    # factor → its component ratio leaf: a short straight riser between the two.
    factor_bottom = factor_y + node_h
    for cx in col_cx:
        add_rect(slide, int(cx - lw / 2), factor_bottom, lw, leaf_y - factor_bottom, fill=grey)

    # ── nodes on top ─────────────────────────────────────────────────────────────
    # ROE root: the ACCENT message box at top center.
    _node_box(slide, root_x, root_y, root_w, node_h, root.get("label", "ROE"),
              root.get("value"), Palette.ACCENT, Palette.WHITE, Palette.WHITE,
              line=Palette.WHITE, label_size=14, value_size=13)

    # factor row: muted navy boxes (structure), value stacked beneath the label.
    for i, f in enumerate(factors):
        _node_box(slide, col_x[i], factor_y, col_w, node_h, f.get("label", ""),
                  f.get("value"), Palette.NAVY, Palette.WHITE, Palette.GREY_200,
                  line=Palette.WHITE, label_size=11.5, value_size=11)

    # component-ratio leaves: quiet grey boxes showing the numerator / denominator identity.
    for i, f in enumerate(factors):
        ratio = f.get("ratio")
        if not ratio:
            continue
        add_rect(slide, col_x[i], leaf_y, col_w, leaf_h, fill=Palette.GREY_100,
                 line=Palette.GREY_200, line_w=Pt(0.75))
        add_text(slide, col_x[i], leaf_y, col_w, leaf_h, ratio, size=10.5, bold=False,
                 color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # × operator badges riding on the trunk, between adjacent factor columns.
    bd = min(int(Inches(0.4)), int(node_h * 0.5), col_gap + int(Inches(0.18)))
    for i in range(n - 1):
        mid_cx = int((col_cx[i] + col_cx[i + 1]) / 2)
        _op_badge(slide, mid_cx, trunk_y, bd, "×")

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "ROE 12.6%는 마진보다 재무레버리지에 기댄 구조로, 수익성 개선이 시급하다",
                     kicker="듀폰 분해", source="출처: 예시 데이터 · ROE 3-요인 분해")
    # ROE = 순이익률 × 총자산회전율 × 재무레버리지
    root = {"label": "ROE", "value": "12.6%"}
    factors = [
        {"label": "순이익률", "value": "4.5%", "ratio": "순이익 / 매출"},
        {"label": "총자산회전율", "value": "1.1x", "ratio": "매출 / 총자산"},
        {"label": "재무레버리지", "value": "2.55x", "ratio": "총자산 / 자기자본"},
    ]
    add_dupont(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), root, factors)
    add_legend(slide, MARGIN, Inches(6.55),
               ["산출 지표(ROE)", "3대 요인", "구성 비율", "연산자"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_200, Palette.GREY_900])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.5),
                "ROE의 절반 이상이 레버리지(2.55x)에서 나온다. 순이익률 4.5%는 업계 평균을 "
                "밑돌아, 부채 의존을 줄이려면 마진 개선이 선행돼야 한다.")
