"""SIPOC diagram — Suppliers · Inputs · Process · Outputs · Customers (custom shapes).

The canonical process-scoping view used at the start of a Six Sigma / operations diagnostic:
five columns read left→right as a supply chain — who feeds the process (Suppliers), what they
feed in (Inputs), the high-level Process itself, what it produces (Outputs), and who receives
them (Customers). Each column is a header bar over a stacked list of items. The PROCESS column
is the hub and carries the message in ACCENT (with its 4–5 numbered high-level steps); the
flanking SIPO columns stay muted navy headers on white tiles, and small chevrons between the
columns make the left→right flow explicit. All autoshapes — no native chart — so it always
renders cleanly inside its box (data-ink discipline: one teal accent, navy + greys elsewhere).
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _column(slide, left, top, width, height, title, items, highlight=False,
            numbered=False):
    """One SIPOC column: a header bar (accent when highlight, else navy) over a white
    tile holding a stacked list of items. The Process column is highlighted and its steps
    are numbered so the 4–5 high-level steps read as an ordered flow."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    head_h = int(Inches(0.42))
    head_fill = Palette.ACCENT if highlight else Palette.NAVY
    body_fill = Palette.GREY_100 if highlight else Palette.WHITE
    item_color = Palette.GREY_900 if highlight else Palette.GREY_900
    pad = int(Inches(0.1))

    # tile background + hairline frame
    add_rect(slide, left, top, width, height, fill=body_fill,
             line=Palette.GREY_200, line_w=Pt(0.75))
    # header bar with the column name
    add_rect(slide, left, top, width, head_h, fill=head_fill)
    add_text(slide, left + pad, top, width - 2 * pad, head_h, title,
             size=11.5, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # stacked list of items, evenly distributed down the body
    body_top = top + head_h
    body_h = height - head_h
    n = max(1, len(items))
    row_h = body_h // n
    for i, it in enumerate(items):
        ry = body_top + i * row_h
        # hairline separator between rows (not above the first one)
        if i > 0:
            add_rect(slide, left + pad, ry, width - 2 * pad, Pt(0.75),
                     fill=Palette.GREY_200)
        if numbered:
            # a small accent number chip, then the step text beside it
            chip = int(Inches(0.26))
            cy = ry + (row_h - chip) // 2
            add_rect(slide, left + pad, cy, chip, chip, fill=Palette.ACCENT,
                     shape=MSO_SHAPE.OVAL)
            add_text(slide, left + pad, cy, chip, chip, str(i + 1),
                     size=10, bold=True, color=Palette.WHITE,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            tx = left + pad + chip + int(Inches(0.07))
            add_text(slide, tx, ry, left + width - pad - tx, row_h, it,
                     size=10, bold=True, color=item_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_text(slide, left + pad, ry, width - 2 * pad, row_h, it,
                     size=10, color=item_color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_sipoc(slide, left, top, width, height, suppliers, inputs, process,
              outputs, customers, labels=None, gap=Pt(6)):
    """Draw a SIPOC diagram inside the (left, top, width, height) box.

    suppliers / inputs / process / outputs / customers: list[str] — the items stacked in
        each of the five columns (left→right). `process` holds the 4–5 high-level steps and
        is rendered as the ACCENT highlight with numbered steps.
    labels: optional 5-tuple overriding the column headers
        (defaults to Korean SIPOC labels with the English term in parentheses).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    cols = [suppliers, inputs, process, outputs, customers]
    heads = labels or [
        "공급자 (Suppliers)", "투입 (Inputs)", "프로세스 (Process)",
        "산출 (Outputs)", "고객 (Customers)",
    ]
    n = len(cols)
    # the Process column (center) is the widest — it carries the message and the steps.
    # weight it ~1.4x the flanking columns so the 4–5 numbered steps breathe.
    weights = [1.0, 1.0, 1.4, 1.0, 1.0]
    wsum = sum(weights)
    inner_w = width - gap * (n - 1)
    widths = [int(inner_w * w / wsum) for w in weights]
    widths[-1] = inner_w - sum(widths[:-1])    # absorb integer remainder on the last col

    # column x-origins
    xs = []
    x = left
    for w in widths:
        xs.append(x)
        x += w + gap

    # draw the five columns; Process (index 2) is highlighted + numbered
    for i, (cx, cw, head, items) in enumerate(zip(xs, widths, heads, cols)):
        is_proc = (i == 2)
        _column(slide, cx, top, cw, height, head, items,
                highlight=is_proc, numbered=is_proc)

    # small flow chevrons in each gutter, vertically centered, to read S→I→P→O→C
    chev_w = int(min(gap * 1.3, Inches(0.16)))
    chev_h = int(Inches(0.3))
    cy = top + (height - chev_h) // 2
    for i in range(n - 1):
        gx = xs[i] + widths[i] + (gap - chev_w) // 2
        sp = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, gx, cy, chev_w, chev_h)
        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = Palette.GREY_400
        sp.line.fill.background()

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "주문-배송 프로세스를 SIPOC로 정의해 개선 범위를 명확히 한다",
                     kicker="프로세스 정의", source="출처: 예시 데이터 · SIPOC")
    suppliers = ["고객", "공급업체", "물류 파트너"]
    inputs = ["주문 정보", "재고 데이터", "결제 승인"]
    process = ["주문 접수", "재고 확인", "피킹·포장", "출고·배송", "배송 완료"]
    outputs = ["배송 완료품", "송장·영수증", "배송 추적정보"]
    customers = ["최종 소비자", "유통 채널", "고객지원팀"]
    add_sipoc(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
              suppliers, inputs, process, outputs, customers)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "프로세스 5단계 중 재고 확인과 피킹·포장이 리드타임의 60%를 차지한다. "
                "이 두 단계를 우선 개선 범위로 설정하라.")
