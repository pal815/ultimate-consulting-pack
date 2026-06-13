"""5 Whys 근본원인 — a problem traced to its root cause by asking "왜?" five times.

The canonical root-cause idiom, read top→bottom as a single vertical chain: the observed
PROBLEM sits at the top, and each successive "왜?"(Why?) peels back one causal layer, the
answer to each question becoming the next link, until the chain bottoms out at the ROOT
CAUSE — the true lever. A thin down-arrow joins each link to the next, and a small "왜?"
badge rides on every arrow so the descending interrogation is unmistakable. The PROBLEM
anchors the chain in navy; the intermediate causes recede to muted greys (data-ink
discipline); only the ROOT CAUSE carries the message in teal ACCENT, so the eye lands on
the thing to fix. python-pptx has no chain primitive, so each link is a rectangle and the
connecting motion is a thin rectangle stem capped with an isosceles-triangle arrowhead.

Cause spec: ``whys`` is a list of the answers, top→bottom — the answer to "왜?" #1 first,
down to the deepest cause; the last item is treated as the ROOT CAUSE. ``problem`` is the
symptom shown in the top anchor box. Each item may be a str (label) or a (label, sub)
tuple, where ``sub`` is a short muted second line under the label.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _link_text(slide, x, y, w, h, title, sub, title_color, sub_color, title_size=12.5):
    """One chain link's text block: the bold cause label and an optional muted sub-line,
    stacked and centered inside the box (the value-driver-tree label-over-caption idiom)."""
    pad = int(Pt(5))
    ix, iw = int(x + pad), int(w - 2 * pad)
    iy, ih = int(y + pad), int(h - 2 * pad)
    if sub:
        lh = int(ih * 0.56)
        add_text(slide, ix, iy, iw, lh, title, size=title_size, bold=True,
                 color=title_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, ix, iy + lh, iw, int(ih - lh), sub, size=9.5,
                 color=sub_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    else:
        add_text(slide, ix, iy, iw, ih, title, size=title_size, bold=True,
                 color=title_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _why_arrow(slide, cx, y_top, y_bot, stem_w, color, badge):
    """A downward connector from y_top to y_bot, centered on cx: a thin rectangle stem
    capped with an isosceles-triangle arrowhead, with a small "왜?" badge on its side."""
    head = int(min(Inches(0.2), max(Inches(0.12), (y_bot - y_top) * 0.6)))
    stem_w = int(stem_w)
    # stem runs from the top link's base down to where the arrowhead begins
    stem_bot = int(y_bot - head)
    if stem_bot > y_top:
        add_rect(slide, int(cx - stem_w / 2), int(y_top), stem_w, stem_bot - y_top,
                 fill=color)
    # arrowhead (downward) seated at the next link's top edge
    ah = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                                int(cx - head / 2), stem_bot, head, head)
    ah.shadow.inherit = False
    ah.fill.solid(); ah.fill.fore_color.rgb = color
    ah.line.fill.background()
    ah.rotation = 180   # point down
    # "왜?" badge — a small accent pill beside the arrow, the interrogation step
    if badge:
        bw, bh = int(Inches(0.46)), int(Inches(0.26))
        by = int((y_top + y_bot) / 2 - bh / 2)
        bx = int(cx + head / 2 + Pt(6))
        add_rect(slide, bx, by, bw, bh, fill=Palette.ACCENT,
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(slide, bx, by, bw, bh, "왜?", size=10, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_five_whys(slide, left, top, width, height, problem, whys,
                  colors=None, gap=Inches(0.26), node_w=Inches(5.0)):
    """Draw a 5 Whys root-cause chain inside the (left, top, width, height) box.

    problem: the observed symptom (str, or (label, sub) tuple) shown in the top anchor box.
    whys: list of answers top→bottom — the answer to "왜?" #1 first, down to the deepest
        cause. Each item is a str (label) or a (label, sub) tuple. The LAST item is drawn
        as the ROOT CAUSE in ACCENT (the message); the PROBLEM is navy and the intermediate
        causes are muted greys. A canonical 5 Whys has five entries, but any count tiles
        the full height.
    gap: vertical gutter between links (holds the down-arrow + "왜?" badge).
    node_w: width of each link box; the chain is centered horizontally in the box so the
        role tags sit in the left gutter and the "왜?" badges in the right gutter.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    gap = int(gap)

    def norm(item):
        if isinstance(item, (tuple, list)):
            return item[0], (item[1] if len(item) > 1 else None)
        return item, None

    # the chain = the problem anchor + one link per "왜?" answer, top→bottom.
    items = [norm(problem)] + [norm(w) for w in whys]
    n = len(items)
    last = n - 1                                  # index of the ROOT CAUSE link

    # ── carve a left rail for the role tags (문제 / 근본원인), chain sits to its right ──
    rail_w = int(Inches(0.62))
    node_w = int(min(node_w, width - rail_w))
    # each link gets an equal-height row; gaps between them hold the connectors.
    node_h = int((height - gap * (n - 1)) / n) if n else height
    box_x = int(left + rail_w)
    cx = int(box_x + node_w / 2)                   # chain centerline

    # muted ramp for the intermediate causes (navy problem + accent root handled apart)
    mut = [Palette.GREY_600, Palette.GREY_400, Palette.GREY_600, Palette.GREY_400,
           Palette.GREY_600]

    # ── connectors first, so the link boxes sit cleanly on the arrowheads ──────
    for i in range(n - 1):
        y_top = int(top + i * (node_h + gap) + node_h)
        y_bot = int(top + (i + 1) * (node_h + gap))
        _why_arrow(slide, cx, y_top, y_bot, Pt(2.4), Palette.GREY_400, badge=True)

    # ── links on top: PROBLEM = navy anchor, causes muted, ROOT CAUSE = ACCENT ──
    for i, (title, sub) in enumerate(items):
        x = box_x
        y = int(top + i * (node_h + gap))
        tag = None                                 # left-rail role label (문제 / 근본원인)
        if i == 0:
            fill, tag = Palette.NAVY, "문제"
            title_c, sub_c = Palette.WHITE, Palette.GREY_200
        elif i == last:
            fill, tag = Palette.ACCENT, "근본원인"
            title_c, sub_c = Palette.WHITE, Palette.GREY_200
        else:
            fill = mut[(i - 1) % len(mut)]
            # muted greys can be light — pick text colour by luminance for contrast.
            lum = 0.299 * fill[0] + 0.587 * fill[1] + 0.114 * fill[2]
            title_c = Palette.GREY_900 if lum > 150 else Palette.WHITE
            sub_c = Palette.GREY_900 if lum > 150 else Palette.GREY_200
        # role tag in the left rail, color-keyed to its box (navy problem / teal root)
        if tag:
            add_text(slide, left, y, int(rail_w - Pt(4)), node_h, tag, size=9.5,
                     bold=True, color=fill, align=PP_ALIGN.RIGHT,
                     anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, x, y, node_w, node_h, fill=fill, line=Palette.WHITE, line_w=Pt(1))
        _link_text(slide, x, y, node_w, node_h, title, sub, title_c, sub_c)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "납기 지연의 근본원인은 수요예측 정확도 부족이며, 예측 프로세스 개선이 핵심이다",
                     kicker="근본원인 분석", source="출처: 예시 데이터 · 5 Whys")
    # 문제 → 5×왜? → 근본원인 (위 → 아래로 한 단계씩 원인을 파고든다)
    problem = ("고객 납기를 반복적으로 지키지 못한다", "최근 3개월 정시납기율 78%")
    whys = [
        "생산이 계획보다 지연된다",
        "핵심 부품 입고가 늦다",
        "발주가 임박해서야 이뤄진다",
        "재고·소요량 정보가 부정확하다",
        ("수요예측 정확도가 낮다", "예측 오차율 30% 이상"),   # ← 근본원인
    ]
    add_five_whys(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), problem, whys)
    add_legend(slide, MARGIN, Inches(6.55),
               ["문제(증상)", "중간 원인", "근본원인"],
               [Palette.NAVY, Palette.GREY_400, Palette.ACCENT])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.5),
                "표면의 생산 지연이 아니라 수요예측 정확도가 진짜 원인이다. "
                "예측 모델·S&OP 프로세스를 개선해 발주 리드타임을 확보하라.")
