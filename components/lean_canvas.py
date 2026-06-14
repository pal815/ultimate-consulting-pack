"""Lean Canvas — Ash Maurya's 9-block view of an early-stage business model (custom shapes).

The standard Maurya layout: an upper band of five columns and a lower band of two.
Top, left→right: Problem | Solution (top) + Key Metrics (bottom) |
Unique Value Proposition (full-height center) | Unfair Advantage (top) + Channels (bottom) |
Customer Segments. Bottom band: Cost Structure | Revenue Streams. The Unique Value
Proposition block is highlighted in ACCENT (the hub of the model); every other block is a
muted navy header on white so the whole canvas reads as one structured frame, not nine
colors. All autoshapes — no native chart — so it always renders cleanly inside its box.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _block(slide, left, top, width, height, title, body, highlight=False):
    """One canvas block: an accent (or navy) header bar with the block name, and a
    one-line description beneath it on a white tile with a hairline grey border."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    head_h = int(Inches(0.34))
    head_fill = Palette.ACCENT if highlight else Palette.NAVY
    body_fill = Palette.GREY_100 if highlight else Palette.WHITE

    # tile background + hairline frame
    add_rect(slide, left, top, width, height, fill=body_fill,
             line=Palette.GREY_200, line_w=Pt(0.75))
    # header bar
    add_rect(slide, left, top, width, head_h, fill=head_fill)
    add_text(slide, left + int(Inches(0.08)), top, width - int(Inches(0.16)), head_h,
             title, size=10.5, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # one-line body — TOP-anchored so every tile (including the tall UVP hero
    # block) shares the same baseline directly under its header bar, instead of
    # the highlight column floating mid-cell and breaking the alignment grid
    if body:
        add_text(slide, left + int(Inches(0.08)), top + head_h + int(Inches(0.04)),
                 width - int(Inches(0.16)), height - head_h - int(Inches(0.08)),
                 body, size=9.5,
                 color=(Palette.GREY_900 if highlight else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)


def add_lean_canvas(slide, left, top, width, height, blocks=None, colors=None):
    """Draw a Lean Canvas (Ash Maurya) inside the (left, top, width, height) box.

    blocks: dict mapping each of the 9 keys to (title, one_line_description):
        "problem", "solution", "metrics", "uvp", "advantage",
        "channels", "segments", "costs", "revenue".
    Any missing key falls back to a sensible Korean default. The "uvp" block is
    rendered as the ACCENT highlight.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    blocks = blocks or {}
    defaults = {
        "problem":   ("문제",          "고객의 핵심 문제 1~3가지"),
        "solution":  ("솔루션",        "각 문제에 대한 해결책"),
        "metrics":   ("핵심 지표",     "측정할 핵심 활동 지표"),
        "uvp":       ("고유 가치 제안", "차별화된 단일 메시지"),
        "advantage": ("불공정 우위",   "쉽게 복제 못하는 강점"),
        "channels":  ("채널",          "고객 도달 경로"),
        "segments":  ("고객 세그먼트", "목표 고객·얼리어답터"),
        "costs":     ("비용 구조",     "주요 고정·변동 비용"),
        "revenue":   ("수익원",        "매출 발생 방식"),
    }

    gap = int(Inches(0.07))               # uniform gutter between tiles
    # split the box into an upper band (five columns) and a lower band (two columns)
    bot_h = int((height - gap) * 0.26)    # cost/revenue row
    top_h = height - bot_h - gap
    col_w = (width - 4 * gap) // 5        # five equal columns up top
    # column x-origins
    cx = [left + i * (col_w + gap) for i in range(5)]
    # the last column must reach the right edge exactly (absorb integer remainder)
    last_w = left + width - cx[4]

    # middle (solution/metrics) and 4th (advantage/channels) columns are split
    half_h = (top_h - gap) // 2

    def _g(key):
        return blocks.get(key, defaults[key])

    # ── top band ──
    # col 0: Problem (full height)
    t0, b0 = _g("problem")
    _block(slide, cx[0], top, col_w, top_h, t0, b0)
    # col 1: Solution (top) + Key Metrics (bottom)
    t1, b1 = _g("solution")
    _block(slide, cx[1], top, col_w, half_h, t1, b1)
    t2, b2 = _g("metrics")
    _block(slide, cx[1], top + half_h + gap, col_w, top_h - half_h - gap, t2, b2)
    # col 2: Unique Value Proposition (full height, HIGHLIGHT)
    t3, b3 = _g("uvp")
    _block(slide, cx[2], top, col_w, top_h, t3, b3, highlight=True)
    # col 3: Unfair Advantage (top) + Channels (bottom)
    t4, b4 = _g("advantage")
    _block(slide, cx[3], top, col_w, half_h, t4, b4)
    t5, b5 = _g("channels")
    _block(slide, cx[3], top + half_h + gap, col_w, top_h - half_h - gap, t5, b5)
    # col 4: Customer Segments (full height)
    t6, b6 = _g("segments")
    _block(slide, cx[4], top, last_w, top_h, t6, b6)

    # ── bottom band: Cost Structure | Revenue Streams ──
    half_w = (width - gap) // 2
    by = top + top_h + gap
    t7, b7 = _g("costs")
    _block(slide, left, by, half_w, bot_h, t7, b7)
    t8, b8 = _g("revenue")
    _block(slide, left + half_w + gap, by, left + width - (left + half_w + gap),
           bot_h, t8, b8)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "얼리어답터의 핵심 문제를 단일 가치 제안으로 풀어 초기 PMF를 검증한다",
                     kicker="린 캔버스", source="출처: 예시 데이터 · Lean Canvas (Ash Maurya)")
    add_lean_canvas(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                    blocks={
                        "problem":   ("문제",          "추천 과부하·탐색 시간 낭비"),
                        "solution":  ("솔루션",        "AI 큐레이션 맞춤 추천"),
                        "metrics":   ("핵심 지표",     "주간 활성·구독 전환율"),
                        "uvp":       ("고유 가치 제안", "고민 없이 받는 나만의 추천"),
                        "advantage": ("불공정 우위",   "독자 행동 데이터·추천 엔진"),
                        "channels":  ("채널",          "모바일 앱·SNS·파트너 번들"),
                        "segments":  ("고객 세그먼트", "2030 도시 직장인 얼리어답터"),
                        "costs":     ("비용 구조",     "인프라·인건비·콘텐츠 라이선스 (고정비 중심)"),
                        "revenue":   ("수익원",        "월 구독료 + 프리미엄 업셀 (반복 매출)"),
                    })
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "고유 가치 제안(나만의 추천)이 문제와 솔루션을 잇는 축이다. "
                "불공정 우위인 행동 데이터가 모방을 막고 구독 매출의 토대를 만든다.")
