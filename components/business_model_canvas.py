"""Business Model Canvas — the 9-block view of how a business creates value (custom shapes).

The standard Osterwalder layout: an upper band of five columns and a lower band of two.
Top, left→right: Key Partners | Key Activities (top) + Key Resources (bottom) |
Value Propositions (full-height center) | Customer Relationships (top) + Channels (bottom) |
Customer Segments. Bottom band: Cost Structure | Revenue Streams. The Value Propositions
block is highlighted in ACCENT (the hub of the model); every other block is a muted navy
header on white so the whole canvas reads as one structured frame, not nine colors. All
autoshapes — no native chart — so it always renders cleanly inside its box.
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
    # one-line body — vertically centered so it fills the block instead of
    # hugging the header (the tall Value Proposition hero block especially)
    if body:
        add_text(slide, left + int(Inches(0.08)), top + head_h + int(Inches(0.04)),
                 width - int(Inches(0.16)), height - head_h - int(Inches(0.08)),
                 body, size=9.5,
                 color=(Palette.GREY_900 if highlight else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def add_bmc(slide, left, top, width, height, blocks=None, colors=None):
    """Draw a Business Model Canvas inside the (left, top, width, height) box.

    blocks: dict mapping each of the 9 keys to (title, one_line_description):
        "partners", "activities", "resources", "value", "relationships",
        "channels", "segments", "costs", "revenue".
    Any missing key falls back to a sensible Korean default. The "value" block is
    rendered as the ACCENT highlight.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    blocks = blocks or {}
    defaults = {
        "partners":      ("핵심 파트너",   "전략적 제휴·공급망"),
        "activities":    ("핵심 활동",     "제품 개발·운영"),
        "resources":     ("핵심 자원",     "기술·인력·브랜드"),
        "value":         ("가치 제안",     "고객이 얻는 핵심 가치"),
        "relationships": ("고객 관계",     "관계 유지·확장 방식"),
        "channels":      ("채널",          "전달·유통 경로"),
        "segments":      ("고객 세그먼트", "목표 고객군"),
        "costs":         ("비용 구조",     "주요 원가 항목"),
        "revenue":       ("수익원",        "매출 발생 방식"),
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

    # middle (activities/resources) and 4th (relationships/channels) columns are split
    half_h = (top_h - gap) // 2

    def _g(key):
        return blocks.get(key, defaults[key])

    # ── top band ──
    # col 0: Key Partners (full height)
    t0, b0 = _g("partners")
    _block(slide, cx[0], top, col_w, top_h, t0, b0)
    # col 1: Key Activities (top) + Key Resources (bottom)
    t1, b1 = _g("activities")
    _block(slide, cx[1], top, col_w, half_h, t1, b1)
    t2, b2 = _g("resources")
    _block(slide, cx[1], top + half_h + gap, col_w, top_h - half_h - gap, t2, b2)
    # col 2: Value Propositions (full height, HIGHLIGHT)
    t3, b3 = _g("value")
    _block(slide, cx[2], top, col_w, top_h, t3, b3, highlight=True)
    # col 3: Customer Relationships (top) + Channels (bottom)
    t4, b4 = _g("relationships")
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
    add_action_title(slide, "구독형 모델로 전환해 반복 매출과 고객 락인을 동시에 확보한다",
                     kicker="비즈니스 모델 캔버스", source="출처: 예시 데이터 · Business Model Canvas")
    add_bmc(slide, MARGIN, Inches(1.95), Inches(8.1), Inches(4.6),
            blocks={
                "partners":      ("핵심 파트너",   "클라우드·결제사, 콘텐츠 제휴"),
                "activities":    ("핵심 활동",     "플랫폼 개발·운영, 큐레이션"),
                "resources":     ("핵심 자원",     "데이터·추천 엔진·브랜드"),
                "value":         ("가치 제안",     "맞춤 추천으로 시간을 아끼는 구독 경험"),
                "relationships": ("고객 관계",     "셀프서비스 + 커뮤니티 운영"),
                "channels":      ("채널",          "모바일 앱·웹, 파트너 번들"),
                "segments":      ("고객 세그먼트", "2030 도시 직장인 중심"),
                "costs":         ("비용 구조",     "인프라·인건비·콘텐츠 라이선스 (고정비 중심)"),
                "revenue":       ("수익원",        "월 구독료 + 프리미엄 업셀 (반복 매출)"),
            })
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.4),
                "가치 제안(맞춤 추천)이 모든 블록을 잇는 축이다. "
                "구독 수익원과 락인형 고객 관계가 반복 매출의 토대를 만든다.")
