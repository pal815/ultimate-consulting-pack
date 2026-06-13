"""TOWS matrix — pairing internal (S/W) × external (O/T) factors into action strategies.

The action-oriented cousin of SWOT: instead of just listing four factor buckets, the
TOWS matrix crosses them to generate concrete strategies. The external factors run across
the top (Opportunities / Threats); the internal factors run down the left (Strengths /
Weaknesses); the four interior cells are the strategy types — SO (maxi-maxi: use strengths
to seize opportunities), ST (maxi-mini: use strengths to counter threats), WO (mini-maxi:
fix weaknesses by riding opportunities), WT (mini-mini: minimise weaknesses and avoid
threats). The SO cell — the offensive "where we attack" play — is highlighted in solid teal
ACCENT; the other three strategy cells stay a neutral faint grey and the factor headers a
muted navy/grey, so the eye lands on the offensive quadrant first. The whole framework is
self-contained autoshapes (no native chart) so it always renders cleanly at presentation
size.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _factor_header(slide, left, top, width, height, code, name, bullets,
                   fill, accent, vertical=False):
    """A factor header cell (S/W down the left, O/T across the top): code letter + Korean
    name on a colored strip, then the short factor list beneath. `vertical` stacks the
    strip on top (used for the row headers so they read top-to-bottom like the columns)."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    strip_h = int(Inches(0.40))
    add_rect(slide, left, top, width, strip_h, fill=fill)
    code_w = int(Inches(0.34))
    add_text(slide, left + int(Inches(0.1)), top, code_w, strip_h, code,
             size=15, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, left + code_w + int(Inches(0.1)), top,
             width - code_w - int(Inches(0.18)), strip_h, name,
             size=11, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: short bulleted factor list ──
    pad_x = int(Inches(0.13))
    body_t = top + strip_h + int(Inches(0.07))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.06)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(4)
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = accent
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(9.5)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def _strategy_cell(slide, left, top, width, height, code, name, strategies, is_hi):
    """One interior strategy cell (SO/ST/WO/WT): a code badge + name label, then the
    1-2 paired action strategies. The highlight cell (SO) is solid ACCENT with white
    text; the rest are faint grey with dark text."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    fill = Palette.ACCENT if is_hi else Palette.GREY_100
    add_rect(slide, left, top, width, height, fill=fill,
             line=Palette.WHITE, line_w=Pt(2))

    inset = int(Inches(0.15))
    tw = width - 2 * inset
    head_color = Palette.WHITE if is_hi else Palette.INK
    # code + name on one header line, e.g. "SO · 공격 전략"
    add_text(slide, left + inset, top + inset, tw, int(Inches(0.3)),
             code + "  ·  " + name, size=12.5, bold=True, color=head_color,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── paired action strategies ──
    body = slide.shapes.add_textbox(left + inset, top + inset + int(Inches(0.34)),
                                    tw, height - 2 * inset - int(Inches(0.34)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    txt_color = Palette.WHITE if is_hi else Palette.GREY_900
    tick_color = Palette.WHITE if is_hi else Palette.ACCENT
    for i, s in enumerate(strategies):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(5)
        rt = p.add_run()
        rt.text = "›  "
        rt.font.size = Pt(10.5)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = tick_color
        rb = p.add_run()
        rb.text = s
        rb.font.size = Pt(10.5)
        rb.font.name = FONT
        rb.font.color.rgb = txt_color
    return body


def add_tows(slide, left, top, width, height, so, st, wo, wt,
             strengths=None, weaknesses=None, opportunities=None, threats=None,
             gap=Inches(0.12), highlight="SO",
             codes=("S", "W", "O", "T"),
             names=("강점", "약점", "기회", "위협"),
             strat_names=("공격 전략", "방어 전략", "보완 전략", "회피 전략")):
    """Draw a TOWS strategy matrix inside the (left, top, width, height) box.

    so / st / wo / wt: list[str] of paired action strategies for each interior cell —
        SO (강점×기회, maxi-maxi), ST (강점×위협, maxi-mini), WO (약점×기회, mini-maxi),
        WT (약점×위협, mini-mini).
    strengths / weaknesses / opportunities / threats: optional list[str] of the short
        internal/external factors shown in the header column (S/W) and header row (O/T).
    highlight: which strategy cell gets the solid ACCENT fill ("SO"/"ST"/"WO"/"WT").
        Default "SO" — the offensive maxi-maxi play.
    Layout — columns: external factors O (left) / T (right); rows: internal factors
        S (top) / W (bottom). The interior 2x2 holds the four strategy types.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    strengths = strengths or []
    weaknesses = weaknesses or []
    opportunities = opportunities or []
    threats = threats or []

    # ── grid geometry: a header column (S/W) + 2 strategy columns, and a header row
    #    (O/T) + 2 strategy rows. The corner cell carries the framework title. ──
    head_w = int(Inches(2.0))                  # left header column width (S / W)
    head_h = int(Inches(1.05))                 # top header row height (O / T)
    body_w = width - head_w - gap
    body_h = height - head_h - gap
    cell_w = (body_w - gap) // 2
    cell_h = (body_h - gap) // 2

    col_x = (left + head_w + gap,
             left + head_w + gap + cell_w + gap)   # O column x, T column x
    row_y = (top + head_h + gap,
             top + head_h + gap + cell_h + gap)     # S row y, W row y

    # ── corner cell: framework name (anchors the row/column reading) ──
    add_rect(slide, left, top, head_w, head_h, fill=Palette.NAVY)
    add_text(slide, left + int(Inches(0.14)), top, head_w - int(Inches(0.24)), head_h,
             "TOWS\n전략 매트릭스", size=12.5, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # tiny axis hints inside the corner so the cross-reading is explicit
    add_text(slide, left + int(Inches(0.14)), top + head_h - int(Inches(0.30)),
             head_w - int(Inches(0.24)), int(Inches(0.26)),
             "내부 ↓  ×  외부 →", size=8.5, bold=False, color=Palette.GREY_400,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)

    # ── top header row: external factors O / T (across the two strategy columns) ──
    ext = (
        (col_x[0], codes[2], names[2], opportunities, Palette.GREY_600, Palette.GREY_600),
        (col_x[1], codes[3], names[3], threats,       Palette.GREY_900, Palette.GREY_900),
    )
    for cx, code, name, bullets, fill, accent in ext:
        _factor_header(slide, cx, top, cell_w, head_h, code, name, bullets,
                       fill=fill, accent=accent)

    # ── left header column: internal factors S / W (down the two strategy rows) ──
    intl = (
        (row_y[0], codes[0], names[0], strengths,  Palette.NAVY,     Palette.NAVY),
        (row_y[1], codes[1], names[1], weaknesses, Palette.GREY_600, Palette.GREY_600),
    )
    for cy, code, name, bullets, fill, accent in intl:
        _factor_header(slide, left, cy, head_w, cell_h, code, name, bullets,
                       fill=fill, accent=accent)

    # ── four interior strategy cells: [SO TL, ST TR, WO BL, WT BR] ──
    # SO (강점×기회) is the single ACCENT highlight by default — the offensive play.
    cells = (
        (col_x[0], row_y[0], "SO", strat_names[0], so),   # S × O
        (col_x[1], row_y[0], "ST", strat_names[1], st),   # S × T
        (col_x[0], row_y[1], "WO", strat_names[2], wo),   # W × O
        (col_x[1], row_y[1], "WT", strat_names[3], wt),   # W × T
    )
    for cx, cy, code, name, strategies in cells:
        _strategy_cell(slide, cx, cy, cell_w, cell_h, code, name, strategies,
                       is_hi=(code == highlight))

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "강한 브랜드와 물류망(S)을 프리미엄·구독 기회(O)에 결합하는 공격 전략(SO)을 최우선으로 추진해야 한다",
                     kicker="TOWS 전략 매트릭스",
                     source="출처: 예시 데이터 · 음영 = 최우선(SO) 전략")
    add_tows(
        slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
        so=["프리미엄 라인에 브랜드력 적용",
            "충성 고객에 구독 모델 선출시"],
        st=["빠른 자체 배송으로 저가 공세 방어",
            "브랜드 신뢰로 가격 경쟁 회피"],
        wo=["고정비 절감으로 구독 수익성 확보",
            "동남아 진출로 해외 매출 확대"],
        wt=["신제품 주기 단축으로 경쟁 대응",
            "원자재 장기계약으로 변동성 완화"],
        strengths=["1위 브랜드 인지도", "자체 물류망"],
        weaknesses=["높은 고정비", "해외 매출 12%"],
        opportunities=["프리미엄 시장 성장", "구독 수요 확대"],
        threats=["저가 경쟁사 진입", "원자재 가격 변동"],
        highlight="SO")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.6),
                "강점(브랜드·물류)을 기회(프리미엄·구독)에 결합하는 SO 공격 전략이 최우선이다. "
                "동시에 높은 고정비라는 약점이 저가 경쟁 위협으로 번지지 않도록 WT 회피 과제를 "
                "병행하라.")
