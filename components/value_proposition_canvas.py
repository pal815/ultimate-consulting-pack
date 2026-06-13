"""가치제안 캔버스 (Strategyzer Value Proposition Canvas) — the two-sided fit view.

The canonical Osterwalder layout has two halves that must mirror each other. On the RIGHT,
the CUSTOMER PROFILE is a circle split into three: the customer's JOBS (what they are trying
to get done), their PAINS (frustrations, risks, bad outcomes), and their GAINS (outcomes and
benefits they want). On the LEFT, the VALUE MAP is a square split into three that answer the
profile point-for-point: PRODUCTS & SERVICES (what you offer), PAIN RELIEVERS (how you kill the
pains), and GAIN CREATORS (how you produce the gains). The two halves face each other with a
central FIT arrow — the message that you achieve product-market fit only when the map on the
left actually matches the profile on the right.

Layout — VALUE MAP (square) on the left, CUSTOMER PROFILE (circle) on the right, joined by a
single ACCENT "fit" arrow in the middle. Each half is split into three labelled bands with a
one-line description; matching bands sit at the same height so the eye reads map↔profile pairs
(Gain Creators↔Gains, Products↔Jobs, Pain Relievers↔Pains). The fit arrow is the only ACCENT
highlight; the two frames are navy headers on white with hairline borders (data-ink
discipline). All autoshapes — no native chart — so it always renders cleanly inside its box.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _band(slide, left, top, width, height, title, body, anchor=MSO_ANCHOR.MIDDLE,
          head_dy=0, body_top=None, body_h=None, body_size=9.5):
    """One labelled band inside a half: a navy header line with the segment name and a
    one-line description beneath it, both left-aligned on the (already drawn) white frame.

    The optional ``head_dy`` / ``body_top`` / ``body_h`` / ``body_size`` knobs let the
    circular (right) half compensate for the arc: push a band's content down (top/Gains)
    or up into a shortened, MIDDLE-anchored box (bottom/Pains) so text never crosses or
    spills past the curved frame. With all knobs at their defaults the behaviour is
    identical to the original (used by the square Value Map, which needs no compensation)."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    pad = int(Inches(0.1))
    head_h = int(Inches(0.26))
    add_text(slide, left + pad, top + int(Inches(0.03)) + int(head_dy),
             width - 2 * pad, head_h,
             title, size=10.5, bold=True, color=Palette.NAVY,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    if body:
        by = (top + head_h + int(Inches(0.02))) if body_top is None else int(body_top)
        bh = (height - head_h - int(Inches(0.06))) if body_h is None else int(body_h)
        add_text(slide, left + pad, by, width - 2 * pad, bh,
                 body, size=body_size, color=Palette.GREY_600,
                 align=PP_ALIGN.LEFT, anchor=anchor)


def add_vpc(slide, left, top, width, height, value_map=None, profile=None,
            colors=None):
    """Draw a Value Proposition Canvas inside the (left, top, width, height) box.

    value_map: dict for the LEFT square (what you offer), each value a one-line string:
        "products"  — Products & Services
        "relievers" — Pain Relievers
        "creators"  — Gain Creators
    profile: dict for the RIGHT circle (the customer), each value a one-line string:
        "gains" — Gains
        "jobs"  — Customer Jobs
        "pains" — Pains
    Any missing key falls back to a sensible Korean default. The central FIT arrow is the
    single ACCENT highlight; the two frames are navy-on-white.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    value_map = value_map or {}
    profile = profile or {}
    vd = {
        "products":  ("제품·서비스", "고객에게 제공하는 제품과 서비스"),
        "relievers": ("페인 리리버", "고객의 불편·위험을 줄이는 방법"),
        "creators":  ("게인 크리에이터", "고객의 기대 효익을 만드는 방법"),
    }
    pd = {
        "gains": ("기대 이득 (Gains)", "고객이 원하는 결과·혜택"),
        "jobs":  ("고객 과업 (Jobs)", "고객이 해결하려는 일"),
        "pains": ("고충 (Pains)", "고객이 겪는 불편·위험"),
    }

    def _gv(k):
        t, b = vd[k]
        return t, value_map.get(k, b)

    def _gp(k):
        t, b = pd[k]
        return t, profile.get(k, b)

    # ── split the box: square (left) | fit arrow (center) | circle (right) ──
    arrow_w = int(min(width * 0.12, Inches(1.0)))
    gap = int(Inches(0.12))
    half_w = (width - arrow_w - 2 * gap) // 2          # each half gets an equal column
    sq_l = left
    sq_w = half_w
    cir_w = half_w
    cir_l = left + width - cir_w
    arrow_l = sq_l + sq_w + gap

    # the two diagrams share a common vertical span; the square is a true square centered
    # in its column, the circle a true circle centered in its column.
    diag = int(min(half_w, height - int(Inches(0.5))))  # side of square / diameter of circle
    band_top = top + int(Inches(0.36))                  # leave room for the side caption
    sq_t = band_top
    cir_t = band_top
    sq_x = sq_l + (sq_w - diag) // 2
    cir_x = cir_l + (cir_w - diag) // 2

    # band heights inside each half (three equal bands, hairline gutters)
    bgap = int(Inches(0.06))
    band_h = (diag - 2 * bgap) // 3
    row_y = [band_top, band_top + band_h + bgap, band_top + 2 * (band_h + bgap)]

    # ── side captions: VALUE MAP (회사) ↔ CUSTOMER PROFILE (고객) ──
    cap_h = int(Inches(0.3))
    add_text(slide, sq_x, top, diag, cap_h, "가치 맵  Value Map", size=11, bold=True,
             color=Palette.NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, cir_x, top, diag, cap_h, "고객 프로필  Customer Profile", size=11,
             bold=True, color=Palette.NAVY, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)

    # ── LEFT: Value Map — a SQUARE split into three stacked bands ──
    # white frame + hairline border, then two interior divider rules.
    add_rect(slide, sq_x, sq_t, diag, diag, fill=Palette.WHITE,
             line=Palette.NAVY, line_w=Pt(1.25))
    for r in (1, 2):
        dy = int(sq_t + r * band_h + (r - 1) * bgap + bgap // 2)
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                        sq_x, dy, sq_x + diag, dy)
        sp.line.color.rgb = Palette.GREY_200
        sp.line.width = Pt(0.75)
    # bands top→bottom: Gain Creators ↔ Gains, Products ↔ Jobs, Pain Relievers ↔ Pains
    t0, b0 = _gv("creators")
    _band(slide, sq_x, row_y[0], diag, band_h, t0, b0)
    t1, b1 = _gv("products")
    _band(slide, sq_x, row_y[1], diag, band_h, t1, b1)
    t2, b2 = _gv("relievers")
    _band(slide, sq_x, row_y[2], diag, band_h, t2, b2)

    # ── RIGHT: Customer Profile — a CIRCLE split into three stacked bands ──
    # the circle reads as one round frame; interior chords divide it into the three segments.
    # we lay the same three text bands over it, but inset the text so it stays inside the disc.
    add_rect(slide, cir_x, cir_t, diag, diag, fill=Palette.WHITE,
             line=Palette.NAVY, line_w=Pt(1.25), shape=MSO_SHAPE.OVAL)
    cir_cx = cir_x + diag // 2
    rad = diag / 2.0
    for r in (1, 2):
        dy = int(cir_t + r * band_h + (r - 1) * bgap + bgap // 2)
        # chord half-width at this y inside the circle (so the divider stops at the arc)
        off = abs(dy - (cir_t + rad))
        half_chord = int(math.sqrt(max(0.0, rad * rad - off * off)))
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                        cir_cx - half_chord, dy, cir_cx + half_chord, dy)
        sp.line.color.rgb = Palette.GREY_200
        sp.line.width = Pt(0.75)
    # text bands, inset from the arc. A rectangular band ignores the way the disc narrows
    # at top and bottom, so near the poles a left-aligned header crosses the arc and a
    # wrapped body spills past it. We compensate per row: derive each box's horizontal inset
    # from the chord half-width at the band's *critical* y (top edge for the Gains band,
    # body floor for the Pains band), and nudge content down (Gains) / up into a shortened
    # MIDDLE-anchored box (Pains) so nothing reaches the curve. The middle (Jobs) band sits
    # across the widest part of the disc and only needs a little breathing room.
    cir_cy = cir_t + rad
    pad = int(Inches(0.1))
    margin = int(Inches(0.12))

    def _half_chord_at(y):
        off = abs(y - cir_cy)
        return math.sqrt(max(0.0, rad * rad - off * off))

    def _chord_left_w(y_crit):
        """Left/width of a centered text box whose edges (incl. the 0.1in text pad) stay
        inside the arc at the critical y — used so left-aligned text never crosses the curve."""
        usable = max(int(Inches(0.55)), int(_half_chord_at(y_crit)) - margin)
        return cir_cx - usable, 2 * usable

    def _curved_text(left, top, width, height, text, **kw):
        """A left-aligned label inside the disc. The box is already chord-fitted to the arc,
        so word-wrap (kept on) only ever folds the long body onto a clean second line and
        never pushes a glyph past the curve."""
        return add_text(slide, left + pad, top, width - 2 * pad, height, text,
                        align=PP_ALIGN.LEFT, **kw)

    head_h = int(Inches(0.26))

    # The curved top/bottom bands (Gains, Pains) need the header and body fitted to the arc
    # *independently*: the chord is narrow at the band's outer edge and wide toward the
    # centre, so a single rectangle either crosses the arc (header) or spills past it (body).
    def _curved_band(title, body, head_y, body_y, body_h_, body_anchor, body_size):
        # header box fitted to the chord at the header's TOP edge (its narrowest line)
        h_l, h_w = _chord_left_w(head_y)
        _curved_text(h_l, head_y, h_w, head_h, title,
                     size=10.5, bold=True, color=Palette.NAVY, anchor=MSO_ANCHOR.TOP)
        # body box fitted to the chord at whichever body edge is closest to the pole
        crit = body_y if abs((body_y) - cir_cy) > abs((body_y + body_h_) - cir_cy) \
            else (body_y + body_h_)
        b_l, b_w = _chord_left_w(crit)
        _curved_text(b_l, body_y, b_w, body_h_, body,
                     size=body_size, color=Palette.GREY_600, anchor=body_anchor)

    # ── Gains (top): push content DOWN off the steep crown so the header clears both the
    # arc and the 'Customer Profile' caption above; the body sits lower where the disc is
    # wider, so give it its own (wider) chord-fit box. ──
    g0, gb0 = _gp("gains")
    g_head_y = row_y[0] + int(Inches(0.26))
    g_body_y = row_y[0] + int(Inches(0.54))
    g_body_h = row_y[0] + band_h - g_body_y
    _curved_band(g0, gb0, g_head_y, g_body_y, g_body_h, MSO_ANCHOR.TOP, 9.5)

    # ── Jobs (middle): widest part of the disc; rectangular layout is fine here, just nudge
    # the header down so it clears the upper divider chord, and inset modestly from the arc. ──
    j_inset = int(diag * 0.06)
    g1, gb1 = _gp("jobs")
    _band(slide, cir_x + j_inset, row_y[1], diag - 2 * j_inset, band_h, g1, gb1,
          head_dy=int(Inches(0.07)))

    # ── Pains (bottom): mirror of Gains. Header high in the band; body in a SHORTENED,
    # MIDDLE-anchored box whose floor sits well above the disc's bottom point so a 2-line
    # wrap can never drop past the arc. Body font trimmed 0.5pt for a clean two-line fit. ──
    g2, gb2 = _gp("pains")
    p_head_y = row_y[2] + int(Inches(0.07))
    p_body_y = row_y[2] + int(Inches(0.33))
    p_body_floor = row_y[2] + int(Inches(0.86))            # clear of the disc's bottom point
    p_body_h = p_body_floor - p_body_y
    _curved_band(g2, gb2, p_head_y, p_body_y, p_body_h, MSO_ANCHOR.MIDDLE, 9.0)

    # ── CENTER: the FIT arrow — the single ACCENT highlight, map → profile ──
    fa_h = int(min(band_h, Inches(0.9)))
    fa_t = int(band_top + diag // 2 - fa_h // 2)
    fa = add_rect(slide, arrow_l, fa_t, arrow_w, fa_h, fill=Palette.ACCENT,
                  line=Palette.WHITE, line_w=Pt(1.25), shape=MSO_SHAPE.RIGHT_ARROW)
    try:
        fa.adjustments[0] = 0.55       # head length fraction
        fa.adjustments[1] = 0.55       # head width fraction
    except (IndexError, ValueError):
        pass
    add_text(slide, arrow_l - int(Inches(0.2)), fa_t - int(Inches(0.26)),
             arrow_w + int(Inches(0.4)), int(Inches(0.24)), "적합성  Fit",
             size=10, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "고충을 줄이고 기대 이득을 키우는 가치 맵이 고객 프로필과 맞을 때 적합성이 완성된다",
                     kicker="가치제안 캔버스",
                     source="출처: 예시 데이터 · Value Proposition Canvas (Strategyzer)")
    add_vpc(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
            value_map={
                "creators":  "추천 정확도·리포트로 의사결정 시간 단축",
                "products":  "AI 분석 SaaS·대시보드·전담 온보딩",
                "relievers": "자동 데이터 이관·실시간 오류 알림으로 운영 부담 제거",
            },
            profile={
                "gains": "빠르고 신뢰할 수 있는 인사이트로 성과 향상",
                "jobs":  "흩어진 데이터를 모아 의사결정을 내린다",
                "pains": "수작업 집계·잦은 오류·느린 보고 주기",
            })
    add_legend(slide, MARGIN, Inches(6.5),
               ["가치 맵(회사)", "적합성(Fit)", "고객 프로필(고객)"],
               [Palette.NAVY, Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "페인 리리버와 게인 크리에이터가 고객의 고충·기대 이득과 정확히 맞물려야 한다. "
                "오른쪽 프로필에서 출발해 왼쪽 맵을 설계하면 적합성이 빨라진다.")
