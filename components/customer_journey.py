"""Customer journey map — stages across the top, swimlanes below, an emotion line beneath.

A horizontal journey read left→right: numbered STAGE chips head each column; under them sit
labelled swimlanes (Actions / Touchpoints / Pain points), one cell per stage. Below the lanes
an EMOTION line plots a satisfaction score per stage as connected markers (the slopegraph
connector idiom — thin rotated rectangles), so the dip in the experience is the dominant
visual. The lowest-emotion stage (the pain valley) is highlighted in ACCENT; the rest of the
markers are muted navy/grey so the eye lands on where the journey breaks (data-ink discipline).
python-pptx has no line-segment primitive, so each emotion segment is a thin rotated rectangle.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, add_text, add_rect, add_action_title,
                    add_callout, MARGIN)

# Default swimlanes (label + which dict key holds that lane's per-stage text)
_LANES = [("고객 행동", "actions"), ("접점", "touchpoints"), ("불만 요인", "pains")]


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


def _legend_line_dot(slide, left, top, name, line_color, dot_color, size=10):
    """One inline legend key for a LINE series: a short connector line with a marker
    dot centered on it (NOT a square swatch), so the key matches the on-chart idiom.
    Mirrors theme.add_legend's spacing/label styling but swaps the glyph. Returns the
    x just past the key."""
    glyph_w = int(Inches(0.26))           # length of the sample line
    line_t = int(Pt(2.4))                 # same weight as the chart connectors
    dot = int(Pt(8))                      # small marker, matching the series dots
    mid_y = int(top) + int(Pt(7))
    # sample connector
    add_rect(slide, int(left), int(mid_y - line_t / 2), glyph_w, line_t, fill=line_color)
    # marker dot centered on the line (white hairline like the on-chart markers)
    add_rect(slide, int(left + glyph_w / 2 - dot / 2), int(mid_y - dot / 2), dot, dot,
             fill=dot_color, line=Palette.WHITE, line_w=Pt(1.0), shape=MSO_SHAPE.OVAL)
    x = int(left) + glyph_w + int(Inches(0.08))
    w = int(Inches(0.12) + Inches(0.17) * len(name))   # Hangul-aware label width
    tb = add_text(slide, x, int(top), w, Inches(0.3), name, size=size,
                  color=Palette.GREY_600)
    tb.text_frame.word_wrap = False
    return x + w


def add_journey_map(slide, left, top, width, height, stages, lanes=None,
                    label_w=Inches(1.7), emotion_name="감정선",
                    emotion_h=Inches(1.45), legend=True):
    """Draw a customer journey map inside the (left, top, width, height) box.

    stages: list of dicts, one per journey stage (left→right)
        {"name": str,                         # stage title (header chip)
         "actions": str,                      # text for the 고객 행동 lane
         "touchpoints": str,                  # text for the 접점 lane
         "pains": str,                        # text for the 불만 요인 lane
         "emotion": float}                    # satisfaction score (any scale, e.g. 1..5)
    lanes: optional list of (lane_label, stage_key) overriding the default three lanes.
    label_w: width of the left gutter that holds the stage-header blank + lane labels.
    emotion_name: legend/label for the emotion track.
    emotion_h: height reserved at the bottom for the emotion line.

    The stage whose ``emotion`` is lowest (the pain valley) is highlighted in ACCENT; the
    other markers are muted so the eye lands on where the experience breaks.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)
    lanes = lanes or _LANES
    n = max(1, len(stages))

    grid_x = left + label_w
    grid_w = width - label_w
    col_w = grid_w / n

    head_h = int(Inches(0.62))            # stage-header band
    emo_h = int(emotion_h)
    lanes_h = height - head_h - emo_h     # band the swimlanes share
    lane_h = lanes_h / max(1, len(lanes))
    cell_pad = int(Pt(2.2))               # gap between adjacent cells

    def col_x(j):
        return int(grid_x + col_w * j)

    # The header chip and every swimlane cell for column j are drawn at
    # (col_x(j) + cell_pad) with width cell_w — so their TRUE center is fixed by this
    # one pair of values. Both helpers below derive from it, which guarantees the
    # emotion dots line up under the stage headers by construction (rather than via a
    # second, parallel formula that could drift on rounding).
    cell_w = int(col_w) - 2 * cell_pad

    def col_left(j):
        return col_x(j) + cell_pad

    def col_center(j):
        # exact horizontal center of stage column j's chip/cells — the anchor every
        # emotion marker uses, so all dots sit dead-center under their headers.
        return int(col_left(j) + cell_w / 2.0)

    # ── stage headers: numbered chip per column (ACCENT) ──────────────────────
    for j, st in enumerate(stages):
        cl = col_left(j)
        add_rect(slide, cl, top, cell_w, head_h, fill=Palette.NAVY)
        # step number badge
        bd = int(head_h * 0.52)
        add_rect(slide, cl + int(Pt(5)), int(top + (head_h - bd) / 2),
                 bd, bd, fill=Palette.ACCENT, shape=MSO_SHAPE.OVAL)
        add_text(slide, cl + int(Pt(5)), int(top + (head_h - bd) / 2),
                 bd, bd, str(j + 1), size=11, bold=True, color=Palette.WHITE,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, cl + bd + int(Pt(10)), top,
                 cell_w - bd - int(Pt(14)), head_h,
                 st.get("name", ""), size=11.5, bold=True, color=Palette.WHITE,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        # arrow chevron between stages → reads as forward motion
        if j < n - 1:
            aw = int(Pt(7))
            add_rect(slide, int(cl + cell_w - aw / 2),
                     int(top + (head_h - aw) / 2), aw, aw,
                     fill=Palette.GREY_400, shape=MSO_SHAPE.CHEVRON)

    # ── swimlanes: left label gutter + per-stage cells ────────────────────────
    lanes_y = top + head_h
    for li, (lane_label, key) in enumerate(lanes):
        ly = int(lanes_y + lane_h * li)
        # lane label (left gutter)
        add_text(slide, left, ly, label_w - int(Inches(0.12)), int(lane_h),
                 lane_label, size=10.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        # alternating very-light band so lanes read as rows
        band = Palette.GREY_100 if li % 2 == 0 else Palette.WHITE
        for j, st in enumerate(stages):
            cl = col_left(j)
            # cells share col_left/cell_w with the header chip → centers coincide
            txt = st.get(key, "")
            fill = band
            add_rect(slide, cl, ly + cell_pad, cell_w,
                     int(lane_h) - 2 * cell_pad, fill=fill,
                     line=Palette.GREY_200, line_w=Pt(0.75))
            if txt:
                add_text(slide, cl + int(Pt(5)), ly + cell_pad,
                         cell_w - int(Pt(10)), int(lane_h) - 2 * cell_pad, txt,
                         size=9.5, color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)

    # ── emotion line: connected markers across stages ─────────────────────────
    emo_y = top + head_h + int(lanes_h)
    add_text(slide, left, emo_y, label_w - int(Inches(0.12)), emo_h,
             emotion_name, size=10.5, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    emos = [float(st.get("emotion", 0)) for st in stages]
    emin, emax = min(emos), max(emos)
    span = (emax - emin) or 1.0
    pad_v = int(emo_h * 0.22)             # headroom so markers never clip the band
    plot_top = emo_y + pad_v
    plot_h = emo_h - 2 * pad_v
    valley = min(range(n), key=lambda i: emos[i])   # lowest-emotion stage

    def emo_xy(j):
        cx = col_center(j)            # dot sits at the stage-column center (under its header)
        frac = (emos[j] - emin) / span
        cy = int(plot_top + plot_h * (1.0 - frac))
        return cx, cy

    # faint baseline rule under the emotion band
    add_rect(slide, grid_x, int(emo_y + emo_h - Pt(0.6)), int(grid_w), Pt(1.2),
             fill=Palette.GREY_200)

    # segments first (so markers sit on top)
    pts = [emo_xy(j) for j in range(n)]
    for j in range(n - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, Pt(2.4), Palette.GREY_400)

    # markers + value chips
    mk = int(Inches(0.16))
    for j in range(n):
        cx, cy = pts[j]
        is_valley = (j == valley)
        color = Palette.ACCENT if is_valley else Palette.NAVY
        add_rect(slide, int(cx - mk / 2), int(cy - mk / 2), mk, mk,
                 fill=color, line=Palette.WHITE, line_w=Pt(1.5),
                 shape=MSO_SHAPE.OVAL)
        # score label above the marker (valley bold/accent to flag the low point)
        add_text(slide, int(cx - Inches(0.5)), int(cy - mk / 2 - Inches(0.26)),
                 Inches(1.0), Inches(0.24), f"{emos[j]:g}",
                 size=10, bold=is_valley,
                 color=Palette.ACCENT if is_valley else Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    if legend:
        # 감정선 is a LINE series → render its key as a connector line + marker dot
        # (grey line, navy dot = the series' default styling), not a square. The valley
        # is the lone ACCENT dot on the chart and is called out in the so-what, so a
        # separate 감정 최저점 square would be redundant.
        _legend_line_dot(slide, grid_x, int(top + height + Inches(0.06)),
                         emotion_name, Palette.GREY_400, Palette.NAVY)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "결제 단계에서 고객 감정이 급락하며 이탈이 집중된다",
                     kicker="고객 여정맵", source="출처: 예시 데이터 · 감정 점수 1~5")
    # 5단계 여정 + 감정선
    stages = [
        {"name": "탐색",   "actions": "니즈 인지·검색", "touchpoints": "검색·SNS 광고",
         "pains": "정보 과다", "emotion": 4.0},
        {"name": "비교",   "actions": "후기·가격 비교", "touchpoints": "비교 사이트·앱",
         "pains": "옵션 복잡", "emotion": 3.5},
        {"name": "결제",   "actions": "장바구니·결제", "touchpoints": "결제 페이지",
         "pains": "복잡한 절차·숨은 비용", "emotion": 1.8},
        {"name": "사용",   "actions": "수령·온보딩", "touchpoints": "앱·배송 안내",
         "pains": "초기 설정 난해", "emotion": 3.2},
        {"name": "재구매", "actions": "추천·재주문", "touchpoints": "멤버십·CS",
         "pains": "혜택 체감 낮음", "emotion": 4.3},
    ]
    add_journey_map(slide, MARGIN, Inches(1.95), Inches(8.1), Inches(4.5), stages)
    add_callout(slide, Inches(9.05), Inches(1.95), Inches(3.7), Inches(3.4),
                "결제 단계가 감정 최저점(1.8)이다. 절차 간소화와 비용 투명화로 "
                "이 구간의 이탈을 먼저 막아라.")
