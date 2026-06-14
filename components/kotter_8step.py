"""Kotter's 8-step change model — an ascending numbered staircase of change steps.

Kotter's canonical sequence reads as momentum building from the bottom-left to the
top-right: eight numbered steps climb a staircase, each a card with a number badge and a
short label, from "긴박감 조성"(create urgency) up to "변화 정착"(institute change). The steps
group into Kotter's three movements — 분위기 조성(create the climate) / 참여·실행(engage &
enable) / 변화 정착(implement & sustain) — shown as faint phase bands beneath the treads.
One step carries the message in ACCENT; the rest are muted navy/greys (data-ink discipline).
A thin ascending arrow runs under the treads so the upward direction of travel is unmistakable.
python-pptx has no staircase primitive, so each tread is a rectangle riser raised by its step
index and the connecting motion is a rotated-rectangle arrow.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)


def _arrow_segment(slide, x1, y1, x2, y2, thick, color):
    """A straight motion segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp




def _wrap_label(title):
    """Lay a short Korean label out one *word* per line — never mid-syllable.

    CJK text carries no intra-word spaces, so PowerPoint's word_wrap, given a narrow
    tread, will break a Korean word between any two syllables and leave a visible gap at
    every break, reading as blown-out letter spacing ('단 기 성 과 창 출'). Rather than
    feed word_wrap a too-wide string, we pre-break on the genuine word boundaries
    ourselves: each whitespace-delimited word goes on its own line, joined with hard
    newlines. word_wrap is then turned off at the call site, so each word renders whole on
    one line and is never split — multi-word labels stack by word, single words stay intact.
    """
    words = [w for w in str(title).split() if w]
    return "\n".join(words)


def _longest_word_len(title):
    """Glyph count of the longest whitespace-delimited word (drives auto-fit sizing)."""
    words = [w for w in str(title).split() if w]
    return max((len(w) for w in words), default=0)


def _add_label_lines(slide, x, y, w, h, text, size, bold, color):
    """A left-aligned, top-anchored label whose words sit one per line and never wrap.

    word_wrap is disabled so each pre-split word renders whole (no mid-syllable break /
    letter-spacing artifact). Extra word-lines are added as their own paragraphs.
    """
    box = add_text(slide, x, y, w, h, "", size=size, bold=bold, color=color,
                   align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    tf = box.text_frame
    tf.word_wrap = False
    lines = text.split("\n") or [""]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.name = FONT
        f.color.rgb = color
    return box


def _step_label(slide, x, y, w, h, num, title, num_color, title_color, accent):
    """A step tread label: a number badge (top) over a short word-wrapped title (below)."""
    pad = int(Pt(6))
    badge = int(Inches(0.34))
    # number badge — a small rounded square, filled in the step's own colour
    add_rect(slide, int(x + pad), int(y + pad), badge, badge, fill=num_color,
             line=Palette.WHITE, line_w=Pt(1), shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    add_text(slide, int(x + pad), int(y + pad), badge, badge, str(num), size=13,
             bold=True, color=Palette.WHITE, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    # title fills the rest of the tread, one word per line so breaks fall only on word
    # boundaries (never mid-syllable). Auto-fit the font down a touch when the longest
    # single word is long, so even a wide word still clears the tread on one line.
    tx = int(x + Pt(4))
    ty = int(y + pad + badge + Pt(3))
    box_w = int(w - Pt(4) - Pt(3))
    # tread width fits ~box_w / (glyph advance); shrink from 9.5pt only as needed,
    # floored at 8pt so it stays legible at projection size.
    longest = _longest_word_len(title)
    size = 9.5
    if longest > 0:
        fit = box_w / (longest * (Pt(1) * 0.92))   # ~0.92em advance per Hangul glyph
        size = max(8.0, min(9.5, fit))
    _add_label_lines(slide, tx, ty, box_w, int(h - (ty - y) - pad),
                     _wrap_label(title), size, accent, title_color)


def add_kotter_8step(slide, left, top, width, height, steps, highlight=4,
                     phases=None, colors=None):
    """Draw Kotter's 8-step change staircase inside the (left, top, width, height) box.

    steps: list of 8 short labels (str) for steps 1→8, drawn left→right and ascending.
        A list shorter/longer than 8 still tiles the full width.
    highlight: index of the step drawn in ACCENT (the message); the rest muted navy/grey.
    phases: optional list of (label, span) movement groups shown as faint bands under the
        treads, e.g. [("분위기 조성", 3), ("참여·실행", 3), ("변화 정착", 2)]. Spans should
        sum to len(steps); pass None to omit the phase band.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    n = max(1, len(steps))

    # ── vertical carve: a phase band along the bottom, the staircase above it ──
    band_h = int(Inches(0.42)) if phases else 0
    band_gap = int(Inches(0.14)) if phases else 0
    stair_h = height - band_h - band_gap
    stair_top = top
    band_top = top + stair_h + band_gap

    # ── tread geometry: each step is a column slice; risers climb by step index ─
    col_gap = int(Pt(6))
    col_w = (width - col_gap * (n - 1)) // n if n else width
    # the tread (card) height is constant; the lift between adjacent treads makes the climb.
    tread_h = int(min(Inches(1.5), stair_h * 0.46))
    # total vertical climb uses the room left over after one tread height, so the
    # top step's tread sits flush with the top and the bottom step with the bottom.
    climb = stair_h - tread_h
    step_lift = climb / max(1, (n - 1))

    mut = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
           Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]

    def col_x(i):
        return left + i * (col_w + col_gap)

    def tread_y(i):
        # step 0 sits at the bottom; each subsequent step lifts toward the top.
        return int(stair_top + climb - i * step_lift)

    # ── ascending motion arrow beneath the treads (direction of travel) ────────
    # a faint diagonal that climbs from the first tread's base to the last tread's base,
    # capped with an arrowhead so the upward sequence is unmistakable.
    riser_base = int(Pt(6))                       # thin riser foot under each tread
    a_y1 = int(tread_y(0) + tread_h + Pt(4))
    a_y2 = int(tread_y(n - 1) + tread_h + Pt(4))
    a_x1 = int(col_x(0) + col_w * 0.30)
    a_x2 = int(col_x(n - 1) + col_w * 0.70)
    _arrow_segment(slide, a_x1, a_y1, a_x2, a_y2, Pt(2.4), Palette.GREY_400)
    # arrowhead at the top-right end of the motion line
    head = int(Inches(0.16))
    ah = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                                int(a_x2 - head / 2), int(a_y2 - head / 2),
                                head, head)
    ah.shadow.inherit = False
    ah.fill.solid(); ah.fill.fore_color.rgb = Palette.GREY_400
    ah.line.fill.background()
    ah.rotation = 45

    # ── the eight treads, each a riser + a tread card with badge + label ───────
    for i in range(n):
        accent = (i == highlight)
        base = Palette.ACCENT if accent else mut[i % len(mut)]
        cx = col_x(i)
        ty = tread_y(i)

        # faint riser dropping from the tread down to the motion line — reads as a "stair".
        # the foot sits where this tread's centre projects onto the ascending arrow.
        riser_top = ty + tread_h
        riser_bottom = int(a_y1 + (a_y2 - a_y1)
                           * (col_x(i) + col_w / 2.0 - a_x1) / max(1, (a_x2 - a_x1)))
        if riser_bottom > riser_top:
            add_rect(slide, int(cx + col_w / 2.0 - riser_base / 2.0), riser_top,
                     riser_base, riser_bottom - riser_top, fill=Palette.GREY_200)

        # the tread card
        add_rect(slide, cx, ty, col_w, tread_h, fill=Palette.WHITE,
                 line=Palette.GREY_200, line_w=Pt(1))
        # a thin coloured top edge keys the card to its step colour (accent vs muted)
        add_rect(slide, cx, ty, col_w, int(Pt(4)), fill=base)
        label = steps[i] if i < len(steps) else ""
        title_color = Palette.ACCENT if accent else Palette.GREY_900
        _step_label(slide, cx, ty + int(Pt(4)), col_w, tread_h - int(Pt(4)),
                    i + 1, label, base, title_color, accent)

    # ── phase movement bands beneath the staircase ─────────────────────────────
    if phases:
        # rescale spans so the bands tile the staircase width exactly
        spans = [max(0.01, float(s)) for _, s in phases]
        tot = sum(spans)
        edges = [0.0]
        for s in spans:
            edges.append(edges[-1] + s / tot * n)
        for j, (plabel, _) in enumerate(phases):
            px0 = col_x(int(round(edges[j])))
            last = int(round(edges[j + 1])) - 1
            px1 = col_x(max(int(round(edges[j])), last)) + col_w
            bw = px1 - px0
            band_fill = Palette.GREY_100
            add_rect(slide, px0, band_top, bw, band_h, fill=band_fill)
            # a short accent tick at the band's left edge to segment the movements
            add_rect(slide, px0, band_top, int(Pt(3)), band_h,
                     fill=Palette.GREY_400)
            add_text(slide, px0 + int(Pt(8)), band_top, bw - int(Pt(8)), band_h,
                     plabel, size=10, bold=True, color=Palette.GREY_600,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "변화는 긴박감 조성에서 시작해 단기 성과를 거쳐 조직문화로 정착시킬 때 지속된다",
                     kicker="변화관리 프레임워크",
                     source="출처: 예시 데이터 · Kotter 8단계 변화")
    steps = [
        "긴박감 조성",
        "변화 주도연합 구축",
        "변화 비전 수립",
        "비전 전파·공유",
        "구성원 권한 위임",
        "단기 성과 창출",
        "성과 기반 가속화",
        "변화의 문화 정착",
    ]
    phases = [("분위기 조성", 3), ("참여·실행", 3), ("변화 정착", 2)]
    add_kotter_8step(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.3),
                     steps, highlight=5, phases=phases)
    add_legend(slide, MARGIN, Inches(6.5),
               ["핵심 단계", "기타 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.4),
                "6단계 단기 성과 창출이 변화의 동력을 좌우한다. 초기 6~12개월 내 "
                "가시적 성과를 설계해 저항을 줄이고 추진력을 확보하라.")
