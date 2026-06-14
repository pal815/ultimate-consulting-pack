"""AARRR 해적지표 — the pirate-metrics growth funnel (custom shapes).

Dave McClure's startup growth framework read top→bottom as a 5-stage funnel: Acquisition →
Activation → Retention → Referral → Revenue. Each stage is a centered tapered band whose width
shrinks with the cohort that survives to it, so the drop-off down the funnel is the dominant
visual. Every band carries its stage name (Korean + the AARRR letter) and the ONE metric that
defines it; the stage-to-stage conversion is annotated on the left and the metric value sits on
the right, so a partner reads both "how many" and "by what measure" at a glance. Following
data-ink discipline ONE stage carries the message in ACCENT (teal); the rest are muted
navy/greys. python-pptx has no funnel primitive, so each band is a plain centered rectangle.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The five AARRR stages: (AARRR letter, default Korean stage name).
_STAGES = [
    ("A", "획득"),
    ("A", "활성화"),
    ("R", "유지"),
    ("R", "추천"),
    ("R", "수익"),
]


def add_aarrr(slide, left, top, width, height, stages, highlight=None,
              min_frac=0.48, gap=Pt(6)):
    """Draw the AARRR pirate-metrics funnel inside the (left, top, width, height) box.

    stages: list of 5 dicts (Acquisition→Activation→Retention→Referral→Revenue), each
        {"name": str,          # stage name (Korean); defaults to the canonical 획득/활성화/…
         "metric": str,        # the metric that defines the stage (e.g. "신규 방문자")
         "value": int | str,   # the metric value; ints get thous-separated, str shown as-is
         "note": str}          # optional one-line caption under the value (e.g. period)
    highlight: index of the one stage filled in ACCENT (the message); the rest muted
        navy/greys. Pass None (default) to highlight the stage with the steepest drop-off.
    min_frac: width of the narrowest (last) band as a fraction of the full width — the funnel
        tapers linearly from full width at the top to min_frac at the bottom.

    Each band is centered; a left gutter shows the stage-to-stage conversion %, and a right
    gutter shows the metric name + value. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    n = max(1, len(stages))

    # carve a left gutter (conversion %) and right gutter (metric + value); the tapering
    # funnel bands live in the centre column between them.
    conv_w = int(Inches(0.92))            # left gutter: stage-to-stage conversion
    metric_w = int(Inches(2.35))          # right gutter: metric name + value
    band_left = left + conv_w
    band_w = width - conv_w - metric_w

    row = (height - gap * (n - 1)) // n   # one stage's vertical slot

    # values used both for the conversion math and (optionally) to pick the highlight
    vals = []
    for st in stages:
        v = st.get("value", 0)
        vals.append(float(v) if isinstance(v, (int, float)) else None)

    # auto-highlight = the stage with the steepest survival drop from the prior stage
    if highlight is None:
        worst, worst_conv = 0, 2.0
        for i in range(1, n):
            if vals[i] is not None and vals[i - 1]:
                c = vals[i] / vals[i - 1]
                if c < worst_conv:
                    worst_conv, worst = c, i
        highlight = worst

    # linear taper: band i (0-based) keeps frac of the full band width
    def band_frac(i):
        if n == 1:
            return 1.0
        return 1.0 - (1.0 - min_frac) * (i / (n - 1))

    prev_v = None
    for i, st in enumerate(stages):
        is_key = (i == highlight)
        letter, def_name = _STAGES[i] if i < len(_STAGES) else ("", "")
        name = st.get("name", def_name)

        bw = int(band_w * band_frac(i))
        bx = band_left + (band_w - bw) // 2
        by = top + i * (row + gap)

        fill = Palette.ACCENT if is_key else (Palette.NAVY if i % 2 == 0 else Palette.GREY_600)
        add_rect(slide, bx, by, bw, row, fill=fill)

        # ── AARRR letter badge at the band's left edge ────────────────────────
        bd = int(min(row * 0.62, Inches(0.46)))
        badge_fill = Palette.WHITE if is_key else Palette.ACCENT
        badge_txt = Palette.ACCENT if is_key else Palette.WHITE
        add_rect(slide, bx + int(Pt(7)), int(by + (row - bd) / 2), bd, bd,
                 fill=badge_fill, shape=MSO_SHAPE.OVAL)
        add_text(slide, bx + int(Pt(7)), int(by + (row - bd) / 2), bd, bd,
                 letter, size=13, bold=True, color=badge_txt,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # ── stage name on the band (white type on the dark/teal fill) ─────────
        # The funnel tapers, so on the narrowest bands the text column shrinks.
        # Shrink the name font when room is tight and keep it on ONE line
        # (word_wrap off) so labels like "수익 · Revenue" don't break after the
        # middle-dot and orphan "Revenue" onto a second line.
        name_x = bx + int(Pt(7)) + bd + int(Pt(8))
        name_w = bw - bd - int(Pt(24))
        name_size = (14 if name_w >= int(Inches(1.5))
                     else 13 if name_w >= int(Inches(1.15))
                     else 12 if name_w >= int(Inches(0.95)) else 11)
        name_box = add_text(slide, name_x, by, name_w, row, name,
                            size=name_size, bold=True, color=Palette.WHITE,
                            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        name_box.text_frame.word_wrap = False

        # ── left gutter: stage-to-stage conversion vs. the prior stage ────────
        if i > 0 and prev_v and vals[i] is not None:
            conv = 100.0 * vals[i] / prev_v
            add_text(slide, left, by, conv_w - int(Inches(0.12)), row,
                     f"{conv:.0f}%", size=12, bold=True, color=Palette.GREY_600,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

        # ── right gutter: the metric that defines the stage + its value ───────
        mx = band_left + band_w + int(Inches(0.18))
        val = st.get("value", "")
        val_txt = f"{val:,}" if isinstance(val, int) else str(val)
        # metric label (quiet, top)
        add_text(slide, mx, by + int(Pt(2)), metric_w - int(Inches(0.18)),
                 int(row * 0.42), st.get("metric", ""), size=10.5, bold=False,
                 color=Palette.GREY_600, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        # the value (big), key stage in ACCENT so it pops in the gutter too
        add_text(slide, mx, by + int(row * 0.40), metric_w - int(Inches(0.18)),
                 int(row * 0.42), val_txt, size=17, bold=True,
                 color=Palette.ACCENT if is_key else Palette.INK,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        note = st.get("note", "")
        if note:
            add_text(slide, mx, by + int(row * 0.80), metric_w - int(Inches(0.18)),
                     int(row * 0.22), note, size=8.5, color=Palette.GREY_400,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

        if vals[i] is not None:
            prev_v = vals[i]

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "활성화에서 유지로 넘어가는 구간의 이탈이 가장 커 성장의 병목이다",
                     kicker="AARRR 해적지표", source="출처: 예시 데이터 · Pirate Metrics · 좌측 %=직전 단계 대비 전환율")
    # 5단계 + 지표 (Acquisition→Activation→Retention→Referral→Revenue)
    stages = [
        {"name": "획득 · Acquisition",  "metric": "신규 방문자",   "value": 50000, "note": "월간"},
        {"name": "활성화 · Activation", "metric": "가입 완료",     "value": 18000, "note": "핵심 행동 1회"},
        {"name": "유지 · Retention",    "metric": "30일 재방문",   "value": 5400,  "note": "리텐션"},
        {"name": "추천 · Referral",     "metric": "친구 초대",     "value": 1300,  "note": "바이럴"},
        {"name": "수익 · Revenue",      "metric": "유료 전환",     "value": 760,   "note": "결제 고객"},
    ]
    # highlight 유지(Retention): the action title & callout call out the 활성화→유지 drop
    add_aarrr(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages, highlight=2)
    add_legend(slide, MARGIN, Inches(6.55),
               ["핵심 병목 단계", "퍼널 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "활성화→유지 전환이 30%에 그쳐 가장 큰 이탈이 발생한다. "
                "온보딩과 초기 가치 전달을 개선해 이 구간을 먼저 끌어올려라.")
