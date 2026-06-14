"""마케팅 퍼널 — the customer-journey funnel narrowing through 5 stages (custom shapes).

The canonical marketing funnel read top→bottom: Awareness → Consideration → Conversion →
Loyalty → Advocacy. Prospects enter wide at the top (Awareness) and the audience narrows at
every step as customers drop off, so the shrinking width down the funnel is the dominant
visual. Each stage is a centered band whose width is proportional to the cohort that survives
to it; every band carries its stage name (한글 + English) and its volume, while the right
gutter spells out the DROP-OFF to the next stage (how many are lost and the surviving
conversion %) so a partner reads both "how many remain" and "how many we lose" at a glance.
Following data-ink discipline ONE stage carries the message in ACCENT (teal); the rest are
muted navy/greys. python-pptx has no funnel primitive, so each band is a plain centered
rectangle and the funnel taper comes from the value-proportional widths.
"""
from math import sqrt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The five marketing-funnel stages: (default Korean name, English name).
_STAGES = [
    ("인지", "Awareness"),
    ("고려", "Consideration"),
    ("전환", "Conversion"),
    ("충성", "Loyalty"),
    ("옹호", "Advocacy"),
]


def add_marketing_funnel(slide, left, top, width, height, stages, highlight=None,
                         min_frac=0.18, gap=Pt(6)):
    """Draw the 5-stage marketing funnel inside the (left, top, width, height) box.

    stages: list of dicts (Awareness→Consideration→Conversion→Loyalty→Advocacy), each
        {"name": str,          # Korean stage name; defaults to the canonical 인지/고려/…
         "en": str,            # optional English sub-label on the band
         "value": int}         # the cohort volume at this stage (drives the band width)
        Bands are centered and their width is proportional to value, so the outer edges trace
        the funnel taper and the stage-to-stage drop-off reads directly off the geometry.
    highlight: index of the one stage filled in ACCENT (the message); the rest muted
        navy/greys. Pass None (default) to highlight the stage with the steepest drop-off.
    min_frac: floor on the narrowest band's width as a fraction of the full band width, so the
        last stage stays readable even when its value is tiny relative to the top. Kept low so
        the late-stage bands keep tapering instead of all flattening onto the floor.

    A right gutter spells out the DROP-OFF from each band to the next (lost count + surviving
    conversion %). Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    n = max(1, len(stages))

    # carve a right gutter for the drop-off annotations; the tapering funnel bands live in the
    # centre column to the left of it.
    drop_w = int(Inches(2.45))            # right gutter: lost count + surviving conversion %
    band_w = width - drop_w
    band_cx = left + band_w // 2          # the funnel's vertical centerline

    row = (height - gap * (n - 1)) // n   # one stage's vertical slot

    # volumes drive both the band widths and the drop-off math
    vals = [float(st.get("value", 0)) for st in stages]
    vmax = max(vals) or 1.0

    # auto-highlight = the stage with the steepest survival drop from the prior stage
    if highlight is None:
        worst, worst_conv = 0, 2.0
        for i in range(1, n):
            if vals[i - 1]:
                c = vals[i] / vals[i - 1]
                if c < worst_conv:
                    worst_conv, worst = c, i
        highlight = worst

    # band width follows a gentle sqrt of the value ratio (not raw value): a linear map plus a
    # high floor would clamp every small late-stage cohort to the same width and kill the taper,
    # so the funnel would stop narrowing below the top. sqrt compresses the huge top→bottom span
    # enough that the steep late-stage drop-off still reads as visibly different widths, while a
    # low min_frac floor only guards the very narrowest band's label legibility.
    def band_width(v):
        frac = sqrt(max(0.0, v) / vmax)       # non-linear taper keeps small bands distinct
        frac = max(min_frac, min(1.0, frac))
        return int(band_w * frac)

    for i, st in enumerate(stages):
        is_key = (i == highlight)
        def_kr, def_en = _STAGES[i] if i < len(_STAGES) else ("", "")
        name = st.get("name", def_kr)
        en = st.get("en", def_en)

        bw = band_width(vals[i])
        bx = band_cx - bw // 2            # center each band on the funnel centerline
        by = top + i * (row + gap)

        # ONE stage carries the message in ACCENT; every other band is a single muted navy so it
        # matches the lone "퍼널 단계" legend swatch (no stray grey band without a legend entry).
        fill = Palette.ACCENT if is_key else Palette.NAVY
        add_rect(slide, bx, by, bw, row, fill=fill)

        # ── stage label on the band: 한글 name + volume, English sub-line below ──
        val_txt = f"{int(vals[i]):,}"
        lbl = f"{name}   {val_txt}"
        if en:
            add_text(slide, bx, int(by + row * 0.16), bw, int(row * 0.42), lbl,
                     size=13, bold=True, color=Palette.WHITE,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)
            add_text(slide, bx, int(by + row * 0.56), bw, int(row * 0.30), en,
                     size=9.5, bold=False, color=Palette.GREY_200,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        else:
            add_text(slide, bx, by, bw, row, lbl, size=13, bold=True,
                     color=Palette.WHITE, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)

        # ── right gutter: the DROP-OFF from this band to the next ──────────────
        # placed in the inter-band gap so the arrow visually sits between the two stages.
        if i < n - 1 and vals[i]:
            lost = int(vals[i] - vals[i + 1])
            conv = 100.0 * vals[i + 1] / vals[i]
            steep = (i + 1 == highlight)          # this is the drop INTO the key stage
            gx = left + band_w + int(Inches(0.20))
            gy = by + int(row * 0.52)             # straddle the gap to the next band
            gh = row + gap
            # lost count (quiet, with a downward marker so "drop-off" reads instantly)
            add_text(slide, gx, gy, drop_w - int(Inches(0.20)), int(gh * 0.5),
                     f"▼  {lost:,} 이탈", size=10.5, bold=False,
                     color=Palette.NEG if steep else Palette.GREY_600,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
            # surviving conversion % (the headline number; key drop pops in ACCENT)
            add_text(slide, gx, gy + int(gh * 0.42), drop_w - int(Inches(0.20)),
                     int(gh * 0.5), f"{conv:.0f}% 전환", size=12, bold=True,
                     color=Palette.ACCENT if steep else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "인지에서 고려로 넘어가는 구간의 이탈이 가장 커 퍼널 상단이 병목이다",
                     kicker="마케팅 퍼널", source="출처: 예시 데이터 · Marketing Funnel · 우측 %=직전 단계 대비 전환율")
    # 5단계 + 수치 (Awareness→Consideration→Conversion→Loyalty→Advocacy)
    stages = [
        {"name": "인지", "en": "Awareness",     "value": 100000},
        {"name": "고려", "en": "Consideration", "value": 32000},
        {"name": "전환", "en": "Conversion",    "value": 9600},
        {"name": "충성", "en": "Loyalty",       "value": 5800},
        {"name": "옹호", "en": "Advocacy",      "value": 2400},
    ]
    # highlight 고려(Consideration): the action title & callout call out the 인지→고려 drop
    add_marketing_funnel(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                         stages, highlight=1)
    add_legend(slide, MARGIN, Inches(6.55),
               ["핵심 병목 단계", "퍼널 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "인지 고객의 68%가 고려 단계로 넘어가기 전에 이탈한다. "
                "상단 메시지와 타게팅을 정교화해 이 구간의 전환율부터 끌어올려라.")
