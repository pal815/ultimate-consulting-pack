"""Hofstede 문화차원 (Hofstede's Cultural Dimensions) — 6 national-culture scores on a 0–100 scale.

One horizontal row per dimension (Power Distance, Individualism, Motivation/MAS, Uncertainty
Avoidance, Long-term Orientation, Indulgence). Each row is a light 0–100 track carrying grouped
bars for up to two countries plotted on the same scale, so the length of each bar reads as the
score and the gap between the two bars reads as the cultural distance. The first country carries
the message and gets the ACCENT fill; the comparison country is muted NAVY. End-of-bar value
labels and a shared 0 / 50 / 100 reference make the absolute scores legible (data-ink discipline).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_legend,
                    add_action_title, add_callout, MARGIN, FONT)

# Canonical six dimensions (label + short code), in Hofstede's conventional order.
DIMENSIONS = [
    ("권력거리", "PDI"),
    ("개인주의", "IDV"),
    ("동기(성취지향)", "MAS"),
    ("불확실성 회피", "UAI"),
    ("장기지향", "LTO"),
    ("쾌락추구", "IVR"),
]


def _add_dim_label(slide, left, top, width, height, label, code):
    """Right-aligned dimension label: bold Korean name + a regular-weight code in
    parens, e.g. "동기(성취지향)  (MAS)".

    The code run is deliberately NON-bold. PowerPoint's PNG rasterizer mis-spaces
    some bold-Arial Latin clusters at this size, splitting a short code like "MAS"
    into "MA S" (and even "UAI" into "UA I"); rendering the code in regular weight
    is artifact-free for every code and reads cleanly as a secondary token. The two
    runs share one right-aligned, no-wrap textbox so the code never wraps off-line.
    """
    box = slide.shapes.add_textbox(int(left), int(top), int(width), int(height))
    tf = box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    name_run = p.add_run()
    name_run.text = "{}  ".format(label)
    f = name_run.font
    f.size = Pt(11); f.bold = True; f.name = FONT; f.color.rgb = Palette.GREY_900
    code_run = p.add_run()
    code_run.text = "({})".format(code)
    cf = code_run.font
    cf.size = Pt(11); cf.bold = False; cf.name = FONT; cf.color.rgb = Palette.GREY_600
    return box


def add_hofstede(slide, left, top, width, height, scores, dims=None,
                 country_a="한국", country_b="미국", value_fmt="{:.0f}",
                 label_w=Inches(2.3), legend=True):
    """Draw Hofstede's six cultural dimensions as grouped 0–100 score bars.

    scores: list of (a, b) — one tuple per dimension, on a 0–100 scale. ``b`` may be
    ``None`` to plot a single country. ``dims`` overrides the default dimension labels
    (list of (label, code)); it is truncated/padded to match ``scores``. The first
    country uses ACCENT (the message series), the second is muted NAVY. ``label_w`` is
    the left dimension-name gutter. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)
    dims = (dims or DIMENSIONS)[:len(scores)]
    has_b = any(b is not None for _, b in scores)

    # plotting band sits to the right of the dimension-name gutter, with a right value gutter
    value_w = int(Inches(0.62))
    track_x = left + label_w
    track_w = width - label_w - value_w
    # fixed 0–100 scale; reserve a gutter so a full-100 bar + its label never clips
    inner = int(track_w * 0.90)

    def xlen(v):
        return int(inner * max(0.0, min(100.0, v)) / 100.0)

    n = len(scores)
    row_h = height // n
    # two bars per row (country A on top, B below) sharing the row; single-country = one fat bar
    if has_b:
        bar_h = int(row_h * 0.30)
        gap = int(row_h * 0.06)
        block_h = bar_h * 2 + gap
    else:
        bar_h = int(row_h * 0.40)
        gap = 0
        block_h = bar_h
    lbl_w = int(Inches(0.5))

    # ── shared 0 / 50 / 100 reference grid behind the bars ───────────────────
    for frac in (0.0, 0.5, 1.0):
        gx = track_x + int(inner * frac)
        add_rect(slide, gx, top, Pt(1.0), height, fill=Palette.GREY_200)
        add_text(slide, gx - int(Inches(0.3)), top + height + int(Pt(2)),
                 int(Inches(0.6)), Inches(0.22), "{:.0f}".format(frac * 100),
                 size=9, color=Palette.GREY_400, align=PP_ALIGN.CENTER)

    for i, ((label, code), pair) in enumerate(zip(dims, scores)):
        a = pair[0]
        b = pair[1] if len(pair) > 1 else None
        y = top + i * row_h
        by = y + (row_h - block_h) // 2

        # light track the full 0–100 width so partial bars read against the max
        add_rect(slide, track_x, by, inner, block_h, fill=Palette.GREY_100)

        # country A bar — ACCENT (carries the message)
        wa = max(int(Pt(1.5)), xlen(a))
        add_rect(slide, track_x, by, wa, bar_h, fill=Palette.ACCENT)
        add_text(slide, track_x + wa + int(Pt(4)), by - int(Pt(1)), lbl_w, bar_h,
                 value_fmt.format(a), size=9.5, bold=True, color=Palette.ACCENT,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # country B bar — muted NAVY (the comparison)
        if b is not None:
            wb = max(int(Pt(1.5)), xlen(b))
            yb = by + bar_h + gap
            add_rect(slide, track_x, yb, wb, bar_h, fill=Palette.NAVY)
            add_text(slide, track_x + wb + int(Pt(4)), yb - int(Pt(1)), lbl_w, bar_h,
                     value_fmt.format(b), size=9.5, bold=True, color=Palette.NAVY,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # dimension name + code in the left gutter
        _add_dim_label(slide, left, y, label_w - int(Inches(0.14)), row_h,
                       label, code)

    if legend and has_b:
        add_legend(slide, track_x, top - int(Inches(0.34)),
                   [country_a, country_b], [Palette.ACCENT, Palette.NAVY])
    elif legend:
        add_legend(slide, track_x, top - int(Inches(0.34)),
                   [country_a], [Palette.ACCENT])

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "한국은 집단주의·불확실성 회피가 강해, 미국식 성과주의의 직수입은 마찰을 부른다",
                     kicker="Hofstede 문화차원: 한국 vs 미국",
                     source="출처: 예시 데이터 (Hofstede 6-D 모델, 0–100)")
    # (권력거리, 개인주의, 동기, 불확실성 회피, 장기지향, 쾌락추구) — (한국, 미국)
    scores = [
        (60, 40),   # PDI
        (18, 91),   # IDV
        (39, 62),   # MAS
        (85, 46),   # UAI
        (100, 26),  # LTO
        (29, 68),   # IVR
    ]
    add_hofstede(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                 scores, country_a="한국", country_b="미국")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "개인주의(18 vs 91)와 장기지향(100 vs 26)의 격차가 가장 크다. "
                "개인 성과급보다 팀 단위 보상과 장기 육성 트랙으로 현지화하라.")
