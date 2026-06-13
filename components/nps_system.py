"""NPS(순추천지수) 체계 — the Net Promoter framework as one composition bar (custom shapes).

Reichheld's premise: ask "0–10, how likely are you to recommend us?" and split respondents into
three groups by score — Detractors (0–6), Passives (7–8), Promoters (9–10) — then the NPS is simply
%Promoters − %Detractors. Here a single horizontal bar is segmented by each group's SHARE so segment
LENGTH reads as that group's % of respondents; the lone ACCENT (teal) marks Promoters — the value
the company is built on — while Detractors sit in NEG red and Passives in a quiet grey, so the eye
weighs the engine against the drag. Each segment carries its 0–10 score band, group name, and share;
the headline NPS score (Promoters − Detractors) is shown large below with its own arithmetic
spelled out. All self-contained autoshapes (no native chart) so it always renders inside its box.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical three NPS groups, left→right by ascending score band:
# (ko_label, en_caption, score-band caption). Detractors first, Promoters last.
_GROUPS = [
    ("비추천 고객", "Detractors", "0–6점"),
    ("중립 고객",   "Passives",   "7–8점"),
    ("추천 고객",   "Promoters",  "9–10점"),
]


def add_nps(slide, left, top, width, height, dist, colors=None, min_seg=0.07):
    """Draw the NPS(순추천지수) 체계 inside the (left, top, width, height) box.

    dist: (detractors, passives, promoters) — each group's SHARE of respondents.
        Values may be fractions that sum to 1.0 (0.18, 0.34, 0.48) or integer percents
        (18, 34, 48); they are normalized either way. Segment LENGTH = that group's %.
    colors: optional 3-tuple overriding (Detractors, Passives, Promoters) fills; defaults
        to NEG red / grey / ACCENT teal so Promoters carry the lone highlight.
    min_seg: minimum visual width per segment (as a share of the bar) so a tiny group's
        label still fits; widths are renormalized after enforcing the floor.

    Layout — the composition bar fills the upper area; the headline NPS score
    (Promoters − Detractors) and its arithmetic sit below. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or (Palette.NEG, Palette.GREY_400, Palette.ACCENT)

    # Normalize the three shares to fractions summing to 1.0 (accepts % or fractions).
    raw = [max(0.0, float(v)) for v in dist]
    tot = sum(raw) or 1.0
    fr = [v / tot for v in raw]
    det, pas, pro = fr
    nps = int(round((pro - det) * 100))          # NPS = %Promoters − %Detractors

    # Enforce a minimum drawable width per segment, then renormalize so they still tile
    # exactly across the bar — keeps a small group's in-bar label legible.
    wf = [max(min_seg, v) for v in fr]
    wtot = sum(wf)
    wf = [v / wtot for v in wf]

    # ── vertical rhythm: the bar sits up top; the score block fills the lower band ──
    # The under-segment label block is split into three explicit rows (KO name /
    # EN caption / score band) so even the narrowest segment's label can't wrap
    # and collide with the score band beneath it.
    bar_h = int(height * 0.30)
    bar_top = top
    band_top = top + bar_h + int(Inches(0.10))    # label block under the bar
    band_h = int(Inches(0.62))                    # three stacked label rows
    row_ko = int(band_h * 0.40)                   # KO group name
    row_en = int(band_h * 0.30)                   # EN caption
    row_band = band_h - row_ko - row_en           # 0–10 score band
    score_top = band_top + band_h + int(Inches(0.30))
    score_h = top + height - score_top

    # ── the composition bar: three segments, width ∝ share, tiled left→right ──
    seg_x = []
    x = left
    for i, frac in enumerate(wf):
        # last segment absorbs rounding so the bar ends exactly at left+width
        w = (left + width - x) if i == len(wf) - 1 else int(width * frac)
        seg_x.append((x, w))
        fill = colors[i]
        add_rect(slide, x, bar_top, w, bar_h, fill=fill, line=Palette.WHITE, line_w=Pt(1.5))
        # in-bar share label — white on the dark teal/red, dark on the light grey
        on_dark = fill in (Palette.ACCENT, Palette.NAVY, Palette.NEG, Palette.GREY_600)
        add_text(slide, x, bar_top, w, bar_h, f"{fr[i] * 100:.0f}%",
                 size=15, bold=True, color=Palette.WHITE if on_dark else Palette.INK,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        x += w

    # ── under each segment: KO name / EN caption / 0–10 score band on three rows ──
    # Three explicit non-overlapping rows (rather than one "KO · EN" string) so the
    # narrowest segment's label can't word-wrap onto the score band beneath it.
    for (sx, sw), (ko, en, band) in zip(seg_x, _GROUPS):
        add_text(slide, sx, band_top, sw, row_ko, ko,
                 size=10.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, sx, band_top + row_ko, sw, row_en, en,
                 size=9.5, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, sx, band_top + row_ko + row_en, sw, row_band, band,
                 size=9.5, bold=False, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── headline NPS score: the lone big number, left-anchored, with arithmetic ──
    add_text(slide, left, score_top, int(width * 0.42), int(Inches(0.30)),
             "NPS  =  추천 − 비추천", size=12, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, left, score_top + int(Inches(0.26)), int(width * 0.42),
             score_h - int(Inches(0.26)), f"{nps:+d}", size=56, bold=True,
             color=Palette.ACCENT, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # the arithmetic, set beside the big number so the derivation is explicit
    eq_x = left + int(width * 0.44)
    eq_w = left + width - eq_x
    add_text(slide, eq_x, score_top + int(Inches(0.04)), eq_w, int(Inches(0.34)),
             f"추천 고객 {pro * 100:.0f}%  −  비추천 고객 {det * 100:.0f}%",
             size=13, bold=True, color=Palette.GREY_900,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, eq_x, score_top + int(Inches(0.40)), eq_w, score_h - int(Inches(0.40)),
             "−100 ~ +100 범위 · 중립 고객(7–8점)은 점수에서 제외",
             size=10, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "추천 고객이 비추천 고객을 28%p 앞서 NPS는 +28로 우량 구간에 진입했다",
                     kicker="NPS(순추천지수) 체계", source="출처: 예시 데이터 · 응답 1,200명")
    # 분포(비추천/중립/추천) + NPS 점수 — 추천 고객이 lone ACCENT
    add_nps(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
            dist=(0.20, 0.32, 0.48))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "추천 고객(48%)이 비추천 고객(20%)을 크게 앞서 NPS +28을 기록했다. "
                "중립 고객 32%를 추천 고객으로 전환하면 점수가 빠르게 상승하니, "
                "이들의 불만 요인을 우선 해소하라.")
