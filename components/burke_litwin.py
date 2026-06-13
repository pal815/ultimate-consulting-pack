"""Burke-Litwin 변화 모델 — an open-system cascade of organizational change drivers.

The Burke-Litwin model reads top→bottom as a causal cascade: the EXTERNAL ENVIRONMENT
drives the TRANSFORMATIONAL factors (Leadership · Mission & Strategy · Culture), which
drive the TRANSACTIONAL factors (Structure · Systems · Management Practices · Work
Climate), which drive individual MOTIVATION, which finally drives PERFORMANCE. Each tier
is one horizontal band; the bands stack with a downward arrow between them so the
direction of causation is explicit. Because the model is an OPEN system, a single feedback
arrow runs up the right gutter (performance re-shapes the environment). PERFORMANCE is the
outcome the whole structure serves, so it alone carries the message in ACCENT; the driver
tiers recede to navy/greys (data-ink discipline), with the two transformational/
transactional groups bracketed and labelled in the left gutter. Self-contained autoshapes
(no native chart) so it always renders.

Tier spec — a list of tiers ordered TOP→BOTTOM. Each tier is a dict:
    {"factors": [str, ...],     # one box per factor, laid left→right across the band
     "group": str?,            # optional left-gutter bracket label spanning this + later tiers
     "kind": "env"|"transformational"|"transactional"|"motivation"|"performance"}
``kind`` only tunes default styling; the cascade is purely the list order.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


# Canonical Burke-Litwin tiers, top→bottom. `group` brackets the transformational and
# transactional blocks in the left gutter; `kind` picks the default fill ramp.
_TIERS = [
    {"kind": "env", "factors": ["외부 환경"]},
    {"kind": "transformational", "group": "변혁적 요인",
     "factors": ["리더십", "미션·전략", "조직 문화"]},
    {"kind": "transactional", "group": "거래적 요인",
     "factors": ["조직 구조", "시스템", "관리 관행", "업무 분위기"]},
    {"kind": "motivation", "factors": ["개인 동기부여"]},
    {"kind": "performance", "factors": ["개인 · 조직 성과"]},
]


def _factor_box(slide, x, y, w, h, label, fill, text_color, size=11, line=None):
    """One factor cell in a band: a filled rectangle with a centered bold label."""
    add_rect(slide, x, y, w, h, fill=fill, line=line or Palette.WHITE, line_w=Pt(1))
    add_text(slide, int(x + Pt(2)), y, int(w - Pt(4)), h, label, size=size, bold=True,
             color=text_color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_burke_litwin(slide, left, top, width, height, tiers=None, colors=None,
                     gutter=Inches(1.15), row_gap=Inches(0.28), feedback=True):
    """Draw the Burke-Litwin change cascade inside the (left, top, width, height) box.

    tiers: list of tier dicts ordered TOP→BOTTOM (see module docstring). Defaults to the
        canonical five-tier model (외부 환경 → 변혁적 요인 → 거래적 요인 → 동기부여 → 성과).
        Each tier's ``factors`` are spread evenly across one full-width band; ``group`` (if
        present) draws a bracket + label in the left gutter spanning from that tier down to
        the next group/single tier.
    gutter: width of the left gutter reserved for the transformational/transactional
        group brackets. row_gap: vertical gap between bands (holds the downward arrow).
    feedback: if True, draw the open-system feedback arrow up the right gutter
        (performance → environment), the signature of the Burke-Litwin model.

    The bottom (performance) tier is the ACCENT message; the driver tiers mute to
    navy/greys so the eye lands on the outcome the cascade produces.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    tiers = tiers or _TIERS
    gutter, row_gap = int(gutter), int(row_gap)
    n = max(1, len(tiers))

    # ── carve the box: a left gutter for group brackets, a right gutter for the
    # feedback arrow, and the band column between them where the tiers stack. ──
    fb_w = int(Inches(0.62)) if feedback else 0
    fb_gap = int(Inches(0.12)) if feedback else 0
    band_l = left + gutter
    band_r = left + width - fb_w - fb_gap
    band_w = band_r - band_l

    # each tier gets an equal-height band; the gaps between them carry the arrows.
    band_h = int((height - row_gap * (n - 1)) / n)

    # Default fill ramp by tier kind: the two driver groups read as navy / mid-grey
    # blocks (transformational darker, transactional lighter), env + motivation as quiet
    # neutral connectors, and performance as the lone ACCENT outcome.
    kind_fill = {
        "env": Palette.GREY_600,
        "transformational": Palette.NAVY,
        "transactional": Palette.GREY_600,
        "motivation": Palette.GREY_600,
        "performance": Palette.ACCENT,
    }
    kind_text = {
        "env": Palette.WHITE,
        "transformational": Palette.WHITE,
        "transactional": Palette.WHITE,
        "motivation": Palette.WHITE,
        "performance": Palette.WHITE,
    }

    # pre-compute each tier's top-y so arrows + brackets can reference exact bands.
    tier_y = [int(top + i * (band_h + row_gap)) for i in range(n)]

    cell_pad = int(Pt(3))                 # gap between adjacent factor cells in a band

    # ── downward cascade arrows BETWEEN bands (drawn first, behind the cells) ──
    # one centered down-arrow bridging each band to the next → the chain of causation.
    aw = int(Inches(0.34))                # arrow shaft width
    cx_band = int(band_l + band_w / 2)
    for i in range(n - 1):
        ay = tier_y[i] + band_h
        ah = tier_y[i + 1] - ay
        if ah > 0:
            add_rect(slide, int(cx_band - aw / 2), ay, aw, ah,
                     fill=Palette.GREY_400, shape=MSO_SHAPE.DOWN_ARROW)

    # ── factor bands ──────────────────────────────────────────────────────────
    for i, tier in enumerate(tiers):
        kind = tier.get("kind", "transactional")
        factors = tier.get("factors", [])
        m = max(1, len(factors))
        y = tier_y[i]
        cell_w = int((band_w - cell_pad * (m - 1)) / m)
        is_msg = (kind == "performance")
        fill = kind_fill.get(kind, Palette.GREY_600)
        tcol = kind_text.get(kind, Palette.WHITE)
        # single-factor tiers (env / motivation / performance) read as one strong full
        # band; multi-factor tiers split into equal cells. Performance gets a larger label.
        size = 13 if is_msg else (12 if m <= 2 else 11)
        for j, label in enumerate(factors):
            x = int(band_l + j * (cell_w + cell_pad))
            _factor_box(slide, x, y, cell_w, band_h, label, fill, tcol, size=size)

    # ── left-gutter group brackets: one accent-tinted vertical rule + rotated label
    # spanning each ``group`` from its tier down to the next group/single tier. ──
    group_idx = [i for i, t in enumerate(tiers) if t.get("group")]
    for gi, i in enumerate(group_idx):
        # this group spans from tier i down to (but not including) the next grouped tier.
        end = group_idx[gi + 1] if gi + 1 < len(group_idx) else None
        last = (end - 1) if end is not None else i  # default: just this tier
        # if there is no following group, the bracket still hugs only the grouped tier(s)
        # up to the next non-grouped boundary — for the canonical model each group is the
        # block of consecutive tiers it heads, so span to the tier before the next group.
        span_top = tier_y[i]
        span_bot = tier_y[last] + band_h
        bx = left + int(Pt(2))
        # thin vertical rule (the bracket spine)
        add_rect(slide, bx, span_top, int(Pt(2.6)), span_bot - span_top,
                 fill=Palette.GREY_400)
        # short ticks top & bottom so it reads as a brace
        tick = int(Inches(0.12))
        add_rect(slide, bx, span_top, tick, int(Pt(2.6)), fill=Palette.GREY_400)
        add_rect(slide, bx, span_bot - int(Pt(2.6)), tick, int(Pt(2.6)),
                 fill=Palette.GREY_400)
        # rotated group label up the gutter, between the box edge and the bracket spine
        lbl = tiers[i]["group"]
        lab = add_text(slide, int(left - Inches(0.02)),
                       int((span_top + span_bot) / 2 - Inches(0.5)),
                       Inches(1.0), Inches(1.0), lbl, size=10.5, bold=True,
                       color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                       anchor=MSO_ANCHOR.MIDDLE)
        lab.rotation = 270
        lab.text_frame.word_wrap = False

    # ── open-system feedback arrow: up the right gutter from performance → environment.
    # The signature of the Burke-Litwin model — performance reshapes the environment. ──
    if feedback:
        fb_x = band_r + fb_gap
        fb_top = tier_y[0] + int(band_h * 0.4)
        fb_bot = tier_y[n - 1] + int(band_h * 0.6)
        shaft = max(int(Pt(8)), int(fb_w * 0.42))
        # vertical shaft hugging the right edge
        add_rect(slide, int(fb_x + (fb_w - shaft) / 2), fb_top, shaft, fb_bot - fb_top,
                 fill=Palette.GREY_200)
        # up-arrow head at the top of the shaft (points back up to the environment)
        head = int(fb_w)
        add_rect(slide, int(fb_x + (fb_w - head) / 2), int(fb_top - head * 0.5),
                 head, int(head * 0.7), fill=Palette.GREY_200, shape=MSO_SHAPE.UP_ARROW)
        # rotated caption up the feedback shaft
        cap = add_text(slide, int(fb_x - Inches(0.2)), int((fb_top + fb_bot) / 2 - Inches(0.6)),
                       Inches(1.2), Inches(1.2), "피드백", size=9.5, bold=True,
                       color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                       anchor=MSO_ANCHOR.MIDDLE)
        cap.rotation = 270
        cap.text_frame.word_wrap = False

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "성과를 바꾸려면 시스템·관행이 아니라 리더십·미션·문화의 변혁적 요인부터 움직여야 한다",
                     kicker="Burke-Litwin 변화 모델",
                     source="출처: 예시 데이터 · Burke-Litwin Causal Model")
    # 외부 환경 → 변혁적 요인 → 거래적 요인 → 동기부여 → 성과 (top→bottom cascade)
    tiers = [
        {"kind": "env", "factors": ["외부 환경"]},
        {"kind": "transformational", "group": "변혁적 요인",
         "factors": ["리더십", "미션·전략", "조직 문화"]},
        {"kind": "transactional", "group": "거래적 요인",
         "factors": ["조직 구조", "시스템", "관리 관행", "업무 분위기"]},
        {"kind": "motivation", "factors": ["개인 동기부여"]},
        {"kind": "performance", "factors": ["개인 · 조직 성과"]},
    ]
    add_burke_litwin(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), tiers)
    add_legend(slide, MARGIN, Inches(6.55),
               ["변혁적 요인", "거래적 요인", "연결 요인", "성과(결과)"],
               [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.ACCENT])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "구조·시스템 같은 거래적 요인만 손대면 변화는 표면에 그친다. "
                "리더십·미션·문화의 변혁적 요인을 먼저 바꿔야 동기부여를 거쳐 "
                "성과로 이어지고, 그 성과가 다시 환경에 피드백된다.")
