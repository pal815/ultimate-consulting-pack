"""Roadmap timeline — a horizontal time axis with phased waves, each with bullets + milestones.

A planning artefact that reads left→right: a month/quarter time axis runs across the top, and
3–5 PHASE cards sit beneath it, each spanning its slice of the axis (width ∝ duration). Every
card has a coloured header (phase title + duration), a short bullet list of the workstreams in
that phase, and milestone DIAMONDS pinned to the axis at the phase boundaries. One phase carries
the message in ACCENT; the rest are muted navy/greys (data-ink discipline). An optional "today"
marker drops a vertical rule through the axis so the reader sees where the plan stands.
python-pptx has no rich-list primitive, so bullets are paragraphs in one text frame.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect, add_action_title,
                    add_callout, MARGIN)


def _legend(slide, left, top, keys, swatch=Pt(10), gap=Inches(0.2), size=10):
    """Inline legend that supports a per-key glyph SHAPE, so a marker key can render
    as the DIAMOND (milestone) or OVAL (today) it actually is on the axis — rather than
    a square that collapses two dark keys into one. Layout matches theme.add_legend.

    keys: list of (label, color) or (label, color, shape) tuples.
    """
    x = int(left)
    for key in keys:
        name, color = key[0], key[1]
        shape = key[2] if len(key) > 2 else MSO_SHAPE.RECTANGLE
        # any non-rectangle glyph (diamond milestone, oval today) carries the same white
        # hairline as its on-axis marker, so the legend key and the axis object read as
        # the same thing; plain phase squares stay a flat filled swatch.
        glyph = shape != MSO_SHAPE.RECTANGLE
        add_rect(slide, x, int(top) + int(Pt(2)), int(swatch), int(swatch), fill=color,
                 line=Palette.WHITE if glyph else None,
                 line_w=Pt(1.0) if glyph else Pt(0.75), shape=shape)
        x += int(swatch) + int(Inches(0.08))
        w = int(Inches(0.12) + Inches(0.17) * len(name))   # wide enough for Hangul glyphs
        tb = add_text(slide, x, top, w, Inches(0.3), name, size=size,
                      color=Palette.GREY_600)
        tb.text_frame.word_wrap = False
        x += w + int(gap)

_MONTHS_KO = ["1월", "2월", "3월", "4월", "5월", "6월",
              "7월", "8월", "9월", "10월", "11월", "12월"]

# Single source of truth for the "today" marker tone. A mid-grey reads as a neutral
# reference rule (not a data series) and stays luminance-distinct from the near-black
# NAVY "후속 단계" swatch, so the two never collapse into one in the legend. Both the
# on-axis marker and the legend swatch bind to THIS token, so they can never drift apart.
TODAY_COLOR = Palette.GREY_600


def _bullets(slide, left, top, width, height, items, color=Palette.GREY_900,
             size=10, bold=False):
    """A tight bulleted list rendered as paragraphs in one text frame."""
    box = slide.shapes.add_textbox(int(left), int(top), int(width), int(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(3)
        r = p.add_run()
        r.text = "•  " + it
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = FONT
        r.font.color.rgb = color
    return box


def add_roadmap(slide, left, top, width, height, phases, months=18,
                month_labels=None, today=None, highlight=0, colors=None,
                axis_label="개월"):
    """Draw a phased roadmap inside the (left, top, width, height) box.

    phases: list of dicts, one per phase (left→right)
        {"name": str,                       # phase title (header band)
         "tag": str?,                        # short eyebrow, e.g. "Phase 1" / "Foundation"
         "span": float,                      # duration in months (sets the card width)
         "bullets": [str, ...]?,             # workstreams shown inside the card
         "milestone": str?}                  # label for the diamond at this phase's END
    months: total length of the time axis (defaults to 18). If it does not match the sum of
        spans, spans are rescaled to fill the axis so the cards always tile the full width.
    month_labels: optional list[str] for the axis ticks (defaults to 1월..N월, wrapping).
    today: optional float month index → a labeled "오늘" marker (neutral-grey riser +
        round cap + label) dropped through the axis, matching the legend's 오늘 key.
    highlight: index of the phase drawn in ACCENT (the message); the rest muted navy/grey.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    n = max(1, len(phases))
    months = max(1, int(months))

    # ── axis geometry: a thin time-axis band on top, the phase cards beneath ──
    axis_h = int(Inches(0.62))            # month ticks + quarter labels
    gap_h = int(Inches(0.30))             # breathing room between axis and cards (milestones live here)
    axis_y = top
    cards_top = top + axis_h + gap_h
    avail_h = height - axis_h - gap_h     # vertical room the box gives the cards
    col_w = width / months                # EMU per month on the shared axis

    def mx(m):
        """month index → x in EMU (clamped to the plot)."""
        m = max(0.0, min(float(m), months))
        return int(left + col_w * m)

    # ── time axis: faint month ticks, emphasised quarter boundaries + labels ──
    axis_rule_y = axis_y + axis_h
    add_rect(slide, left, int(axis_y + Inches(0.28)), width, int(Inches(0.30)),
             fill=Palette.GREY_100)
    for m in range(months + 1):
        x = mx(m)
        is_q = (m % 3 == 0)
        gx = x - (int(Pt(0.5)) if is_q else 0)
        add_rect(slide, gx, int(axis_y + Inches(0.28)),
                 max(1, int(Pt(1.0) if is_q else Pt(0.5))), int(Inches(0.30)),
                 fill=Palette.GREY_400 if is_q else Palette.GREY_200)
    # month labels under each tick
    labels = month_labels or [_MONTHS_KO[i % 12] for i in range(months)]
    for m in range(months):
        add_text(slide, mx(m), int(axis_y + Inches(0.30)), int(col_w),
                 int(Inches(0.24)), labels[m] if m < len(labels) else "", size=8,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER)
    # quarter labels above the axis when the span is full quarters
    if months % 3 == 0:
        for q in range(months // 3):
            qx = mx(q * 3)
            add_text(slide, qx, axis_y, int(col_w * 3), int(Inches(0.26)),
                     f"Q{q + 1}", size=9.5, bold=True, color=Palette.GREY_900,
                     align=PP_ALIGN.CENTER)
    # axis baseline
    add_rect(slide, left, axis_rule_y, width, Pt(1.4), fill=Palette.GREY_400)

    # ── rescale phase spans so the cards always tile the full axis exactly ────
    spans = [max(0.01, float(p.get("span", 1))) for p in phases]
    total = sum(spans)
    scale = months / total
    edges = [0.0]
    for s in spans:
        edges.append(edges[-1] + s * scale)        # cumulative month boundaries

    card_gap = int(Pt(5))                 # gap between adjacent cards
    head_h = int(Inches(0.78))            # coloured header band height
    mut = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
           Palette.NAVY]

    # ── card height hugs the content (header + tallest bullet list) ───────────
    # bullets render at 9.5pt with ~3pt after each line; budget per line + body
    # padding (top Pt(6) + bottom Pt(12) in the body block below).
    max_bullets = max((len(p.get("bullets", [])) for p in phases), default=0)
    body_h = int(Pt(6)) + max_bullets * int(Inches(0.235)) + int(Pt(12))
    cards_h = head_h + body_h if max_bullets else head_h + int(Inches(0.30))
    cards_h = min(avail_h, cards_h)       # never overflow the allotted box

    for i, p in enumerate(phases):
        accent = (i == highlight)
        base = Palette.ACCENT if accent else mut[i % len(mut)]
        x0 = mx(edges[i])
        x1 = mx(edges[i + 1])
        cx = x0 + (card_gap if i > 0 else 0)
        cw = max(int(Inches(0.6)), x1 - cx - (card_gap if i < n - 1 else 0))

        # full card outline (very light) so each phase reads as a contained block
        add_rect(slide, cx, cards_top, cw, cards_h, fill=Palette.WHITE,
                 line=Palette.GREY_200, line_w=Pt(1))

        # ── header band: tag eyebrow + phase title + duration ────────────────
        add_rect(slide, cx, cards_top, cw, head_h, fill=base)
        pad = int(Pt(8))
        tag = p.get("tag")
        title = p.get("name", "")
        span_m = spans[i]
        span_txt = f"{span_m:g}{axis_label}"
        if tag:
            add_text(slide, cx + pad, cards_top + int(Pt(5)), cw - 2 * pad,
                     int(Inches(0.22)), tag, size=8.5, bold=True,
                     color=Palette.GREY_200 if not accent else Palette.WHITE,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            ttop = cards_top + int(Inches(0.27))
            th = head_h - int(Inches(0.27))
        else:
            ttop = cards_top
            th = head_h
        add_text(slide, cx + pad, ttop, cw - 2 * pad, th, title, size=12,
                 bold=True, color=Palette.WHITE, align=PP_ALIGN.LEFT,
                 anchor=MSO_ANCHOR.MIDDLE)
        # duration chip, bottom-right of the header
        add_text(slide, cx + pad, cards_top + head_h - int(Inches(0.26)),
                 cw - 2 * pad, int(Inches(0.22)), span_txt, size=8.5, bold=True,
                 color=Palette.GREY_200 if not accent else Palette.WHITE,
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM)

        # ── body: bulleted workstreams ───────────────────────────────────────
        bullets = p.get("bullets", [])
        if bullets:
            by = cards_top + head_h + int(Pt(6))
            _bullets(slide, cx + pad, by, cw - 2 * pad,
                     cards_h - head_h - int(Pt(12)), bullets,
                     color=Palette.GREY_900,
                     size=9.5, bold=accent)

        # ── milestone diamond pinned to the axis at this phase's END edge ─────
        ms = p.get("milestone")
        if ms:
            mxp = mx(edges[i + 1])
            d = int(Inches(0.17))
            mcy = int(axis_rule_y - d / 2)
            # bind to the theme ACCENT (not ACCENT2): ACCENT2 maps to magenta under the
            # EY/KPMG gold/olive recolors and clashes; ACCENT always tracks the firm tone.
            # the legend milestone key uses NAVY, so keep non-highlight diamonds NAVY too.
            add_rect(slide, int(mxp - d / 2), mcy, d, d,
                     fill=Palette.ACCENT if accent else Palette.NAVY,
                     line=Palette.WHITE, line_w=Pt(1.25), shape=MSO_SHAPE.DIAMOND)
            # milestone label sits just above the diamond, on the axis band
            add_text(slide, int(mxp - Inches(0.95)), int(axis_y + Inches(0.0)),
                     int(Inches(1.9)), int(Inches(0.24)), ms, size=8.5, bold=True,
                     color=Palette.ACCENT if accent else Palette.GREY_600,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM)

    # ── today marker: a labeled "오늘" rule so it MATCHES the legend key ──────────
    # the legend lists an "오늘" swatch; a bare riser line gave the reader nothing to
    # match it to. Draw the riser + a small round cap + the "오늘" label, all in the
    # shared TODAY_COLOR (single source of truth with the legend swatch) so the on-axis
    # marker and the legend key are unmistakably the same object.
    if today is not None:
        tx = mx(today)
        riser_top = int(axis_y + Inches(0.24))
        add_rect(slide, int(tx - Pt(1.0)), riser_top, int(Pt(2.0)),
                 cards_top - riser_top, fill=TODAY_COLOR)
        # round cap pinned to the axis baseline so the marker reads as an object, not a stray rule
        cap = int(Inches(0.12))
        add_rect(slide, int(tx - cap / 2), int(axis_rule_y - cap / 2), cap, cap,
                 fill=TODAY_COLOR, line=Palette.WHITE, line_w=Pt(1.0),
                 shape=MSO_SHAPE.OVAL)
        # "오늘" label tucked just below the cap, in the gap band above the cards
        add_text(slide, int(tx - Inches(0.45)), int(axis_rule_y + Inches(0.04)),
                 int(Inches(0.9)), int(Inches(0.2)), "오늘", size=8.5, bold=True,
                 color=TODAY_COLOR, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "전환 로드맵은 기반 구축에서 확장까지 18개월에 걸쳐 단계적으로 추진한다",
                     kicker="실행 로드맵", source="출처: 예시 데이터 · 18개월 3단계")
    phases = [
        {"name": "기반 구축", "tag": "1단계", "span": 6,
         "bullets": ["데이터 통합·DW 구축", "핵심 KPI 정의", "파일럿 팀 구성"],
         "milestone": "DW 오픈"},
        {"name": "역량 확보", "tag": "2단계", "span": 6,
         "bullets": ["분석 모델 고도화", "프로세스 자동화", "현업 교육·내재화"],
         "milestone": "자동화 1차"},
        {"name": "전사 확장", "tag": "3단계", "span": 6,
         "bullets": ["전 부문 롤아웃", "성과 측정·정산", "운영 거버넌스 안착"],
         "milestone": "전사 적용"},
    ]
    add_roadmap(slide, MARGIN, Inches(2.05), Inches(8.05), Inches(4.05),
                phases, months=18, today=4.5, highlight=0)
    _legend(slide, MARGIN, Inches(6.4),
            [("핵심 단계", Palette.ACCENT),
             ("후속 단계", Palette.NAVY),
             ("마일스톤", Palette.NAVY, MSO_SHAPE.DIAMOND),
             # bind to the SAME token the on-axis today marker uses, and render it as a
             # round dot so it can never be mistaken for the near-black NAVY square swatch.
             ("오늘", TODAY_COLOR, MSO_SHAPE.OVAL)])
    add_callout(slide, Inches(9.05), Inches(2.05), Inches(3.7), Inches(3.2),
                "기반 구축(Phase 1)이 6개월 차 DW 오픈으로 마무리돼야 "
                "이후 역량 확보·전사 확장이 지연 없이 이어진다.")
