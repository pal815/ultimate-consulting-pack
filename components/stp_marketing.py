"""STP marketing — Segmentation → Targeting → Positioning as a narrowing funnel.

The canonical STP sequence reads top→bottom as a market that is progressively narrowed:
SEGMENTATION breaks the whole market into groups (the widest band), TARGETING selects which
segments to serve (narrower), and POSITIONING defines the single distinctive place the offer
occupies in the chosen customers' minds (the narrowest band). Each band is a centered bar whose
width shrinks at every step, so the silhouette reads as a funnel; a thin downward arrow between
bands carries the flow. POSITIONING is the end-state message and takes the one teal ACCENT; the
upstream steps recede to navy/grey (data-ink discipline). Each band carries a numbered Korean
title with an English gloss, and a short descriptor sits in the right gutter joined by a leader.

Labels are overlaid as separate centered textboxes so a two-line caption never crowds the bar.
"""
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _band_label(slide, x, y, w, h, idx, title, sub, color, sub_color):
    """A centered band caption: step number, bold Korean title, muted English gloss."""
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"{idx}.  {title}"
    r.font.size = Pt(14); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(9.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return box


def add_stp(slide, left, top, width, height, steps=None, colors=None,
            highlight=2, top_frac=1.0, bot_frac=0.52, gap=Pt(18)):
    """Draw the STP funnel (Segmentation → Targeting → Positioning) inside the box.

    steps: list of 3 items, ordered top→bottom (Segmentation, Targeting, Positioning).
        Each item is a str (title) or a tuple (title, sub) or (title, sub, desc):
          title — the step name drawn inside the band (bold, with its step number)
          sub   — optional English gloss under the title
          desc  — optional short descriptor shown in the right gutter with a leader rule
        Defaults to a realistic Korean 3-step example when None.
    highlight: index drawn in ACCENT (default 2 = Positioning, the end-state message);
        the upstream steps recede to navy/grey.
    top_frac / bot_frac: band width (as a fraction of the funnel column) at the top and
        bottom of the funnel; bands interpolate linearly between them so each step is
        narrower than the one above — the narrowing that defines the framework.
    gap: vertical gap between bands (also where the connecting arrow sits).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    if steps is None:
        steps = [
            ("시장 세분화", "Segmentation", "전체 시장을 니즈·인구·행동 기준으로 의미 있는 집단으로 분할"),
            ("표적 시장 선정", "Targeting", "세분 시장의 매력도와 자사 적합도를 평가해 공략 대상 선택"),
            ("포지셔닝", "Positioning", "표적 고객의 인식 속에 차별적 위치를 정의하고 마케팅 믹스 정렬"),
        ]
    n = len(steps)

    # ── normalize to (title, sub, desc) triples ──────────────────────────────
    norm = []
    have_desc = False
    for s in steps:
        if isinstance(s, (tuple, list)):
            title = s[0]
            sub = s[1] if len(s) > 1 else None
            desc = s[2] if len(s) > 2 else None
        else:
            title, sub, desc = s, None, None
        if desc:
            have_desc = True
        norm.append((title, sub, desc))

    # ── carve a right gutter for the descriptors (only when some step has one) ──
    desc_w = int(min(width * 0.34, Inches(3.0))) if have_desc else 0
    desc_gap = int(Inches(0.2)) if have_desc else 0
    fun_w = width - desc_w - desc_gap        # width the funnel itself spans
    cx = left + fun_w // 2                    # the funnel's vertical centerline

    # ── each step gets an equal-height band; widths shrink top→bottom on one ramp ──
    row = (height - gap * (n - 1)) // n
    mut = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400]

    def w_at(i):
        frac = top_frac + (bot_frac - top_frac) * (i / (n - 1)) if n > 1 else top_frac
        return int(fun_w * frac)

    prev_bottom = None
    for i, (title, sub, desc) in enumerate(norm):
        bw = w_at(i)
        x = cx - bw // 2
        y = top + i * (row + gap)
        is_msg = (i == highlight)
        fill = Palette.ACCENT if is_msg else mut[i % len(mut)]

        add_rect(slide, x, y, bw, row, fill=fill, line=Palette.WHITE, line_w=Pt(1.25))
        _band_label(slide, x, y, bw, row, i + 1, title, sub,
                    Palette.WHITE, Palette.GREY_200)

        # ── descriptor in the right gutter + a leader rule from the band edge ──
        if have_desc and desc:
            cy = int(y + row / 2)
            edge_x = x + bw
            dx = left + fun_w + desc_gap
            add_rect(slide, edge_x, int(cy - Pt(0.6)),
                     max(int(Pt(2)), dx - edge_x), Pt(1.2),
                     fill=Palette.ACCENT if is_msg else Palette.GREY_400)
            add_text(slide, dx, y, desc_w, row, desc, size=10.5,
                     color=Palette.ACCENT if is_msg else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

        # ── narrowing-flow connector: a thin arrow down the centerline into the
        # next (narrower) band, so the eye is pulled down the funnel ──────────
        if prev_bottom is not None:
            cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                            cx, prev_bottom, cx, y)
            cn.line.color.rgb = Palette.GREY_400
            cn.line.width = Pt(1.5)
            try:
                cn.line.fill.solid()
                cn.line.fill.fore_color.rgb = Palette.GREY_400
            except Exception:
                pass
        prev_bottom = y + row

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "막연한 전체 시장이 아니라 표적 고객 인식 속 차별적 위치를 겨냥해야 한다",
                     kicker="STP 마케팅", source="출처: 예시 데이터 · Segmentation·Targeting·Positioning")
    steps = [
        ("시장 세분화", "Segmentation",
         "전체 시장을 니즈·인구·행동 기준으로 의미 있는 집단으로 분할"),
        ("표적 시장 선정", "Targeting",
         "세분 시장의 매력도와 자사 적합도를 평가해 공략 대상 선택"),
        ("포지셔닝", "Positioning",
         "표적 고객 인식 속 차별적 위치를 정의하고 마케팅 믹스를 정렬"),
    ]
    add_stp(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), steps, highlight=2)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "세분화·표적 선정을 건너뛴 포지셔닝은 공허하다. 매력적인 표적을 먼저 "
                "좁힌 뒤, 그 고객 인식 속 한 자리를 분명히 차지하라.")
