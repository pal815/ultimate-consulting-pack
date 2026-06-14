"""Porter value chain — support activities (top rows) over a primary-activity arrow band.

The classic strategy framework: SUPPORT activities run as full-width stacked rows across the
top (they underpin everything), and PRIMARY activities form a left→right chevron sequence
below, flowing into a MARGIN wedge on the right edge — the message that coordinated activities
produce margin. One primary activity carries the message in ACCENT; the rest are muted
navy/greys, and the support rows are quiet greys (data-ink discipline).

Labels are overlaid as separate centered textboxes (not the shapes' own text frames) so the
chevron arrowhead/notch never clips a Korean+English caption.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _autoshape(slide, shape, x, y, w, h, fill, adj=None):
    """A filled, white-outlined autoshape with shadow off (no text).

    `adj` overrides the single arrowhead-depth handle on CHEVRON/PENTAGON; a smaller
    value yields a shallower head and a wider straight body for the label.
    """
    sp = slide.shapes.add_shape(shape, int(x), int(y), int(w), int(h))
    sp.shadow.inherit = False
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1)
    if adj is not None and len(sp.adjustments):
        sp.adjustments[0] = adj
    return sp


def _label(slide, x, y, w, h, title, sub, color, sub_color, size, rotation=0, wrap=True):
    """A centered two-line label (bold title + muted sub) overlaid on a shape body.
    Pass wrap=False for rotated labels so a short CJK title (e.g. '마진') stays on one
    line instead of shattering into stacked syllables after the 270° spin."""
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    r.font.size = Pt(size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = sub
        r2.font.size = Pt(9); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    if rotation:
        box.rotation = rotation
    return box


def add_value_chain(slide, left, top, width, height, primary, support,
                    colors=None, highlight=0, margin_label="마진", margin_sub="Margin",
                    overlap=Pt(10), gap=Pt(4)):
    """Draw Porter's value chain inside the (left, top, width, height) box.

    primary: list[str] or list[(title, sub)] — the primary-activity chevron sequence
             (left→right), e.g. inbound logistics → operations → … → service.
    support: list[str] or list[(title, sub)] — support-activity rows stacked across the top.
    highlight: index into `primary` drawn in ACCENT (the message); the rest muted navy/grey.
    margin_label/margin_sub: the right-edge Margin wedge caption.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    overlap = int(overlap); gap = int(gap)
    ns, np_ = len(support), len(primary)

    # ── carve the box: a Margin wedge on the right, the activity block on the left ──
    # The wedge gets its own column with a visible gutter so it never sits on the band.
    wedge_w = int(min(width * 0.15, Inches(1.5)))
    wedge_gap = int(Inches(0.18))
    block_w = width - wedge_w - wedge_gap

    # vertical split: support rows on top, primary chevron band below.
    sup_band_frac = min(0.5, 0.18 + 0.10 * ns)        # grows a little with row count
    sup_h = int(height * sup_band_frac)
    pri_h = height - sup_h - gap

    # ── support activities: full-width stacked rows (one quiet support grey) ───
    # Legend semantics: support activities are a SINGLE grey. Every support row uses
    # the same Palette.GREY_600 so none reads as navy (a primary colour) or drifts
    # lighter — the band must be unambiguously "support".
    row_h = (sup_h - gap * (ns - 1)) // ns if ns else sup_h
    for i, act in enumerate(support):
        y = top + i * (row_h + gap)
        title, sub = act if isinstance(act, (tuple, list)) else (act, None)
        add_rect(slide, left, y, block_w, row_h, fill=Palette.GREY_600,
                 line=Palette.WHITE, line_w=Pt(1))
        # Sublabel sits on GREY_600; GREY_200 is too faint there, so use GREY_100
        # (near-white) for a legible sublabel on every row, incl. the lightest "R&D · IT".
        # stacked title+sub when the row is tall enough, else a single inline line
        if sub and row_h > int(Inches(0.5)):
            _label(slide, left, y, block_w, row_h, title, sub,
                   Palette.WHITE, Palette.GREY_100, 11.5)
        else:
            _label(slide, left, y, block_w, row_h,
                   (f"{title}  ·  {sub}" if sub else title), None,
                   Palette.WHITE, Palette.GREY_100, 11.5)

    # ── primary activities: interlocking chevron sequence (navy, one ACCENT) ──
    pri_top = top + sup_h + gap
    seg_w = (block_w + overlap * (np_ - 1)) // np_ if np_ else block_w
    # Shallow the arrowhead so each chevron keeps a wide straight body for its label.
    # The depth (`head`) is also the depth of the left V-notch on a CHEVRON; a smaller
    # value pulls that notch back so a centred caption is not bitten by it.
    adj = 0.18
    head = int(pri_h * adj)              # arrowhead/notch horizontal depth at this adjustment
    pad = int(Pt(2))                     # extra clearance so no glyph kisses the notch tip
    x = left
    for i, act in enumerate(primary):
        is_first = (i == 0)
        shape = MSO_SHAPE.PENTAGON if is_first else MSO_SHAPE.CHEVRON
        # Legend semantics: every primary activity is navy except the one highlight (teal).
        # No grey chevrons — grey belongs to the support band only.
        fill = Palette.ACCENT if i == highlight else Palette.NAVY
        _autoshape(slide, shape, x, pri_top, seg_w, pri_h, fill, adj=adj)
        title, sub = act if isinstance(act, (tuple, list)) else (act, None)
        # Centre the label on the *visible body*, not the bounding box. A CHEVRON's
        # body runs from the notch tip (x+head) to the arrowhead tip (x+seg_w); a
        # PENTAGON (first segment) has a flat left edge so its body starts at x. Place
        # the box left edge past the notch (+pad) and mirror it about the body centre,
        # so the centred caption clears the V-notch and reads centred on the chevron.
        body_l = x + (0 if is_first else head) + pad
        body_c = x + ((0 if is_first else head) + seg_w) / 2.0
        half = body_c - body_l
        _label(slide, int(body_l), pri_top, max(int(Inches(0.5)), int(2 * half)), pri_h,
               title, sub, Palette.WHITE, Palette.GREY_200, 11)
        x += seg_w - overlap

    # ── Margin wedge: a right-pointing pentagon spanning the full height ──────
    # Charcoal GREY_900 (not navy) so it reads distinct from the navy "기타 본원적 활동"
    # activities in the legend, while keeping teal the slide's only accent; margin is an
    # outcome of the activities, not a second highlighted message.
    wx = left + block_w + wedge_gap
    w_adj = 0.5
    _autoshape(slide, MSO_SHAPE.PENTAGON, wx, top, wedge_w, height, Palette.GREY_900,
               adj=w_adj)
    # caption reads up the wedge body (rotated 270°). A rotated textbox spins about its
    # own center, so center a tall box over the straight body (left of the arrowhead).
    w_head = int(wedge_w * w_adj)
    body_w = max(int(Inches(0.5)), wedge_w - w_head)
    bcx = wx + body_w / 2.0           # center of the straight body
    bcy = top + height / 2.0
    box_w, box_h = height, body_w     # pre-rotation footprint (swapped by the 270° spin)
    _label(slide, int(bcx - box_w / 2), int(bcy - box_h / 2), box_w, box_h,
           margin_label, margin_sub, Palette.WHITE, Palette.WHITE, 13,
           rotation=270, wrap=False)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "운영 효율화가 마진을 끌어올리는 핵심 가치활동이다",
                     kicker="가치사슬 분석", source="출처: 예시 데이터 · Porter Value Chain")
    primary = [
        ("구매 물류", "Inbound"),
        ("운영", "Operations"),
        ("출하 물류", "Outbound"),
        ("마케팅·영업", "Sales"),
        ("서비스", "Service"),
    ]
    support = [
        ("기업 인프라", "재무 · 기획 · 법무"),
        ("인적자원 관리", "HR"),
        ("기술 개발", "R&D · IT"),
    ]
    add_value_chain(slide, MARGIN, Inches(2.15), Inches(8.05), Inches(4.15),
                    primary, support, highlight=1)
    add_legend(slide, MARGIN, Inches(6.5),
               ["핵심 활동", "기타 본원적 활동", "지원 활동", "마진"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_600, Palette.GREY_900])
    add_callout(slide, Inches(9.05), Inches(2.15), Inches(3.7), Inches(3.4),
                "본원적 활동 중 운영이 원가의 가장 큰 비중을 차지한다. 운영 효율화에 "
                "투자를 집중해 마진을 직접 개선하라.")
