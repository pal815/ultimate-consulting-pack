"""Harvey balls — ordinal 0–100% scoring marks, and an assessment scorecard.

A Harvey ball is rendered with the standard geometric-shape glyphs ○ ◔ ◑ ◕ ● (0/25/50/75/
100%). Glyphs are renderer-stable, scale by font size, and take any color — far more reliable
across PowerPoint/LibreOffice than autoshape pie-wedge geometry. Use for qualitative scoring
across options × criteria (the classic consulting scorecard).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt, Inches
from .theme import Palette, add_text, add_rect

_GLYPH_FONT = "Segoe UI Symbol"
# fraction thresholds -> glyph (5-point ordinal scale, standard for Harvey balls)
_LEVELS = [(0.125, "○"),   # ○ empty
           (0.375, "◔"),   # ◔ quarter
           (0.625, "◑"),   # ◑ half
           (0.875, "◕"),   # ◕ three-quarter
           (1.01,  "●")]   # ● full


def _glyph(f):
    for thr, ch in _LEVELS:
        if f < thr:
            return ch
    return "●"


def add_harvey_ball(slide, left, top, size, fraction, color=None, ring=None, line_w=None):
    """Draw one Harvey ball centered in a `size`×`size` (EMU) box. `fraction` in [0,1].
    `ring`/`line_w` are accepted for API compatibility and ignored by the glyph renderer."""
    color = color or Palette.NAVY
    f = max(0.0, min(1.0, float(fraction)))
    ch = _glyph(f)
    pt = float(size) / 12700.0            # EMU -> points (diameter)
    box_w = int(size * 1.9)               # padded box so the glyph never clips
    cx = int(left) + int(size) // 2
    cy = int(top) + int(size) // 2
    box = slide.shapes.add_textbox(cx - box_w // 2, cy - box_w // 2, box_w, box_w)
    tf = box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ch
    r.font.size = Pt(pt * 1.35)
    r.font.name = _GLYPH_FONT
    r.font.color.rgb = color
    return box


def add_scorecard(slide, left, top, width, options, criteria, scores,
                  ball=Pt(16), row_h=Inches(0.62), label_w=None, recommend=None):
    """An options × criteria assessment table with Harvey balls.

    options:  list[str]                 (rows)
    criteria: list[str]                 (columns)
    scores:   dict[str, list[float]]    option -> fraction per criterion (0..1)
    recommend: option name to highlight as the recommendation (optional)
    """
    left, top, width = int(left), int(top), int(width)
    label_w = int(label_w) if label_w else int(Inches(2.8))
    col_w = (width - label_w) // max(1, len(criteria))
    ball = int(ball)

    # header row
    for j, crit in enumerate(criteria):
        cx = left + label_w + j * col_w
        add_text(slide, cx, top, col_w, Inches(0.5), crit, size=10.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER)
    body_y = top + int(Inches(0.55))

    for i, opt in enumerate(options):
        ry = body_y + i * int(row_h)
        is_rec = (recommend is not None and opt == recommend)
        if i % 2 == 0:
            add_rect(slide, left, ry, width, int(row_h), fill=Palette.GREY_100)
        if is_rec:
            add_rect(slide, left, ry, width, int(row_h), fill=None,
                     line=Palette.ACCENT, line_w=Pt(1.5))
            add_rect(slide, left, ry, Pt(3.2), int(row_h), fill=Palette.ACCENT)
        add_text(slide, left + int(Inches(0.16)), ry, label_w - int(Inches(0.24)), int(row_h),
                 opt, size=12, bold=is_rec,
                 color=(Palette.ACCENT if is_rec else Palette.GREY_900),
                 anchor=MSO_ANCHOR.MIDDLE)
        row_scores = scores.get(opt, [])
        for j, crit in enumerate(criteria):
            frac = row_scores[j] if j < len(row_scores) else 0.0
            cx = left + label_w + j * col_w + (col_w - ball) // 2
            cy = ry + (int(row_h) - ball) // 2
            add_harvey_ball(slide, cx, cy, ball, frac,
                            color=(Palette.ACCENT if is_rec else Palette.NAVY))
    return body_y + len(options) * int(row_h)
