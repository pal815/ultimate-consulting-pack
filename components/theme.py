"""Design tokens + shared helpers for the consulting-deck chart library.

Change PALETTE / FONT here ONCE to re-skin every chart and every slide. The whole library
reads from this module so a client rebrand is a one-file edit.
"""
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── Canvas: 16:9 widescreen ───────────────────────────────────────────────
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN = Inches(0.55)
CONTENT_TOP = Inches(1.65)        # first content row, below the action-title band
CONTENT_W = SLIDE_W - 2 * MARGIN

# ── Palette: restrained consulting style ──────────────────────────────────
# One navy, one accent for the "so-what" series, greys for everything else.
class Palette:
    INK      = RGBColor(0x14, 0x18, 0x26)   # titles
    NAVY     = RGBColor(0x0B, 0x1F, 0x3A)   # primary structural
    ACCENT   = RGBColor(0x00, 0x86, 0x8C)   # teal — highlights the message series
    ACCENT2  = RGBColor(0xD8, 0x6A, 0x1C)   # secondary highlight (use sparingly)
    POS      = RGBColor(0x3E, 0x82, 0x68)   # waterfall increase (muted green, less dated)
    NEG      = RGBColor(0xB4, 0x55, 0x4B)   # waterfall decrease (softened brick)
    GREY_900 = RGBColor(0x33, 0x33, 0x33)
    GREY_600 = RGBColor(0x6B, 0x6F, 0x76)
    GREY_400 = RGBColor(0xA9, 0xAD, 0xB4)
    GREY_200 = RGBColor(0xD7, 0xDA, 0xDF)
    GREY_100 = RGBColor(0xEF, 0xF1, 0xF4)
    WHITE    = RGBColor(0xFF, 0xFF, 0xFF)

# Stacked-series order: first = highlight, rest = muted (data-ink discipline)
SERIES = [Palette.ACCENT, Palette.NAVY, Palette.GREY_400, Palette.GREY_600,
          Palette.ACCENT2, Palette.GREY_200]

FONT = "Arial"          # safe cross-platform; swap to a client font in one place
FONT_TITLE = "Arial"


# ── Contrast helpers — pick legible text colour for any fill (theme-safe) ──
def lum(rgb):
    """Perceptual luminance 0..1 of an RGBColor. Used to decide white vs dark text."""
    return (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) / 255.0


def ink_on(fill, dark=None, light=None):
    """Return a text colour that reads on `fill`: white on dark fills, dark ink on light.
    Theme-safe — works for any firm accent (yellow, lime, purple, …) without hard-coded sets."""
    return (light or Palette.WHITE) if lum(fill) < 0.52 else (dark or Palette.GREY_900)


# ── Slide helpers ─────────────────────────────────────────────────────────
def set_widescreen(prs):
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def blank_slide(prs):
    """A blank slide (layout 6 in the default template)."""
    return prs.slides.add_slide(prs.slide_layouts[6])


def add_text(slide, left, top, width, height, text, size=12, bold=False,
             color=Palette.GREY_900, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
             font=FONT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = font
    f.color.rgb = color
    return box


def add_rect(slide, left, top, width, height, fill=None, line=None,
             line_w=Pt(0.75), shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, int(left), int(top), int(width), int(height))
    sp.shadow.inherit = False
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = line_w
    return sp


def add_action_title(slide, title, kicker=None, source=None):
    """Standard action-title band: optional eyebrow kicker, the takeaway sentence,
    a refined rule (thin grey hairline + a short accent tick), and an optional source
    line at the foot. The hairline-plus-tick replaces a heavy full-width colored bar —
    it keeps the brand cue while letting the title breathe (less clunk, more partner-grade)."""
    if kicker:
        add_text(slide, MARGIN, Inches(0.36), CONTENT_W, Inches(0.26),
                 kicker.upper(), size=10.5, bold=True, color=Palette.ACCENT)
    # adaptive size so a long action title wraps cleanly to 2 lines instead of orphaning
    # a single trailing syllable on a third line (CONTENT_W ≈ 12.2in fits ~40 Korean
    # glyphs at 22pt). Drop a step for longer takeaways.
    tlen = len(title)
    tsize = 22 if tlen <= 36 else 20 if tlen <= 50 else 18
    add_text(slide, MARGIN, Inches(0.60), CONTENT_W, Inches(0.88),
             title, size=tsize, bold=True, color=Palette.INK, anchor=MSO_ANCHOR.TOP)
    # thin full-width hairline …
    rule_y = Inches(1.5)
    add_rect(slide, MARGIN, rule_y, CONTENT_W, Pt(0.75), fill=Palette.GREY_200)
    # … with a short accent tick at the left, vertically centered on the hairline
    add_rect(slide, MARGIN, rule_y - Pt(1.1), Inches(0.82), Pt(3), fill=Palette.ACCENT)
    if source:
        # GREY_600 (not 400): a footnote/source line is often load-bearing (axis defs, sample
        # sizes, disclosures) and must clear ~4.5:1 contrast at projection size.
        add_text(slide, MARGIN, SLIDE_H - Inches(0.38), CONTENT_W, Inches(0.28),
                 source, size=9, color=Palette.GREY_600)


def add_callout(slide, left, top, width, height, text, label="시사점"):
    """A so-what callout with an accent left bar. The bar hugs the text height (not the
    full box), and the label defaults to Korean to avoid all-caps Latin kerning artifacts."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    # estimate wrapped text height so the accent bar matches the content, not the whole box
    char_w = int(Pt(12.5) * 0.95)                       # ~one Korean glyph advance
    cpl = max(8, (width - int(Inches(0.2))) // char_w)  # chars per line
    lines = max(1, (len(text) + cpl - 1) // cpl)
    content_h = int(Inches(0.34)) + lines * int(Pt(12.5) * 1.5)
    bar_h = min(height, content_h + int(Inches(0.06)))
    add_rect(slide, left, top, Pt(1.6), bar_h, fill=Palette.ACCENT)
    add_text(slide, left + Inches(0.14), top, width - Inches(0.14), Inches(0.26),
             label, size=10, bold=True, color=Palette.ACCENT)
    add_text(slide, left + Inches(0.14), top + Inches(0.3),
             width - Inches(0.1), height - Inches(0.3),
             text, size=12, color=Palette.GREY_900)


def add_legend(slide, left, top, names, colors, swatch=Pt(10), gap=Inches(0.2), size=10):
    """Inline legend: colored swatch + label, laid left→right. Labels never wrap
    (Korean-aware width + word_wrap off), so multi-syllable labels stay on one line."""
    x = int(left)
    for name, color in zip(names, colors):
        add_rect(slide, x, int(top) + Pt(2), swatch, swatch, fill=color)
        x += int(swatch) + int(Inches(0.08))
        w = int(Inches(0.12) + Inches(0.17) * len(name))   # wide enough for Hangul glyphs
        tb = add_text(slide, x, top, w, Inches(0.3), name, size=size, color=Palette.GREY_600)
        tb.text_frame.word_wrap = False
        x += w + int(gap)
