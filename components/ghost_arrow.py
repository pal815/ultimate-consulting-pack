"""Ghost arrow + chevron flow — direction, sequence, and momentum.

- add_ghost_arrow: a large faint directional arrow used as a background "momentum" cue that
  content sits on top of.
- add_chevron_flow: a horizontal process band of interlocking chevrons (left -> right), each
  a labelled step in one argument.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import Palette, add_text


def add_ghost_arrow(slide, left, top, width, height, fill=None, text=None):
    """A big, faint right-pointing arrow. Place BEHIND content as a directional backdrop."""
    fill = fill or Palette.GREY_100
    sp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, int(left), int(top),
                                int(width), int(height))
    sp.shadow.inherit = False
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    sp.line.fill.background()
    if text:
        tf = sp.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = Palette.GREY_600
    return sp


def add_chevron_flow(slide, left, top, width, height, steps, colors=None,
                     overlap=Pt(10), highlight_last=True):
    """steps: list[str] (or list of (title, sub) tuples). Renders interlocking chevrons."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    n = len(steps)
    overlap = int(overlap)
    seg_w = (width + overlap * (n - 1)) // n
    if colors is None:
        # navy → accent gradient by position
        base = [Palette.NAVY, Palette.GREY_600, Palette.GREY_600, Palette.ACCENT]
        colors = [Palette.NAVY] * n
        for i in range(n):
            colors[i] = Palette.ACCENT if (highlight_last and i == n - 1) else (
                Palette.NAVY if i == 0 else Palette.GREY_600)
    x = left
    for i, step in enumerate(steps):
        shape = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        sp = slide.shapes.add_shape(shape, x, top, seg_w, height)
        sp.shadow.inherit = False
        sp.fill.solid()
        sp.fill.fore_color.rgb = colors[i]
        sp.line.fill.background()
        tf = sp.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        if isinstance(step, (tuple, list)):
            title, sub = step[0], step[1]
        else:
            title, sub = step, None
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = title
        r.font.size = Pt(12.5)
        r.font.bold = True
        r.font.color.rgb = Palette.WHITE
        if sub:
            from pptx.util import Pt as _Pt
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = sub
            r2.font.size = _Pt(9.5)
            r2.font.color.rgb = Palette.GREY_200
        x += seg_w - overlap
    return left, top, width, height
