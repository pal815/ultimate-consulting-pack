"""Situational Leadership (Hersey-Blanchard) — match leadership style to follower readiness.

The canonical SLII grid: a square split on two behaviour axes — directive behaviour along
the X (low→high) and supportive behaviour up the Y (low→high) — yielding four leadership
styles in the four quadrants:
    S3 지원형 (Supporting)   S2 코칭형 (Coaching)
    S4 위임형 (Delegating)   S1 지시형 (Directing)
A bell-shaped curve arcs through the quadrants from S1 (bottom-right, high directive) up
over the S2/S3 crest (high supportive) and down to S4 (bottom-left, low on both) — the
prescriptive path as follower competence/commitment grows. The recommended style is the one
ACCENT highlight; the rest recede to navy/grey (data-ink discipline). python-pptx has no
curve primitive, so the bell is a dense polyline of thin rotated rectangles (the library
connector idiom) over plain-rectangle quadrant tiles, so it always renders cleanly.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _vertical_caption(box, mode="eaVert"):
    """Lay a text box out as a true East-Asian vertical label (bottom-up rotated text).

    PowerPoint renders SHORT pure-CJK strings in a box-rotated (rotation=270) frame as a
    broken vertical stack of half-glyphs/jamo (e.g. '높음' shatters), while longer or
    space-bearing strings rotate fine. Driving the text-body's `vert` attribute to the
    East-Asian vertical writing mode instead keeps 2-char Hangul poles ('높음'/'낮음')
    clean. Use a TALL-narrow box and do NOT set shape.rotation — `vert` does the turn.
    """
    bodyPr = box.text_frame._txBody.find(qn('a:bodyPr'))
    bodyPr.set('vert', mode)
    return box


# The canonical four styles, keyed to their grid quadrant. Each entry is
# (code, ko_label, en_caption, readiness) ordered S1→S4 (the bell's path right→left).
#   S1 지시형  high directive / low supportive  → bottom-right
#   S2 코칭형  high directive / high supportive → top-right
#   S3 지원형  low directive  / high supportive → top-left
#   S4 위임형  low directive  / low supportive  → bottom-left
_STYLES = [
    ("S1", "지시형", "Directing", "R1 · 의지는 있으나 역량 부족"),
    ("S2", "코칭형", "Coaching", "R2 · 역량은 늘었으나 동기 흔들림"),
    ("S3", "지원형", "Supporting", "R3 · 역량은 있으나 자신감 부족"),
    ("S4", "위임형", "Delegating", "R4 · 역량·의지 모두 충분"),
]
# grid slot for each style index (col, row) where row 0 = top: S1=BR, S2=TR, S3=TL, S4=BL
_SLOT = {0: (1, 1), 1: (1, 0), 2: (0, 0), 3: (0, 1)}


def _connector(slide, x1, y1, x2, y2, thick, color):
    """Straight segment from (x1,y1) to (x2,y2) as a thin rotated rectangle."""
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def add_situational_leadership(slide, left, top, width, height, styles=None,
                               highlight=0, samples=80,
                               x_title="지시적 행동 (Directive Behavior)",
                               y_title="지지적 행동 (Supportive Behavior)",
                               x_labels=("낮음", "높음"),
                               y_labels=("높음", "낮음")):
    """Draw the Hersey-Blanchard situational-leadership grid inside (left, top, width, height).

    styles: list of 4 (code, ko_label, en_caption, readiness) ordered S1→S4. Defaults to the
        canonical Directing/Coaching/Supporting/Delegating. They are placed by quadrant
        (S1=BR, S2=TR, S3=TL, S4=BL), never reordered.
    highlight: 0-based style index (S1..S4) drawn in solid ACCENT — the recommended style for
        the follower's development level; the other three recede to navy/grey.
    samples: polyline resolution for the bell curve.

    The bell curve sweeps from S1 (bottom-right) up over the S2/S3 crest and down to S4
    (bottom-left): supportive behaviour rises then falls as directive behaviour decreases,
    the prescriptive path as follower readiness grows.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    items = list(styles) if styles else list(_STYLES)

    # ── plot frame: gutters for the rotated Y title + its pole captions on the left, and
    #    the X title + its pole captions below the grid (mirrors scenario_matrix) ──
    pad_l = int(Inches(0.34))      # Y-axis title (rotated, far-left gutter)
    pad_yt = int(Inches(0.42))     # Y pole captions (높음/낮음) strip — wide enough that
                                   # the rotated 2-char CJK pole fits one line (the strip
                                   # width becomes the line thickness after rotate 270°)
    pad_b = int(Inches(0.34))      # X-axis title (bottom gutter)
    pad_xt = int(Inches(0.28))     # X pole captions (낮음/높음)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2
    xmid = pl + col_w
    ymid = pt + row_h

    # ── four quadrant tiles: faint checkerboard so the grid reads without noise; the
    #    highlighted style's tile gets the solid teal ACCENT (the recommended style) ──
    tints = {(0, 0): Palette.GREY_100, (1, 0): Palette.WHITE,
             (0, 1): Palette.WHITE, (1, 1): Palette.GREY_100}
    hi_slot = _SLOT.get(highlight)
    for col in (0, 1):
        for row in (0, 1):
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 1 else col_w
            ch = (pb - cy) if row == 1 else row_h
            is_hi = ((col, row) == hi_slot)
            fill = Palette.ACCENT if is_hi else tints[(col, row)]
            add_rect(slide, cx, cy, cw, ch, fill=fill,
                     line=Palette.WHITE, line_w=Pt(2))

    # ── the bell curve: a single navy polyline arcing S1→S2→S3→S4 over the tiles ──
    # x runs 0 (left/S4) → 1 (right/S1); supportive level is a bell peaking at the
    # S2/S3 crest (x≈0.5) and low at both ends, sitting just inside the plot frame.
    def x_of(t):
        return pl + pw * t

    def y_of(v):                                   # v in 0..1 of plot height
        return pb - ph * v

    # Floor low and crest a touch lower than the cell top; a slightly tighter sigma pulls the
    # shoulders inward+down so the curve clears the top-row foot readiness lines (R3/R2) at
    # x≈0.25/0.75 instead of striking through them.
    lo, hi, sigma = 0.06, 0.84, 0.17               # bell floor / crest / spread in the frame
    pts = []
    for i in range(samples):
        t = i / (samples - 1)
        bell = math.exp(-((t - 0.5) ** 2) / (2 * sigma ** 2))  # Gaussian bell, peak at 0.5
        v = lo + (hi - lo) * bell
        pts.append((x_of(t), y_of(v)))
    for j in range(len(pts) - 1):
        x1, y1 = pts[j]
        x2, y2 = pts[j + 1]
        _connector(slide, x1, y1, x2, y2, Pt(2.75), Palette.NAVY)

    # ── frame outline + a slightly stronger centre cross so the two-axis split reads
    #    as the structuring idea (drawn over the curve's faint crossings) ──
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))
    add_rect(slide, xmid - int(Pt(0.75)), pt, int(Pt(1.5)), ph, fill=Palette.GREY_400)
    add_rect(slide, pl, ymid - int(Pt(0.75)), pw, int(Pt(1.5)), fill=Palette.GREY_400)

    # ── style labels inside each quadrant: code + KO style + EN caption + readiness ──
    inset = int(Inches(0.16))
    for i, (code, ko, en, readiness) in enumerate(items[:4]):
        col, row = _SLOT[i]
        cx = pl + col * col_w
        cy = pt + row * row_h
        cw = (pr - cx) if col == 1 else col_w
        ch = (pb - cy) if row == 1 else row_h
        is_hi = (i == highlight)
        tw = cw - 2 * inset
        # white text on the teal highlight tile; dark ink on the faint tiles
        head_color = Palette.WHITE if is_hi else Palette.NAVY
        sub_color = Palette.GREY_100 if is_hi else Palette.GREY_600
        # code + style name on one line (e.g. "S1  지시형")
        add_text(slide, cx + inset, cy + inset, tw, int(Inches(0.32)),
                 f"{code}  {ko}", size=14, bold=True, color=head_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        add_text(slide, cx + inset, cy + inset + int(Inches(0.30)), tw, int(Inches(0.24)),
                 en, size=10, bold=False, color=head_color,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
        # follower-readiness descriptor at the foot of the cell. In the TOP row the foot sits
        # on the centre cross where the bell's shoulders pass, so push the top labels to the
        # cell's OUTER side (S3→left edge, S2→right edge) where the curve has dropped low,
        # keeping the descriptor clear of the navy curve. Bottom-row feet stay left-aligned.
        read_align = PP_ALIGN.LEFT
        if row == 0:
            read_align = PP_ALIGN.LEFT if col == 0 else PP_ALIGN.RIGHT
        add_text(slide, cx + inset, cy + ch - int(Inches(0.32)), tw, int(Inches(0.26)),
                 readiness, size=9.5, bold=False, color=sub_color,
                 align=read_align, anchor=MSO_ANCHOR.BOTTOM)

    # ── axis pole captions: X 낮음/높음 below the grid, Y 높음/낮음 up the strip ──
    for col, cap in enumerate(x_labels[:2]):
        al = PP_ALIGN.LEFT if col == 0 else PP_ALIGN.RIGHT
        add_text(slide, pl + col * col_w + int(Inches(0.02)),
                 pb + int(Inches(0.02)), col_w - int(Inches(0.04)), pad_xt, cap,
                 size=10, bold=False, color=Palette.GREY_600, align=al,
                 anchor=MSO_ANCHOR.TOP)
    # Y pole captions: TRUE East-Asian vertical text (NOT a box-rotated frame). A rotated
    # frame shatters short 2-char Hangul ('높음'/'낮음') into stray jamo; the `vert` writing
    # mode keeps each syllable whole. Each pole gets a TALL-narrow box spanning its row, with
    # the text pulled to the outer end of the row (높음 to the top, 낮음 to the bottom) to
    # mirror the LEFT/RIGHT placement of the X poles.
    cap_bw = pad_yt - int(Inches(0.02))            # narrow: fits inside the Y-pole strip
    cap_cx = left + pad_l + pad_yt // 2            # horizontal middle of the pole strip
    for row, cap in enumerate(y_labels[:2]):
        # outer end: top pole anchored to grid top, bottom pole to grid bottom
        cap_anchor = MSO_ANCHOR.TOP if row == 0 else MSO_ANCHOR.BOTTOM
        cap_y = pt + row * row_h + int(Inches(0.04))
        cap_h = row_h - int(Inches(0.08))
        yc = add_text(slide, cap_cx - cap_bw // 2, cap_y,
                      cap_bw, cap_h, cap, size=10, bold=False,
                      color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=cap_anchor)
        yc.text_frame.word_wrap = False
        _vertical_caption(yc, "eaVert")

    # ── axis titles: Y rotated up the far-left gutter, X centred along the bottom ──
    if y_title:
        bw, bh = ph, int(Inches(0.4))
        bx = left + int(pad_l / 2) - int(bw / 2)
        by = pt + int(ph / 2) - int(bh / 2)
        yt = add_text(slide, bx, by, bw, bh, y_title, size=11.5, bold=True,
                      color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        yt.text_frame.word_wrap = False            # keep the axis title on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.28)),
                 x_title, size=11.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "신규 입사자는 역량이 부족하므로 지시형(S1) 리더십으로 명확한 과업 지시부터 시작하라",
                     kicker="상황적 리더십 (Hersey-Blanchard)",
                     source="출처: 예시 데이터 · 음영 = 권장 리더십 스타일")
    add_situational_leadership(
        slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
        [("S1", "지시형", "Directing", "R1 · 의지는 있으나 역량 부족"),
         ("S2", "코칭형", "Coaching", "R2 · 역량은 늘었으나 동기 흔들림"),
         ("S3", "지원형", "Supporting", "R3 · 역량은 있으나 자신감 부족"),
         ("S4", "위임형", "Delegating", "R4 · 역량·의지 모두 충분")],
        highlight=0,
        x_title="지시적 행동 (Directive Behavior)  →",
        y_title="지지적 행동 (Supportive Behavior)  →",
        x_labels=("낮음", "높음"),
        y_labels=("높음", "낮음"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.6),
                "리더십에 정답은 없다. 구성원의 발달 수준(R1→R4)에 맞춰 스타일을 옮겨야 한다. "
                "역량이 낮은 신규 입사자에게는 지시형(S1)으로 시작해, 성장에 따라 "
                "코칭(S2)·지원(S3)을 거쳐 최종적으로 위임형(S4)으로 이양하라.")
