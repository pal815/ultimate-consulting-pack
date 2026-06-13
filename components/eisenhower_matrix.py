"""Eisenhower matrix — urgency (X) × importance (Y) sorted into four actions.

The classic time-management 2x2: columns split Urgent (left) vs Not Urgent (right),
rows split Important (top) vs Not Important (bottom), giving four action verdicts —
Do now (important & urgent), Schedule (important, not urgent), Delegate (urgent, not
important), and Delete/eliminate (neither). Each quadrant carries a header strip
(action verb + the urgency/importance combination) over a short list of sample tasks.
The "Do now" quadrant — the fire-fighting work to act on immediately — is highlighted
in solid teal ACCENT; the other three stay muted navy/grey so the eye lands there
first. The whole framework is self-contained autoshapes (no native chart) so it
always renders cleanly.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Quadrant content, keyed by (urgent, important):
#   (ko action verb, en caption shown under the verb)
_QUAD = {
    (True,  True):  ("지금 실행", "Do — 직접 처리"),
    (False, True):  ("계획",     "Schedule — 일정 배정"),
    (True,  False): ("위임",     "Delegate — 타인에게"),
    (False, False): ("제거",     "Delete — 제거·축소"),
}


def _quadrant(slide, left, top, width, height, verb, caption, tasks,
              header_fill, header_text, accent):
    """One Eisenhower cell: a colored header strip (action verb + urgency/importance
    combination) above a white body holding the sample-task list."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-cell frame so the four quadrants read as one clean grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: action verb + EN/combination caption ──
    hdr_h = int(Inches(0.6))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    inset = int(Inches(0.16))
    add_text(slide, left + inset, top + int(Inches(0.07)),
             width - 2 * inset, int(Inches(0.32)), verb,
             size=15, bold=True, color=header_text,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, left + inset, top + int(Inches(0.36)),
             width - 2 * inset, int(Inches(0.22)), caption,
             size=10, bold=False, color=header_text,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── body: bulleted sample-task list ──
    pad_x = int(Inches(0.16))
    body_t = top + hdr_h + int(Inches(0.08))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.08)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, t in enumerate(tasks):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(5)
        # accent tick mark, then the task text
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(11)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = accent
        rb = p.add_run()
        rb.text = t
        rb.font.size = Pt(11)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_eisenhower(slide, left, top, width, height, tasks=None, highlight=None,
                   x_title="긴급도 →", y_title="중요도 →",
                   x_labels=("긴급", "비긴급"),
                   y_labels=("중요", "비중요")):
    """Draw an Eisenhower (urgent × important) matrix inside the (left, top, width,
    height) box.

    tasks: optional dict mapping a quadrant key to its list[str] of sample tasks.
        Keys are either (urgent, important) bool tuples OR the EN action verb
        ("Do", "Schedule", "Delegate", "Delete"). Missing quadrants render empty.
    highlight: the quadrant to draw in solid ACCENT (the act-now verdict). Accepts a
        (urgent, important) bool tuple OR the EN verb. Default = Do (urgent & important).
    x_labels: column tick captions (urgent on the left).
    y_labels: row tick captions, top→bottom (important on top).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    tasks = tasks or {}

    # ── normalise highlight to a (urgent, important) key ──────────────────────
    _name_to_key = {"Do": (True, True), "Schedule": (False, True),
                    "Delegate": (True, False), "Delete": (False, False)}
    if highlight is None:
        hi_key = (True, True)                     # Do (urgent & important) by default
    elif isinstance(highlight, str):
        hi_key = _name_to_key.get(highlight, (True, True))
    else:
        hi_key = (bool(highlight[0]), bool(highlight[1]))

    def _tasks(key, en):
        return tasks.get(key) or tasks.get(en) or []

    # ── plot frame: gutters for the rotated Y title + ticks, X title + ticks ───
    pad_l = int(Inches(0.34))      # Y-axis title (rotated)
    pad_yt = int(Inches(0.34))     # Y tick captions (중요 / 비중요, rotated)
    pad_b = int(Inches(0.34))      # X-axis title
    pad_xt = int(Inches(0.30))     # X tick captions (긴급 / 비긴급)
    pl = left + pad_l + pad_yt
    pt = top + pad_xt
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2
    gap = int(Inches(0.14))

    # ── X tick captions (긴급 / 비긴급) above the grid ─────────────────────────
    for col, cap in enumerate(x_labels):
        add_text(slide, pl + col * col_w, top, col_w, pad_xt, cap,
                 size=12, bold=True, color=Palette.INK,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── Y tick captions (중요 on top, 비중요 below), rotated up the inner gutter ─
    for row, cap in enumerate(y_labels):
        cy = pt + row * row_h + row_h // 2
        rb = add_text(slide, left + pad_l + pad_yt // 2 - row_h // 2,
                      cy - pad_yt // 2, row_h, pad_yt, cap,
                      size=12, bold=True, color=Palette.INK,
                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        rb.text_frame.word_wrap = False
        rb.rotation = 270

    # ── four quadrants ────────────────────────────────────────────────────────
    # grid index: col 0 = urgent (left), col 1 = not urgent (right)
    #             row 0 = important (top), row 1 = not important (bottom)
    # The "Do" cell is the single ACCENT highlight; the rest are muted navy/grey.
    _muted = {
        (False, True):  Palette.NAVY,     # Schedule
        (True,  False): Palette.GREY_600,  # Delegate
        (False, False): Palette.GREY_900,  # Delete
    }
    for col in (0, 1):
        urgent = (col == 0)
        for row in (0, 1):
            important = (row == 0)
            key = (urgent, important)
            verb, caption = _QUAD[key]
            en = caption.split(" ", 1)[0]      # "Do" / "Schedule" / ...
            is_hi = (key == hi_key)
            cx = pl + col * (col_w + gap)
            cy = pt + row * (row_h + gap)
            hfill = Palette.ACCENT if is_hi else _muted[key]
            baccent = Palette.ACCENT if is_hi else hfill
            _quadrant(slide, cx, cy, col_w, row_h, verb, caption,
                      _tasks(key, en), header_fill=hfill,
                      header_text=Palette.WHITE, accent=baccent)

    # ── axis titles: Y rotated up the far-left gutter, X along the bottom ──────
    if y_title:
        bw, bh = ph, int(Inches(0.34))
        bx = left + int(pad_l / 2) - int(bw / 2)
        by = pt + int(ph / 2) - int(bh / 2)
        yt = add_text(slide, bx, by, bw, bh, y_title, size=11, bold=True,
                      color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        yt.text_frame.word_wrap = False          # keep "중요도 →" on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.26)),
                 x_title, size=11, bold=True, color=Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


# Canonical Eisenhower takeaway — the 시사점 callout MUST reconcile with the four
# quadrants shown (지금 실행 / 계획 / 위임 / 제거), never another framework's conclusion.
_TAKEAWAY = (
    "중요·긴급한 일은 즉시 직접 처리하고, 중요하지만 급하지 않은 일은 일정에 배정하라. "
    "긴급하나 중요도 낮은 일은 위임하고, 둘 다 아닌 일은 과감히 제거해야 한다."
)


def demo(slide):
    add_action_title(slide, "중요하고 긴급한 '서버 장애 대응'에 먼저 자원을 투입하고 비핵심 업무는 위임·제거하라",
                     kicker="업무 우선순위", source="출처: 예시 데이터 · 음영 = 즉시 실행 대상")
    add_eisenhower(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                   tasks={
                       "Do":       ["서버 장애 긴급 대응", "마감 임박 제안서 제출"],
                       "Schedule": ["연간 사업 계획 수립", "핵심 인재 육성 프로그램"],
                       "Delegate": ["정기 회의록 작성", "단순 데이터 입력"],
                       "Delete":   ["불필요한 사내 메일", "목적 없는 습관적 회의"],
                   },
                   highlight="Do")
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.5), _TAKEAWAY)
