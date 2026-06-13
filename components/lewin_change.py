"""Lewin 3-step change — Unfreeze → Change → Refreeze as a left→right step flow.

Kurt Lewin's classic change model: an organisation must first UNFREEZE the status quo
(loosen entrenched habits), move through the CHANGE itself (the active transition), then
REFREEZE the new way of working so it sticks. The three stages read left→right as solid
panels handed off by big arrows.

The ice metaphor is carried by colour, not chartjunk: stage 1 is a quiet GREY_200 "frozen"
block (the old, rigid state), stage 2 is the single ACCENT teal "liquid" block (the fluid,
in-motion transition — the message of the slide), and stage 3 is a solid NAVY "re-frozen"
block (the new state, settled). Teal is therefore the only accent, with grey + navy framing
the before/after states (data-ink discipline). All autoshapes — no native chart — so it
always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _stage(slide, left, top, width, height, idx, num, title, sub, fill,
           text_color, sub_color):
    """One stage panel: a solid block holding a step number, an English/Korean
    title, and a one-line description, all centered as overlaid textboxes so a
    long Korean caption never collides with the block edge."""
    add_rect(slide, left, top, width, height, fill=fill,
             line=Palette.WHITE, line_w=Pt(1.25))

    pad = int(Inches(0.16))
    inner_l = left + pad
    inner_w = width - 2 * pad

    # step number chip — a small reversed circle near the top of the block
    chip = int(Inches(0.46))
    cx = left + (width - chip) // 2
    cy = top + int(Inches(0.26))
    add_rect(slide, cx, cy, chip, chip, fill=Palette.WHITE,
             shape=MSO_SHAPE.OVAL)
    add_text(slide, cx, cy, chip, chip, num, size=15, bold=True,
             color=fill, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # stage title (bold) sits below the number chip
    title_t = top + int(Inches(0.86))
    add_text(slide, inner_l, title_t, inner_w, int(Inches(0.46)), title,
             size=16, bold=True, color=text_color,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # two-line description fills the remaining body. The source string is split on
    # "\n" into its intended logical lines; each is drawn as its own paragraph with
    # word_wrap OFF so a line never re-wraps into ragged orphan syllables. A slim
    # description-only pad widens the column (vs. the chip pad) and the font is a
    # touch smaller, so each logical line clears the panel edge on one clean line.
    desc_pad = int(Inches(0.08))
    desc_l = left + desc_pad
    desc_w = width - 2 * desc_pad
    sub_t = title_t + int(Inches(0.5))
    sub_h = top + height - sub_t - pad
    sub_box = add_text(slide, desc_l, sub_t, desc_w, sub_h, "",
                       size=10, color=sub_color,
                       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
    tf = sub_box.text_frame
    tf.word_wrap = False
    lines = sub.split("\n")
    for li, line in enumerate(lines):
        para = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = line
        run.font.size = Pt(10)
        run.font.name = FONT
        run.font.color.rgb = sub_color


def add_lewin_change(slide, left, top, width, height, stages=None,
                     highlight=1, gap=None):
    """Draw Lewin's 3-step change model inside the (left, top, width, height) box.

    stages: list of (num, title, sub) — exactly the steps to draw, left→right.
        Defaults to the canonical 해빙(Unfreeze) → 변화(Change) → 재동결(Refreeze).
    highlight: index drawn in ACCENT teal (the active transition — the message);
        the stage(s) before it are quiet grey (frozen), the stage(s) after navy
        (re-frozen new state). The ice→liquid→ice metaphor rides on this colour
        ramp, so teal stays the slide's only accent.

    Layout — equal-width stage panels in a left→right row, each handed off to the
    next by a big arrow sitting in the gutter between them.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or [
        ("1", "해빙  Unfreeze", "기존 방식의 문제를 공유해\n변화 필요성에 공감대 형성"),
        ("2", "변화  Change", "새 프로세스·행동을 도입하고\n학습·코칭으로 정착 지원"),
        ("3", "재동결  Refreeze", "변화를 제도·문화로 안착시켜\n과거 방식 회귀를 차단"),
    ]
    n = len(stages)

    # ── carve the box: n equal panels with an arrow gutter between each pair ──
    gap = int(gap) if gap is not None else int(min(width * 0.07, Inches(0.78)))
    panel_w = (width - gap * (n - 1)) // n

    # the big hand-off arrow lives inside the gutter, vertically centered on the band
    arrow_w = int(min(gap * 0.92, Inches(0.72)))
    arrow_h = int(min(height * 0.42, Inches(1.4)))
    arrow_y = top + (height - arrow_h) // 2

    def color_of(i):
        if i == highlight:
            return Palette.ACCENT, Palette.WHITE, Palette.GREY_100
        if i < highlight:
            # before the transition: the rigid "frozen" old state — quiet light block.
            # Sub-line is NAVY (not GREY_600) so it isn't tone-on-tone on the light fill.
            return Palette.GREY_200, Palette.NAVY, Palette.NAVY
        # after the transition: the "re-frozen" settled new state — solid navy
        return Palette.NAVY, Palette.WHITE, Palette.GREY_200

    x = left
    for i, stage in enumerate(stages):
        num, title, sub = stage if isinstance(stage, (tuple, list)) else ("", stage, "")
        fill, text_color, sub_color = color_of(i)
        _stage(slide, x, top, panel_w, height, i, num, title, sub,
               fill, text_color, sub_color)

        # big right-arrow in the gutter to the next panel (not after the last)
        if i < n - 1:
            ax = x + panel_w + (gap - arrow_w) // 2
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, ax, arrow_y,
                                           arrow_w, arrow_h)
            arrow.shadow.inherit = False
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = Palette.GREY_400
            arrow.line.fill.background()
        x += panel_w + gap

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "변화를 정착시키려면 해빙·변화·재동결 3단계를 끝까지 관리해야 한다",
                     kicker="변화관리 프레임워크", source="출처: 예시 데이터 · Lewin 3-Step Change")
    stages = [
        ("1", "해빙  Unfreeze", "현행 방식의 한계를 공유하고\n변화 필요성에 공감대 형성"),
        ("2", "변화  Change", "새 프로세스·도구를 도입하고\n교육·코칭으로 학습 지원"),
        ("3", "재동결  Refreeze", "변화를 제도·문화로 안착시켜\n과거 방식 회귀를 차단"),
    ]
    add_lewin_change(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                     stages, highlight=1)
    add_legend(slide, MARGIN, Inches(6.5),
               ["해빙(기존 상태)", "변화(전환)", "재동결(새 상태)"],
               [Palette.GREY_200, Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "대부분의 변화 실패는 재동결 단계의 부재에서 비롯된다. 도입 직후 "
                "제도·문화로 고정해야 변화가 원상 복귀하지 않는다.")
