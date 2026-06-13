"""양손잡이 조직 (Organizational Ambidexterity) — Exploit vs Explore on a balance beam.

The March / Tushman thesis that a firm must do TWO opposing things at once: keep
exploiting today's core for efficiency AND keep exploring new bets for innovation —
and keep the two in balance. Drawn as a balance scale: a central triangular fulcrum
carries a horizontal beam, and two pans hang on either side. The left pan is
Exploit (활용) — the existing core, tuned for efficiency — in muted navy; the right
pan is Explore (탐색) — the new, tuned for innovation — in the single ACCENT teal so
the growth side lands the eye (data-ink discipline). Each pan is a titled panel
(KO label + EN caption + one-line essence) above a bulleted list of characteristics.
A "균형 (Balance)" caption over the fulcrum names the management job: hold both at
once. All self-contained autoshapes (no native chart) so it always renders cleanly.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _pan(slide, left, top, width, height, ko, en, essence, bullets,
         header_fill, tick):
    """One side of the balance: a colored header strip (KO label + EN caption) over a
    one-line essence band, above a white body holding the characteristic bullets. The
    bullet ticks echo `tick` (the side's color) so each side reads as one block."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # full-panel frame so the two sides read as one clean, pairable grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))

    # ── header strip: KO label · EN caption ──
    hdr_h = int(Inches(0.52))
    add_rect(slide, left, top, width, hdr_h, fill=header_fill)
    pad_x = int(Inches(0.16))
    add_text(slide, left + pad_x, top, width - 2 * pad_x, hdr_h,
             f"{ko}  ·  {en}", size=13, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── essence band: one-line "what this side is for" on a tinted strip ──
    ess_h = int(Inches(0.4))
    ess_t = top + hdr_h
    add_rect(slide, left, ess_t, width, ess_h, fill=Palette.GREY_100)
    add_text(slide, left + pad_x, ess_t, width - 2 * pad_x, ess_h, essence,
             size=11, bold=True, color=header_fill,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── body: bulleted list of characteristics ──
    body_t = ess_t + ess_h + int(Inches(0.12))
    body = slide.shapes.add_textbox(left + pad_x, body_t,
                                    width - 2 * pad_x,
                                    top + height - body_t - int(Inches(0.1)))
    tf = body.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(7)
        # colored tick mark (echoing the side's color), then the characteristic text
        rt = p.add_run()
        rt.text = "•  "
        rt.font.size = Pt(12)
        rt.font.bold = True
        rt.font.name = FONT
        rt.font.color.rgb = tick
        rb = p.add_run()
        rb.text = b
        rb.font.size = Pt(11.5)
        rb.font.name = FONT
        rb.font.color.rgb = Palette.GREY_900
    return body


def add_ambidexterity(slide, left, top, width, height,
                      exploit, explore,
                      labels=("활용", "탐색"),
                      captions=("Exploit", "Explore"),
                      essences=("기존 핵심 · 효율 극대화", "새로운 기회 · 혁신 창출"),
                      gap=Inches(0.9)):
    """Draw the 양손잡이 조직 (Exploit/Explore balance) inside (left, top, width, height).

    exploit: list[str] characteristics of the Exploit side (existing core, efficiency).
    explore: list[str] characteristics of the Explore side (new bets, innovation).
    labels / captions / essences: per-side (KO label, EN caption, one-line essence),
        ordered (Exploit, Explore).
    gap: horizontal gap between the two pans — also the width of the fulcrum corridor.

    Layout — a balance beam on a central triangular fulcrum, with two pans hanging
    below. The left pan is Exploit (muted navy, the core); the right pan is Explore
    (the single ACCENT teal, the growth bet). A "균형 (Balance)" caption over the
    fulcrum names the job: a firm must hold BOTH at once, not trade one for the other.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)

    # ── reserve a top band for the balance beam + fulcrum, pans hang below ──
    beam_band = int(Inches(0.92))
    pan_t = top + beam_band
    pan_h = height - beam_band
    col_w = (width - gap) // 2
    l_x = left
    r_x = left + col_w + gap
    cx = left + width // 2

    # ── balance beam: a horizontal bar pivoting on a triangular fulcrum ──
    # The beam sits level (the management ideal: both sides balanced). Pivot post +
    # triangle anchor it at center; short drop lines connect the beam tips to the pans.
    beam_w = int(width * 0.72)
    beam_h = int(Pt(7))
    beam_t = top + int(Inches(0.36))
    beam_l = cx - beam_w // 2
    beam_r = cx + beam_w // 2
    beam_mid = beam_t + beam_h // 2

    # triangular fulcrum under the beam center
    tri_w = int(Inches(0.46))
    tri_h = int(Inches(0.34))
    tri = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE,
                                 cx - tri_w // 2, beam_mid,
                                 tri_w, tri_h)
    tri.shadow.inherit = False
    tri.fill.solid(); tri.fill.fore_color.rgb = Palette.GREY_600
    tri.line.fill.background()

    # the beam itself (rounded bar), level on the fulcrum
    beam = add_rect(slide, beam_l, beam_t, beam_w, beam_h,
                    fill=Palette.NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE)

    # pivot cap + end knobs so it reads as a physical scale, not just a line
    knob = int(Pt(11))
    add_rect(slide, cx - knob // 2, beam_mid - knob // 2, knob, knob,
             fill=Palette.GREY_900, shape=MSO_SHAPE.OVAL)
    for ex in (beam_l, beam_r - knob):
        add_rect(slide, ex, beam_mid - knob // 2, knob, knob,
                 fill=Palette.NAVY, shape=MSO_SHAPE.OVAL)

    # drop lines from each beam tip down to the top of each pan
    drop_x_l = beam_l + knob // 2
    drop_x_r = beam_r - knob // 2
    add_rect(slide, drop_x_l - int(Pt(0.9)), beam_mid, int(Pt(1.8)), pan_t - beam_mid,
             fill=Palette.GREY_400)
    add_rect(slide, drop_x_r - int(Pt(0.9)), beam_mid, int(Pt(1.8)), pan_t - beam_mid,
             fill=Palette.GREY_400)

    # ── fulcrum caption: names the management job — hold BOTH in balance ──
    cap_w = gap + int(Inches(0.4))
    add_text(slide, cx - cap_w // 2, beam_mid + tri_h - int(Inches(0.02)),
             cap_w, int(Inches(0.5)), "균형\nBalance",
             size=11, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── the two pans: Exploit (navy core) vs Explore (ACCENT growth) ──
    _pan(slide, l_x, pan_t, col_w, pan_h,
         labels[0], captions[0], essences[0], exploit,
         header_fill=Palette.NAVY, tick=Palette.NAVY)
    _pan(slide, r_x, pan_t, col_w, pan_h,
         labels[1], captions[1], essences[1], explore,
         header_fill=Palette.ACCENT, tick=Palette.ACCENT)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "기존 핵심 사업의 효율은 지키면서 신사업 탐색에 자원을 함께 배분해야 한다",
                     kicker="양손잡이 조직", source="출처: 예시 데이터 · Exploit/Explore 2개 측면")
    add_ambidexterity(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                      exploit=["기존 제품·공정의 점진 개선",
                               "비용 절감과 품질 안정화",
                               "예측 가능한 단기 성과·KPI",
                               "표준화·통제 중심의 운영"],
                      explore=["신기술·신시장의 실험적 탐색",
                               "불확실성을 감수한 과감한 투자",
                               "장기적 성장 옵션 확보",
                               "자율·실험 중심의 조직 문화"],
                      labels=("활용", "탐색"),
                      captions=("Exploit", "Explore"),
                      essences=("기존 핵심 · 효율 극대화", "새로운 기회 · 혁신 창출"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.5),
                "둘 중 하나를 고르는 문제가 아니다. 활용에 치우치면 미래가, 탐색에 치우치면 "
                "현재가 흔들린다. 두 활동을 동시에 운영하는 균형이 양손잡이 조직의 핵심이다.")
