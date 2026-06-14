"""디자인씽킹 5단계 (Design Thinking) — the d.school innovation cycle as an iterative flow.

The canonical Design Thinking view used to structure a human-centred innovation project:
five modes read LEFT→RIGHT as an ordered sequence — Empathize → Define → Ideate →
Prototype → Test — but the whole point of the method is that it is NON-LINEAR: teams loop
back from Test to refine the prototype, the definition, or even their understanding of the
user. So the band is drawn as five interlocking chevrons (a leading pentagon + chevrons),
each carrying a number badge, the Korean + English mode name, and a one-line "what happens
here" caption, with a sweeping FEEDBACK-LOOP arrow beneath that returns from Test to the
front of the flow — the visual signature that separates Design Thinking from a one-pass
process. Following data-ink discipline the PROTOTYPE mode — where abstract ideas become
something testable and the learning loop closes — carries the message in ACCENT (teal); the
flanking modes mute to navy/greys. A faint key-output strip runs beneath each chevron so the
tangible artefact of each mode is unmistakable. python-pptx has no Design-Thinking primitive,
so the band is built from a leading pentagon + interlocking chevrons and a built-in arrow.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The five Design Thinking modes, left→right: (number, English, default Korean name,
# default caption). The pair "공감 → 정의" frames the problem; "발상 → 프로토타입 → 검증"
# explores the solution — and the loop sends learning back to the front.
_MODES = [
    ("1", "Empathize", "공감",      "사용자 관찰·인터뷰로 공감"),
    ("2", "Define",    "정의",      "핵심 문제·니즈 정의"),
    ("3", "Ideate",    "발상",      "다양한 아이디어 발산"),
    ("4", "Prototype", "프로토타입", "빠르게 시제품 제작"),
    ("5", "Test",      "검증",      "사용자 테스트·학습"),
]

# Chevron arrowhead depth (adjustments[0]). The python-pptx default of 0.5 carves a V so
# deep it consumes ~half the slice, leaving almost no flat body for the label — the root
# cause of the right-edge clipping. A shallower 0.28 keeps an unmistakable arrow read while
# widening the flat midriff that the name/EN/caption sit on.
ARROW_ADJ = 0.28


def add_design_thinking(slide, left, top, width, height, modes=None, highlight=3,
                        outputs=None, overlap=Pt(14), loop_label="반복 (Iterate)"):
    """Draw the 디자인씽킹 5단계 (Design Thinking) flow inside the box.

    modes: list of 5 dicts (Empathize→Define→Ideate→Prototype→Test), each
        {"num": str,      # the step number drawn in the badge (1..5)
         "en": str,       # English mode name (default Empathize/Define/…)
         "name": str,     # Korean mode name (default 공감/정의/발상/프로토타입/검증)
         "desc": str}     # one-line caption of what the mode does
        Pass None to use the canonical Design Thinking defaults.
    highlight: index of the one mode filled in ACCENT (the message). Defaults to 3 /
        Prototype — where abstract ideas become testable and the learning loop closes;
        the rest mute to navy/greys.
    outputs: optional list of 5 short strings shown in a faint strip beneath each chevron
        (the key artefact of that mode). Pass None to omit the strip.
    overlap: how far each chevron tucks under its predecessor (the interlock).
    loop_label: caption on the feedback-loop arrow that returns from Test to the front
        (the iterative signature). Pass "" to draw the arrow without a label.

    Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    overlap = int(overlap)
    modes = modes or [dict(zip(("num", "en", "name", "desc"), m)) for m in _MODES]
    n = max(1, len(modes))

    # ── vertical carve: chevron band on top, output strip, then the feedback loop ──
    loop_h = int(Inches(0.78))                       # room for the return arrow + label
    strip_h = int(Inches(0.60)) if outputs else 0
    strip_gap = int(Inches(0.16)) if outputs else 0
    band_h = height - loop_h - strip_h - strip_gap
    strip_top = top + band_h + strip_gap
    loop_top = top + height - loop_h

    # ── chevron geometry: equal slices that interlock by `overlap` ──────────────
    seg_w = (width + overlap * (n - 1)) // n

    # muted modes alternate navy / grey so adjacent non-key chevrons stay distinct
    mut = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
           Palette.NAVY, Palette.GREY_600]

    # remember each chevron's visible face for aligning the output strip + loop ends
    face_lefts, face_widths = [], []

    x = left
    for i, md in enumerate(modes):
        is_key = (i == highlight)
        d_num, d_en, d_ko, d_desc = _MODES[i] if i < len(_MODES) else ("", "", "", "")
        num = md.get("num", d_num)
        en = md.get("en", d_en)
        name = md.get("name", d_ko)
        desc = md.get("desc", d_desc)

        fill = Palette.ACCENT if is_key else mut[i % len(mut)]

        # leading mode is a pentagon (flat back); the rest interlock as chevrons.
        shape = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        sp = slide.shapes.add_shape(shape, x, top, seg_w, band_h)
        sp.shadow.inherit = False
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
        sp.line.fill.background()
        # Shallower arrowhead than the 0.5 default: a deep V eats almost half the slice and
        # leaves no flat body for the label, which is what drove the right-edge clipping of
        # 프로토타입 and the captions. ARROW_ADJ widens the flat midriff that holds the text.
        if i > 0:
            sp.adjustments[0] = ARROW_ADJ

        # visible (non-overlapped) face of this chevron, for downstream alignment
        face_lefts.append(x + (0 if i == 0 else overlap))
        face_widths.append(seg_w - (0 if i == 0 else overlap))

        # ── label geometry: keep every glyph inside the chevron's solid body ──────
        # A right-pointing CHEVRON's body is widest at the vertical centre and its right
        # edge recedes toward the top/bottom as the arrow tapers to its point. With the
        # ARROW_ADJ adjustment the arrowhead horizontal depth is x1 = ARROW_ADJ·min(w,h),
        # and at a vertical offset |dy| from centre the right-solid edge sits at
        #     x + seg_w − x1·(|dy| / (band_h/2)).
        # We CENTRE the label stack on the midriff (widest body) and size each line's box
        # to the flat-body width AT THAT LINE'S OWN HEIGHT, with word_wrap ON. So a long
        # name (프로토타입) wraps to a clean second line INSIDE the body and caption tails
        # wrap before reaching the next chevron's V-notch — no more right-edge clipping.
        arrow_x1 = ARROW_ADJ * min(seg_w, band_h)  # chevron arrowhead horizontal depth
        half_h = band_h / 2.0
        pentagon = (i == 0)

        def body_right_at(y_emu):
            """Right edge of the chevron's solid body at absolute y (EMU)."""
            if pentagon:
                return x + seg_w                    # pentagon: flat right edge
            dy = abs(y_emu - (top + half_h))
            return (x + seg_w) - arrow_x1 * (dy / half_h)

        def body_left_at(y_emu):
            """Left edge of the chevron's solid body at absolute y (EMU). The CHEVRON's
            back is a concave V cutting in deepest (by x1) at the vertical centre and
            tapering to the slice edge at top/bottom; the pentagon has a flat back."""
            if pentagon:
                return x                            # pentagon: flat back edge
            dy = abs(y_emu - (top + half_h))
            return x + arrow_x1 * (1 - dy / half_h)

        pad_l = int(Pt(10)) if pentagon else int(overlap + Pt(7))
        tx = x + pad_l

        tf = sp.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0; tf.margin_right = 0
        tf.margin_top = 0; tf.margin_bottom = 0

        # number badge: a white circle carrying the step number in the mode colour,
        # seated at the chevron's vertical centre on its left.
        badge = int(min(Inches(0.40), band_h * 0.32))
        bx = tx
        by = int(top + (band_h - badge) / 2)
        badge_bottom = by + badge
        add_rect(slide, bx, by, badge, badge, fill=Palette.WHITE, shape=MSO_SHAPE.OVAL)
        add_text(slide, bx, by, badge, badge, num, size=15, bold=True,
                 color=fill, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

        # ── three-row label block, CENTRED on the chevron midriff ─────────────────
        #   • NAME (Korean) + EN sit to the RIGHT of the badge, in the upper band where
        #     the flat body is widest. The name is auto-fit to ONE line: a long name
        #     (프로토타입) is drawn one step smaller rather than wrapping mid-word into
        #     프로토타 / 입 — the QA defect on the highlighted chevron. The reserved band
        #     still holds two lines so any name that even at the floor size cannot fit
        #     wraps cleanly inside the body instead of clipping.
        #   • The CAPTION sits BELOW the badge, so it can span the FULL flat width from
        #     `tx` (not just the narrow column right of the badge) — that extra room lets
        #     every one-line caption fit without wrapping into the next chevron's notch.
        lx = bx + badge + int(Pt(7))
        rm = int(Pt(6))                            # margin off the tapering slope
        name_lh = int(Pt(13) * 1.30)               # one line of the 13pt name
        name_h = 2 * name_lh                       # reserve two lines for the longest name
        en_h = int(Pt(9.5) * 1.30)
        gap = int(Pt(3))
        desc_h = int(Inches(0.34))
        block_h = name_h + en_h + gap + desc_h
        block_top = int(top + (band_h - block_h) / 2)

        def width_from(x_start, y_centre):
            return max(int(Inches(0.42)),
                       int(body_right_at(y_centre)) - x_start - rm)

        # NAME: bottom-anchored in its 2-line band so a single-line name sits snug above
        # the EN line. The available flat width recedes lower in the band (the arrow
        # taper), so measure where a single bottom-anchored line actually lands.
        name_w = width_from(lx, block_top + name_h - name_lh / 2)

        # Auto-fit the name to one line: estimate its rendered width (a Hangul/CJK glyph
        # advances ~font-size pt; Latin/space ~0.55×) and step the size down from 13pt to
        # a 10.5pt floor until it fits `name_w`. This keeps multi-syllable names like
        # 프로토타입 on a single line on ANY chevron without touching the shared geometry;
        # word_wrap stays ON as a safety net for names too long even at the floor.
        def _est_w_pt(s, sz):
            w = 0.0
            for ch in s:
                w += sz * (1.0 if ord(ch) > 0x2DFF else 0.55)
            return w
        name_sz = 13.0
        for cand in (13.0, 12.0, 11.0, 10.5):
            name_sz = cand
            if _est_w_pt(name, cand) * 12700 <= name_w:
                break
        name_box = add_text(slide, lx, block_top, name_w, name_h,
                            name, size=name_sz, bold=True, color=Palette.WHITE,
                            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM)
        name_box.text_frame.word_wrap = True

        en_top = block_top + name_h
        en_w = width_from(lx, en_top + en_h / 2)
        en_box = add_text(slide, lx, en_top, en_w, en_h,
                          en, size=9.5, bold=False, color=Palette.GREY_200,
                          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        en_box.text_frame.word_wrap = False

        # CAPTION: sits BELOW the badge so it can use the wide flat body, but its LEFT must
        # clear this chevron's concave back-notch at the caption's height (otherwise the
        # first syllable falls in the V and is clipped). Start it at the body's left edge
        # there; clamp the right to the body edge at the caption's lower (most-receded) y.
        # word_wrap ON is a safety net so it can never bleed into the next chevron's notch.
        if desc:
            desc_top = max(en_top + en_h + gap, badge_bottom + int(Pt(2)))
            desc_left = int(body_left_at(desc_top)) + int(Pt(3))
            desc_right = int(body_right_at(desc_top + desc_h)) - rm
            desc_w = max(int(Inches(0.42)), desc_right - desc_left)
            desc_box = add_text(slide, desc_left, desc_top, desc_w, desc_h,
                                desc, size=8.5, bold=False, color=Palette.GREY_100,
                                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            desc_box.text_frame.word_wrap = True

        x += seg_w - overlap

    # ── key-output strip: the tangible artefact of each mode, aligned beneath ──────
    if outputs:
        for i in range(n):
            is_key = (i == highlight)
            face_l = face_lefts[i]
            face_w = face_widths[i] - (overlap if i < n - 1 else 0)
            face_w = max(int(Inches(0.6)), face_w)
            line = Palette.ACCENT if is_key else Palette.GREY_200
            add_rect(slide, face_l, strip_top, face_w, strip_h, fill=Palette.GREY_100,
                     line=line, line_w=Pt(1.25) if is_key else Pt(0.75),
                     shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            # accent tick on the key tile's left edge keys it to the highlighted mode
            add_rect(slide, face_l, strip_top, int(Pt(3)), strip_h,
                     fill=Palette.ACCENT if is_key else Palette.GREY_400)
            txt = outputs[i] if i < len(outputs) else ""
            add_text(slide, face_l + int(Pt(9)), strip_top, face_w - int(Pt(12)), strip_h,
                     txt, size=9.5, bold=is_key,
                     color=Palette.ACCENT if is_key else Palette.GREY_900,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── feedback loop: a sweeping return arrow from Test back to the front ─────────
    # The signature of Design Thinking is iteration — learning from Test feeds back to
    # refine earlier modes. A built-in U-turn arrow spans the band beneath the chevrons,
    # its head pointing left (back toward 공감/정의) to read as "go round again".
    last_cx = face_lefts[n - 1] + face_widths[n - 1] // 2
    first_cx = face_lefts[0] + face_widths[0] // 2
    loop_l = first_cx
    loop_w = max(int(Inches(1.0)), last_cx - first_cx)
    arr = slide.shapes.add_shape(MSO_SHAPE.LEFT_ARROW, int(loop_l),
                                 int(loop_top + Pt(6)), int(loop_w), int(loop_h - Pt(18)))
    arr.shadow.inherit = False
    arr.fill.solid(); arr.fill.fore_color.rgb = Palette.ACCENT
    arr.line.fill.background()
    arr.adjustments[0] = 0.32        # slimmer head/tail so the bar reads as a flow rail
    arr.adjustments[1] = 0.52
    if loop_label:
        add_text(slide, int(loop_l), int(loop_top + Pt(6)), int(loop_w),
                 int(loop_h - Pt(18)), loop_label, size=10.5, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "공감에서 출발해 프로토타입·검증을 반복해야 진짜 사용자 문제를 푼다",
                     kicker="디자인씽킹 5단계 · 혁신 프레임워크",
                     source="출처: 예시 데이터 · 디자인씽킹 5단계")
    # 5단계: 공감 → 정의 → 발상 → 프로토타입 → 검증 (프로토타입을 ACCENT로 강조)
    modes = [
        {"num": "1", "en": "Empathize", "name": "공감",      "desc": "관찰·심층 인터뷰"},
        {"num": "2", "en": "Define",    "name": "정의",      "desc": "핵심 문제 정의"},
        {"num": "3", "en": "Ideate",    "name": "발상",      "desc": "아이디어 발산"},
        {"num": "4", "en": "Prototype", "name": "프로토타입", "desc": "시제품 제작"},
        {"num": "5", "en": "Test",      "name": "검증",      "desc": "테스트·학습"},
    ]
    outputs = [
        "공감지도·페르소나",
        "문제 정의문(POV)",
        "아이디어 후보군",
        "MVP 시제품",
        "검증 인사이트",
    ]
    add_design_thinking(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                        modes, highlight=3, outputs=outputs)
    add_legend(slide, MARGIN, Inches(6.6),
               ["프로토타입 (핵심)", "디자인씽킹 단계", "반복 루프"],
               [Palette.ACCENT, Palette.NAVY, Palette.ACCENT])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "디자인씽킹은 한 번에 끝나는 직선 과정이 아니다. 검증에서 얻은 학습을 "
                "프로토타입·정의 단계로 되돌려 빠르게 반복할수록, 적은 비용으로 진짜 "
                "사용자 니즈에 도달한다.")
