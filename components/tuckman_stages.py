"""Tuckman 팀 발달 단계 — the five sequential stages a team travels to high performance.

Bruce Tuckman's model: a team does not perform on day one; it matures through five ordered
stages — Forming → Storming → Norming → Performing → Adjourning. Each stage is a prerequisite
for the next (a team that never works through 갈등기/Storming stalls there), so the canonical
depiction is a left→right interlocking chevron flow that reads as a gated sequence of team
maturity — NOT a performance curve. Each chevron carries a sequence NUMBER (the stages are
strictly ordered), a Korean stage name, and its English name; a short descriptor card beneath
each chevron names the stage's defining team behaviour and the leader's focus there.

One stage carries the strategic message in ACCENT (by default 성취기/Performing — the goal
state where productivity peaks); the rest are muted navy (data-ink discipline). Greys are
reserved for the descriptor cards and the connecting motion, so the flow reads as one navy
sequence with a single teal focus. Chevron captions are overlaid as separate centered
textboxes (not the chevrons' own text frames) so the arrowhead/notch never clips a
Korean+English label.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# Canonical five stages: (number, Korean name, English name, defining behaviour, leader focus).
# The number leads each chevron because Tuckman's stages are a strict ordered sequence.
_STAGES = [
    ("1", "형성기", "Forming",    "상호 탐색·역할 모호",   "방향 제시·목표 정렬"),
    ("2", "갈등기", "Storming",   "의견 충돌·주도권 경쟁", "갈등 중재·규칙 합의"),
    ("3", "규범기", "Norming",    "규범 정착·신뢰 형성",   "권한 위임·협업 촉진"),
    ("4", "성취기", "Performing", "자율적 고성과·시너지",   "지원·성과 가속"),
    ("5", "해체기", "Adjourning", "과업 종료·팀 해산",     "성과 회고·전환 지원"),
]


def _autoshape(slide, shape, x, y, w, h, fill, adj=None):
    """A filled, white-outlined autoshape with shadow off (no text).

    `adj` overrides the single arrowhead-depth handle on CHEVRON/PENTAGON; a smaller value
    yields a shallower head and a wider straight body for the label.
    """
    sp = slide.shapes.add_shape(shape, int(x), int(y), int(w), int(h))
    sp.shadow.inherit = False
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    sp.line.color.rgb = Palette.WHITE; sp.line.width = Pt(1)
    if adj is not None and len(sp.adjustments):
        sp.adjustments[0] = adj
    return sp


def _chevron_label(slide, x, y, w, h, num, title, sub, num_color, text_color, sub_color):
    """A centered three-line caption overlaid on a chevron body: a small sequence NUMBER,
    a bold Korean stage name, and a muted English name."""
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run(); r0.text = "STEP " + num
    r0.font.size = Pt(10); r0.font.bold = True
    r0.font.name = FONT; r0.font.color.rgb = num_color
    p1 = tf.add_paragraph(); p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run(); r1.text = title
    r1.font.size = Pt(15); r1.font.bold = True
    r1.font.name = FONT; r1.font.color.rgb = text_color
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = sub
        r2.font.size = Pt(9.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return box


def add_tuckman_stages(slide, left, top, width, height, stages=None, colors=None,
                       highlight=3, overlap=Pt(12), show_cards=True,
                       card_h=Inches(1.5)):
    """Draw the Tuckman team-development model as a five-stage chevron flow inside the box.

    stages: list of (number, title, sub, behaviour, focus) — the ordered stages, left→right.
        Defaults to the canonical five (형성기 / 갈등기 / 규범기 / 성취기 / 해체기). `behaviour`
        and `focus` feed the descriptor card under each chevron and may be omitted (cards skip
        any missing line).
    highlight: index of the stage drawn in ACCENT (the message — by default 성취기/Performing,
        the high-performance goal state); the rest mute to navy.
    show_cards: when True, a descriptor card sits under each chevron with the stage's defining
        team behaviour (bold) and the leader's focus (muted). Pass False for a bare chevron band.
    card_h: height reserved at the bottom for the descriptor cards.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or _STAGES
    n = len(stages)
    overlap = int(overlap)

    # vertical split: chevron band on top, optional descriptor cards below
    band_h = height
    gap = int(Inches(0.16))
    if show_cards:
        band_h = height - int(card_h) - gap

    # ── chevron sequence: PENTAGON first (flat left), CHEVRON for the rest ─────
    seg_w = (width + overlap * (n - 1)) // n if n else width
    # Shallow the arrowhead so each chevron keeps a wide straight body for its caption.
    # The depth (`head`) is also the depth of the left V-notch on a CHEVRON; a smaller
    # value pulls that notch back so a centred caption is not bitten by it.
    adj = 0.16
    head = int(band_h * adj)             # arrowhead/notch horizontal depth at this adjustment
    pad = int(Pt(3))                     # extra clearance so no glyph kisses the notch tip

    centers = []                         # remember each chevron body center for the cards below
    pitch_centers = []                   # chevron-to-chevron pitch centers (even spacing) for cards
    pitch = seg_w - overlap              # left-edge→left-edge advance between chevrons
    x = left
    for i, st in enumerate(stages):
        is_first = (i == 0)
        shape = MSO_SHAPE.PENTAGON if is_first else MSO_SHAPE.CHEVRON
        # navy for every stage, teal for the one highlighted message stage; greys never
        # color a chevron here (the descriptor cards carry grey), so the flow reads as one
        # navy gated sequence with a single teal focus.
        is_msg = (highlight is not None and i == highlight)
        fill = Palette.ACCENT if is_msg else Palette.NAVY
        _autoshape(slide, shape, x, top, seg_w, band_h, fill, adj=adj)

        num, title, sub = st[0], st[1], (st[2] if len(st) > 2 else None)
        # Centre the caption on the *visible body*, not the bounding box. A CHEVRON's body
        # runs from the notch tip (x+head) to the arrowhead tip (x+seg_w); a PENTAGON
        # (first segment) has a flat left edge so its body starts at x. Place the box left
        # edge past the notch (+pad) and mirror it about the body centre, so the centred
        # caption clears the V-notch and reads centred on the chevron.
        body_l = x + (0 if is_first else head) + pad
        body_c = x + ((0 if is_first else head) + seg_w) / 2.0
        half = body_c - body_l
        # the sequence number sits lighter on the accent stage so the teal block isn't muddy
        num_color = Palette.GREY_200 if is_msg else Palette.GREY_400
        _chevron_label(slide, int(body_l), top, max(int(Inches(0.5)), int(2 * half)),
                       band_h, num, title, sub, num_color, Palette.WHITE, Palette.GREY_200)
        centers.append(int(body_c))
        # Card center sits on the chevron *pitch* (left edge + half a segment), giving an
        # even row of cards under the flow. Using the pitch center (not the right-shifted
        # visible-body center) keeps equal gutters on both sides so the card can claim the
        # full pitch width — wide enough for two-line Korean to break on its space.
        pitch_centers.append(int(x + seg_w / 2.0))
        x += pitch

    # ── descriptor cards: one under each chevron body (behaviour + leader focus) ─
    if show_cards:
        cy = top + band_h + gap
        ch = int(card_h)
        # Cards sit centred on the chevron *pitch* (even row), so each card can claim the
        # full pitch width minus one visible gutter — much wider than centring on the
        # right-shifted body centre allowed. The extra width lets two-line Korean
        # descriptors break on their space instead of mid-token into orphan syllables
        # (e.g. 경/쟁, 시너/지, 정/렬). A small inner pad keeps the same generous text width.
        gutter = int(Pt(8))
        cw = int(pitch) - gutter
        ipad = int(Pt(5))
        for i, st in enumerate(stages):
            is_msg = (highlight is not None and i == highlight)
            behaviour = st[3] if len(st) > 3 else ""
            focus = st[4] if len(st) > 4 else ""
            cx = pitch_centers[i]
            px = int(cx - cw / 2)
            # white card with a thin coloured top edge keying it to its stage colour
            edge = Palette.ACCENT if is_msg else Palette.NAVY
            add_rect(slide, px, cy, cw, ch, fill=Palette.WHITE,
                     line=Palette.GREY_200, line_w=Pt(1))
            add_rect(slide, px, cy, cw, int(Pt(4)), fill=edge)
            ty = cy + int(Pt(4)) + ipad
            # defining team behaviour (bold, dark). 9.5pt on the now-wider pitch card +
            # a taller band (0.52 of the card) so a two-line Korean descriptor wraps on
            # its space and keeps each token whole instead of orphaning a single syllable
            # (e.g. 시너지 stays whole, not 시너 / 지).
            if behaviour:
                bh = int(ch * 0.52)
                add_text(slide, px + ipad, ty, cw - 2 * ipad, bh, behaviour,
                         size=9.5, bold=True,
                         color=(Palette.ACCENT if is_msg else Palette.GREY_900),
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
                ty += bh
            # leader's focus (muted). The "리더" label sits on its own eyebrow line and the
            # focus value drops to the next line, so the value claims the full card width
            # and wraps only on its OWN internal space (e.g. 갈등 중재 / 규칙 합의) — never
            # mid-token. Inlining "리더: " before the value ate first-line width and forced
            # an orphan syllable (정/렬, 합/의, 촉/진); the label/value split is robust for
            # any input because the prefix no longer competes with the value for a line.
            if focus:
                fbox = slide.shapes.add_textbox(px + ipad, ty,
                                                cw - 2 * ipad, cy + ch - ty - ipad)
                ftf = fbox.text_frame
                ftf.word_wrap = True
                ftf.vertical_anchor = MSO_ANCHOR.TOP
                ftf.margin_left = 0; ftf.margin_right = 0
                ftf.margin_top = 0; ftf.margin_bottom = 0
                pe = ftf.paragraphs[0]; pe.alignment = PP_ALIGN.CENTER
                re_ = pe.add_run(); re_.text = "리더"
                re_.font.size = Pt(8); re_.font.bold = True
                re_.font.name = FONT; re_.font.color.rgb = Palette.GREY_400
                pv = ftf.add_paragraph(); pv.alignment = PP_ALIGN.CENTER
                rv = pv.add_run(); rv.text = focus
                rv.font.size = Pt(9); rv.font.bold = False
                rv.font.name = FONT; rv.font.color.rgb = Palette.GREY_600

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "팀은 갈등기를 거쳐야 성취기에 도달하며, 고성과는 갈등 관리에서 시작된다",
                     kicker="Tuckman 팀 발달 단계",
                     source="출처: 예시 데이터 · Tuckman Stages of Team Development")
    # 5단계: 형성기 → 갈등기 → 규범기 → 성취기 → 해체기
    # (번호, 한글 단계명, 영문, 팀 특성, 리더 역할)
    stages = [
        ("1", "형성기", "Forming",    "상호 탐색·역할 모호",   "방향 제시·목표 정렬"),
        ("2", "갈등기", "Storming",   "의견 충돌·주도권 경쟁", "갈등 중재·규칙 합의"),
        ("3", "규범기", "Norming",    "규범 정착·신뢰 형성",   "권한 위임·협업 촉진"),
        ("4", "성취기", "Performing", "자율적 고성과·시너지",   "지원·성과 가속"),
        ("5", "해체기", "Adjourning", "과업 종료·팀 해산",     "성과 회고·전환 지원"),
    ]
    add_tuckman_stages(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                       stages, highlight=3)
    add_legend(slide, MARGIN, Inches(6.62),
               ["성취기(고성과 목표)", "기타 발달 단계"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "많은 팀이 갈등기(Storming)에서 정체된다. 이 단계의 충돌을 회피하지 말고 "
                "규칙 합의와 중재로 정면 돌파해야 성취기의 고성과로 넘어갈 수 있다.")
