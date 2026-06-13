"""ADKAR change model — the five sequential building blocks of individual change.

Prosci's ADKAR: lasting change requires moving a person through five ordered states —
Awareness → Desire → Knowledge → Ability → Reinforcement. Each is a prerequisite for the
next, so the canonical depiction is a left→right interlocking chevron flow that reads as a
gated sequence: skip a block and the change stalls there. Each chevron carries its mnemonic
LETTER (A·D·K·A·R — the framework's signature), a Korean stage name, and an English sub.

One stage carries the strategic message in ACCENT (e.g. the current bottleneck); the rest
are muted navy/grey (data-ink discipline). An optional per-stage STATUS marker (a small
status pill under each chevron) flags where the organisation stands on each block — the
classic ADKAR barrier-point read. Labels are overlaid as separate centered textboxes (not the
chevrons' own text frames) so the arrowhead/notch never clips a Korean+English caption.
"""
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# Canonical five blocks: (letter, Korean name, English sub). The letter is the ADKAR
# mnemonic and the framework's signature, so it leads each chevron.
_STAGES = [
    ("A", "인식", "Awareness"),
    ("D", "욕구", "Desire"),
    ("K", "지식", "Knowledge"),
    ("A", "능력", "Ability"),
    ("R", "강화", "Reinforcement"),
]

# Status marker palette: a small pill under a chevron. ACCENT = the message/bottleneck
# block. To keep all four states color-separable while teal stays the single accent,
# "done" is solid navy and "ontrack" is mid-grey GREY_600 (distinct from navy and from
# the lighter "todo" GREY_400, and dark enough to host white pill text). "todo" is the
# light grey GREY_400 (dark text). Two navies would collapse done/ontrack into one read.
_STATUS_COLOR = {
    "done":    Palette.NAVY,
    "ontrack": Palette.GREY_600,
    "gap":     Palette.ACCENT,
    "risk":    Palette.ACCENT,
    "todo":    Palette.GREY_400,
}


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


def _label(slide, x, y, w, h, letter, title, sub, letter_color, text_color, sub_color):
    """A centered three-line label overlaid on a chevron body: a big mnemonic LETTER,
    a bold Korean stage name, and a muted English sub."""
    box = slide.shapes.add_textbox(int(x), int(y), int(w), int(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run(); r0.text = letter
    r0.font.size = Pt(22); r0.font.bold = True
    r0.font.name = FONT; r0.font.color.rgb = letter_color
    p1 = tf.add_paragraph(); p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run(); r1.text = title
    r1.font.size = Pt(12.5); r1.font.bold = True
    r1.font.name = FONT; r1.font.color.rgb = text_color
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = sub
        r2.font.size = Pt(9); r2.font.name = FONT
        r2.font.color.rgb = sub_color
    return box


def add_adkar(slide, left, top, width, height, stages=None, statuses=None,
              colors=None, highlight=None, overlap=Pt(12), status_h=Inches(0.5),
              status_labels=None):
    """Draw the ADKAR change model as a five-stage chevron flow inside the box.

    stages: list of (letter, title, sub) — the ordered building blocks, left→right.
        Defaults to the canonical A·D·K·A·R five (인식 / 욕구 / 지식 / 능력 / 강화).
    statuses: optional list, one per stage, of either a status KEY
        ("done"/"ontrack"/"gap"/"risk"/"todo") or a (key, text) tuple. When given, a small
        status pill is drawn under each chevron — the classic ADKAR barrier-point read.
        Pass None to omit the status track entirely.
    highlight: index of the stage drawn in ACCENT (the message/bottleneck block). If None
        and statuses are given, the first "gap"/"risk" stage is highlighted; otherwise no
        chevron is accented.
    status_labels: optional {key: text} overriding the default Korean status captions.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or _STAGES
    n = len(stages)
    overlap = int(overlap)

    # default status captions (Korean) — overridable per call
    cap = {"done": "완료", "ontrack": "진행 중", "gap": "최대 장벽",
           "risk": "취약", "todo": "미착수"}
    if status_labels:
        cap.update(status_labels)

    # normalise statuses to a list of (key, caption) or None
    norm = None
    if statuses is not None:
        norm = []
        for s in statuses:
            if s is None:
                norm.append(None)
            elif isinstance(s, (tuple, list)):
                key = s[0]
                txt = s[1] if len(s) > 1 and s[1] is not None else cap.get(key, "")
                norm.append((key, txt))
            else:
                norm.append((s, cap.get(s, "")))

    # pick the highlighted (message) chevron: explicit > first gap/risk > none
    if highlight is None and norm is not None:
        for i, s in enumerate(norm):
            if s is not None and s[0] in ("gap", "risk"):
                highlight = i
                break

    # vertical split: chevron band on top, optional status track below
    band_h = height
    if norm is not None:
        band_h = height - int(status_h) - int(Inches(0.10))

    # ── chevron sequence: PENTAGON first (flat left), CHEVRON for the rest ─────
    seg_w = (width + overlap * (n - 1)) // n if n else width
    # Shallow the arrowhead so each chevron keeps a wide straight body for its label.
    # The depth (`head`) is also the depth of the left V-notch on a CHEVRON; a smaller
    # value pulls that notch back so a centred caption is not bitten by it.
    adj = 0.16
    head = int(band_h * adj)             # arrowhead/notch horizontal depth at this adjustment
    pad = int(Pt(3))                     # extra clearance so no glyph kisses the notch tip

    centers = []                         # remember each chevron body center for the status pills
    x = left
    for i, st in enumerate(stages):
        is_first = (i == 0)
        shape = MSO_SHAPE.PENTAGON if is_first else MSO_SHAPE.CHEVRON
        # navy for every block, teal for the one highlighted message block; greys never
        # color a chevron here (the status pills carry grey), so the flow reads as one
        # navy gated sequence with a single teal focus.
        fill = Palette.ACCENT if (highlight is not None and i == highlight) else Palette.NAVY
        _autoshape(slide, shape, x, top, seg_w, band_h, fill, adj=adj)

        letter, title, sub = st if isinstance(st, (tuple, list)) else (st, "", None)
        # Centre the label on the *visible body*, not the bounding box. A CHEVRON's body
        # runs from the notch tip (x+head) to the arrowhead tip (x+seg_w); a PENTAGON
        # (first segment) has a flat left edge so its body starts at x. Place the box left
        # edge past the notch (+pad) and mirror it about the body centre, so the centred
        # caption clears the V-notch and reads centred on the chevron.
        body_l = x + (0 if is_first else head) + pad
        body_c = x + ((0 if is_first else head) + seg_w) / 2.0
        half = body_c - body_l
        _label(slide, int(body_l), top, max(int(Inches(0.5)), int(2 * half)), band_h,
               letter, title, sub, Palette.WHITE, Palette.WHITE, Palette.GREY_200)
        centers.append(int(body_c))
        x += seg_w - overlap

    # ── status track: a small pill centered under each chevron body ───────────
    if norm is not None:
        sy = top + band_h + int(Inches(0.10))
        sh = int(status_h)
        pill_w = int(seg_w * 0.72)
        for i, s in enumerate(norm):
            if s is None:
                continue
            key, txt = s
            sc = _STATUS_COLOR.get(key, Palette.GREY_400)
            cx = centers[i]
            px = int(cx - pill_w / 2)
            # ACCENT/NAVY pills carry white text; the light grey "todo" pill needs dark text.
            on_light = (sc == Palette.GREY_400)
            add_rect(slide, px, sy, pill_w, sh, fill=sc,
                     shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            add_text(slide, px, sy, pill_w, sh, txt, size=9.5, bold=True,
                     color=(Palette.GREY_900 if on_light else Palette.WHITE),
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "변화 동력(Desire) 단계가 최대 장벽이며, 여기에 변화관리 자원을 집중해야 한다",
                     kicker="ADKAR 변화 모델", source="출처: 예시 데이터 · Prosci ADKAR")
    # 5단계: 인식 → 욕구 → 지식 → 능력 → 강화 (letter, 한글 단계명, 영문)
    stages = [
        ("A", "인식", "Awareness"),
        ("D", "욕구", "Desire"),
        ("K", "지식", "Knowledge"),
        ("A", "능력", "Ability"),
        ("R", "강화", "Reinforcement"),
    ]
    # 단계별 현황: 인식 완료 → 욕구가 최대 장벽 → 지식 진행 → 능력·강화 미착수
    statuses = ["done", "gap", "ontrack", "todo", "todo"]
    add_adkar(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages, statuses)
    # legend swatches mirror the status pills so all four states are color-separable:
    # 완료=navy, 최대 장벽=teal accent, 진행 중=GREY_600, 미착수=GREY_400.
    add_legend(slide, MARGIN, Inches(6.62),
               ["완료", "최대 장벽", "진행 중", "미착수"],
               [Palette.NAVY, Palette.ACCENT, Palette.GREY_600, Palette.GREY_400])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "인식은 확보됐으나 구성원의 변화 동력(Desire)이 약해 전환이 멈춰 있다. "
                "성공 사례·인센티브로 Desire를 먼저 끌어올려라.")
