"""피쉬본(이시카와) 다이어그램 — a horizontal spine arrow into the Effect head, with diagonal
cause bones (the 6M categories) feeding it, each carrying sub-cause twigs.

The classic root-cause framework: a thick horizontal SPINE arrow points right into the
EFFECT head (the problem being analysed). 4–6 CATEGORY bones branch off the spine at an
angle — alternating above and below and slanting toward the head — so the picture reads as
a fish skeleton flowing into the problem. Each bone ends in a category label box (e.g. the
6M: 사람·설비·방법·자재·측정·환경) and carries a few sub-cause twigs along its length. The
Effect head is the lone ACCENT (teal) — it is the message everything points at; the bones
and category boxes recede to navy/greys (data-ink discipline).

python-pptx has no line-segment primitive, so the slanted bones (and their twigs) are thin
rotated rectangles — the same connector idiom the journey/slopegraph components use — while
the spine is a real right-arrow autoshape. All self-contained autoshapes (no native chart)
so it always renders cleanly inside its box.
"""
import math
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# Canonical 6M categories, paired (Korean label, English caption). add_fishbone takes the
# first `n` of these when no explicit categories are given.
_SIX_M = [
    ("사람",   "Man"),
    ("설비",   "Machine"),
    ("방법",   "Method"),
    ("자재",   "Material"),
    ("측정",   "Measurement"),
    ("환경",   "Environment"),
]


def _segment(slide, x1, y1, x2, y2, thick, color):
    """A straight bone/twig from (x1,y1) to (x2,y2) drawn as a thin rotated rectangle.

    python-pptx has no line primitive; a thin rectangle rotated about its own center to
    the segment angle is the library's standard connector idiom (see customer_journey).
    """
    dx, dy = x2 - x1, y2 - y1
    length = max(1.0, math.hypot(dx, dy))
    cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    t = int(thick)
    sp = add_rect(slide, int(cx - length / 2.0), int(cy - t / 2.0),
                  int(length), t, fill=color)
    sp.rotation = math.degrees(math.atan2(dy, dx))
    return sp


def add_fishbone(slide, left, top, width, height, categories=None, effect=None,
                 colors=None, slant_deg=32, head_frac=0.20):
    """Draw an Ishikawa (fishbone) diagram inside the (left, top, width, height) box.

    categories: list describing the cause bones, length 4–6. Each item is either
        (ko_label, en_caption)               — a bone with no twigs, or
        (ko_label, en_caption, [twig, ...])  — a bone carrying sub-cause twig labels.
        A bare str is also accepted (label only). Defaults to the canonical 6M
        (사람·설비·방법·자재·측정·환경), trimmed to four when none are supplied.
    effect: (ko_label, en_caption) for the Effect head at the right tip of the spine —
        the problem being analysed. Defaults to a generic 품질 문제 / Quality Issue. This
        is the lone ACCENT.
    slant_deg: bone angle from the spine, in degrees; bones above the spine slant up, the
        ones below slant down, all leaning toward the head so the skeleton "flows" right.
    head_frac: width of the Effect-head column as a fraction of the box width.

    Layout — the spine arrow runs along the vertical midline from the left edge to the
    Effect head on the right; bones alternate above/below the spine and attach at evenly
    spaced ribs; category boxes cap the outer bone ends; twigs hang off each bone.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES

    # ── normalize categories to (ko, en, [twigs]) triples ─────────────────────
    cats = list(categories) if categories else [(k, e, []) for k, e in _SIX_M[:4]]
    norm = []
    for c in cats:
        if isinstance(c, (tuple, list)):
            ko = c[0]
            en = c[1] if len(c) > 1 else None
            tw = list(c[2]) if len(c) > 2 and c[2] else []
        else:
            ko, en, tw = c, None, []
        norm.append((ko, en, tw))
    n = max(1, len(norm))

    cy = top + height // 2                       # spine vertical center

    # ── carve a head column on the right for the Effect box ───────────────────
    head_w = int(min(width * head_frac, Inches(2.05)))
    head_h = int(min(height * 0.40, Inches(1.7)))
    head_l = left + width - head_w
    spine_x0 = left                              # spine tail (left)
    spine_x1 = head_l - int(Inches(0.06))        # spine tip meets the head box

    # ── spine: a thick right-pointing arrow into the Effect head (navy) ───────
    spine_t = int(Pt(7))
    sp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, spine_x0,
                                int(cy - spine_t / 2), spine_x1 - spine_x0, spine_t)
    sp.shadow.inherit = False
    sp.fill.solid(); sp.fill.fore_color.rgb = Palette.NAVY
    sp.line.fill.background()
    # keep the arrowhead modest so the shaft stays a clean horizontal spine
    try:
        sp.adjustments[0] = 0.55       # head length fraction (of height)
        sp.adjustments[1] = 0.55       # head width fraction
    except (IndexError, ValueError):
        pass

    # ── bone geometry. Each bone leaves the spine and runs up/down-and-back toward the
    # tail; its outer end is capped by a category box. We size the bone REACH first
    # (bounded so the outer end + box stay inside the box both vertically and to the
    # left), then lay the ribs left→right so the skeleton fills the shaft up to the head.
    slant = math.radians(slant_deg)
    cosA, sinA = math.cos(slant), math.sin(slant)

    # category label box geometry (caps the outer end of each bone)
    cbox_w = int(min(Inches(1.55), width * 0.20))
    cbox_h = int(Inches(0.52))

    # vertical bound: the outer end (rise = reach·sinA) plus half a box must fit the
    # half-height. horizontal bound keeps the whole figure proportionate on the shaft.
    max_rise = height / 2 - cbox_h / 2 - int(Inches(0.10))
    reach = int(min(Inches(2.6), max_rise / max(0.2, sinA), width * 0.30 / max(0.2, cosA)))
    bone_dx = reach * cosA                     # horizontal back-projection of one bone

    # pair count: top/bottom bones share rib x-positions so the skeleton looks symmetric
    pairs = (n + 1) // 2

    # leftmost rib so the leftmost bone's outer end + its label box just clear the left
    # edge; ribs then march right, stopping shy of the head so the last bone stays on
    # the clean shaft. Ribs are evenly spaced across whatever room remains.
    first_rx = left + int(bone_dx) + int(cbox_w / 2) + int(Inches(0.05))
    last_rx = spine_x1 - int(Inches(0.10))
    if pairs > 1:
        rib_dx = (last_rx - first_rx) / (pairs - 1)
    else:
        rib_dx = 0
        first_rx = (first_rx + last_rx) // 2   # single pair: center it on the shaft

    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600]

    for i, (ko, en, twigs) in enumerate(norm):
        above = (i % 2 == 0)                     # 0,2,4 above; 1,3,5 below
        col = i // 2                             # which rib pair
        rx = int(first_rx + rib_dx * col)        # rib attach x on the spine

        sign = -1 if above else 1                # screen y grows downward
        # outer (label) end of the bone: up/down by the slant, and back toward the tail
        ox = int(rx - reach * cosA)
        oy = int(cy + sign * reach * sinA)

        bone_color = muted[i % len(muted)]
        _segment(slide, rx, cy, ox, oy, Pt(2.6), bone_color)

        # ── category label box at the outer bone end ──────────────────────────
        bx = int(ox - cbox_w / 2)
        # nudge the box outward (away from the spine) so it never overlaps the shaft
        by = int(oy - cbox_h / 2) + (-(int(Inches(0.04))) if above else int(Inches(0.04)))
        cbox = add_rect(slide, bx, by, cbox_w, cbox_h, fill=bone_color,
                        line=Palette.WHITE, line_w=Pt(1.25),
                        shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        tf = cbox.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = int(Pt(2)); tf.margin_right = int(Pt(2))
        tf.margin_top = int(Pt(1)); tf.margin_bottom = int(Pt(1))
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = ko
        r.font.size = Pt(11.5); r.font.bold = True
        r.font.name = FONT; r.font.color.rgb = Palette.WHITE
        if en:
            p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run(); r2.text = en
            r2.font.size = Pt(8); r2.font.name = FONT
            r2.font.color.rgb = Palette.GREY_200

        # ── sub-cause twigs: short ticks off the bone, each with a horizontal caption ──
        # Twigs sit between the rib (inner) and the label box (outer), spaced along the
        # bone. Each is a short tick stubbing off the bone (away from the spine); its
        # caption reads horizontally fully in the OPEN WEDGE outside the bone — above an
        # upper bone, below a lower one — so the diagonal never crosses the text.
        if twigs:
            tn = len(twigs)
            tick = int(Inches(0.16))            # tick stub length off the bone
            clear = int(Inches(0.035))          # min vertical gap to bone / box
            lab_h = int(Inches(0.20))
            # bone slope (screen units): well-defined since ox != rx (cosA > 0).
            slope = (oy - cy) / float(ox - rx)
            # category-box vertical band (the caption must never sit on it).
            box_top, box_bot = by, by + cbox_h
            box_l, box_r = bx, bx + cbox_w
            for j, tw in enumerate(twigs):
                # Anchor in the bone's INNER band (near the spine): the INNER twig (j=0)
                # sits closest to the rib with a narrower caption; later twigs step out
                # toward mid-bone with a wider caption. Every caption is parked in the
                # OPEN WEDGE clear of the bone, and off the outer category box.
                frac = j / (tn - 1) if tn > 1 else 0.0          # 0 (inner) → 1 (outer)
                f = 0.20 + frac * 0.26
                lab_w = int(Inches(1.00) + (Inches(1.50) - Inches(1.00)) * frac)
                ax = int(rx + (ox - rx) * f)
                ay = int(cy + (oy - cy) * f)
                # short tick straight out from the bone (away from the spine)
                ty = int(ay + sign * tick)
                _segment(slide, ax, ay, ax, ty, Pt(1.2), Palette.GREY_400)
                # Caption box ends just before the tick and grows back toward the tail, so
                # it spans x ∈ [lx, ax]. The bone is most-encroaching at the OUTER end of
                # that span (x = lx); park the caption clear of THAT bone y so the diagonal
                # never crosses the text. If the box also shares the caption's x-band, sit
                # the caption in the open channel between the box edge and the bone.
                lx = int(ax - lab_w + int(Inches(0.04)))
                rxr = lx + lab_w
                # bone y across the caption span; take the edge nearest the wedge (the
                # most-encroaching point) so the diagonal never crosses the text.
                by_lx = ay + slope * (lx - ax)
                by_rx = ay + slope * (rxr - ax)
                bone_near = min(by_lx, by_rx) if above else max(by_lx, by_rx)
                overlaps_box = (lx < box_r and rxr > box_l)
                if above:                                       # caption sits ABOVE the bone
                    ly = int(bone_near - clear - lab_h)
                    if overlaps_box:
                        # park in the open channel between box-bottom and the bone if it
                        # fits there; otherwise lift the caption fully ABOVE the box.
                        if box_bot + clear + lab_h <= bone_near - clear:
                            ly = int(box_bot + clear)
                        else:
                            ly = int(box_top - clear - lab_h)
                else:                                           # caption sits BELOW the bone
                    ly = int(bone_near + clear)
                    if overlaps_box:
                        if box_top - clear - lab_h >= bone_near + clear:
                            ly = int(box_top - clear - lab_h)
                        else:
                            ly = int(box_bot + clear)
                cap = add_text(slide, lx, ly, lab_w, lab_h, tw, size=9,
                               color=Palette.NAVY, align=PP_ALIGN.RIGHT,
                               anchor=MSO_ANCHOR.TOP)
                # word_wrap off → a slightly long caption overhangs LEFT into open air
                # rather than wrapping into orphan syllables (rules: no orphaned syllables).
                cap.text_frame.word_wrap = False

    # ── Effect head: the problem, in ACCENT — the message everything points at ──
    eff = effect or ("품질 문제", "Quality Issue")
    eff_ko, eff_en = eff if isinstance(eff, (tuple, list)) else (eff, None)
    ebox = add_rect(slide, head_l, int(cy - head_h / 2), head_w, head_h,
                    fill=Palette.ACCENT, line=Palette.WHITE, line_w=Pt(1.5),
                    shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = ebox.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = int(Pt(4)); tf.margin_right = int(Pt(4))
    tf.margin_top = int(Pt(2)); tf.margin_bottom = int(Pt(2))
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = eff_ko
    r.font.size = Pt(13); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = Palette.WHITE
    if eff_en:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = eff_en
        r2.font.size = Pt(9); r2.font.name = FONT
        r2.font.color.rgb = Palette.GREY_100

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "배송 지연은 설비·방법 두 축의 근본 원인에서 비롯된다",
                     kicker="피쉬본(이시카와) 다이어그램",
                     source="출처: 예시 데이터 · 6M 원인 분류")
    categories = [
        ("사람", "Man",        ["숙련도 편차", "교대 인수인계 누락"]),
        ("설비", "Machine",    ["분류기 노후", "예방정비 부족"]),
        ("방법", "Method",     ["피킹 동선 비효율", "표준작업 미준수"]),
        ("자재", "Material",   ["포장재 결품", "라벨 오류"]),
        ("측정", "Measurement",["리드타임 미계측", "오더 정확도 누락"]),
        ("환경", "Environment",["피크 물량 집중", "창고 혼잡"]),
    ]
    add_fishbone(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                 categories=categories, effect=("배송 지연 증가", "Late Delivery"))
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "여섯 갈래 원인 중 설비 노후와 피킹 동선 비효율이 지연에 가장 크게 "
                "기여한다. 분류기 교체와 동선 재설계에 개선 자원을 우선 투입하라.")
