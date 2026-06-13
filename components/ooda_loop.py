"""OODA 루프 (Boyd's decision cycle) — sense-and-respond as a closed four-stage loop.

A self-contained ring framework (no native chart): four stage nodes sit at the compass
points — Observe (top) → Orient (right) → Decide (bottom) → Act (left) — and a curved
arrow in each quadrant carries the eye clockwise from one node to the next, closing the
loop back into Observe. The point of OODA is speed of iteration: whoever cycles faster
gets inside the opponent's loop, so the arrows form an unbroken, never-ending cycle around
a central hub. Boyd's key insight is that ORIENT is the schwerpunkt — the pivot where prior
experience, analysis and context reshape everything downstream — so Orient is drawn LARGEST
and carries the message in ACCENT (teal); Observe/Decide/Act mute to navy/greys (data-ink
discipline). python-pptx has no quarter-arc-with-head primitive, so each node is a plain
circle and each link a chevron arrowhead seated in the gap and rotated along the ring's
clockwise tangent.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The canonical four stages, clockwise from the top: (English, default Korean, one-line
# caption). Index 1 (Orient) is the pivot — the largest node and the ACCENT highlight.
_STAGES = [
    ("Observe", "관찰", "데이터·신호 수집"),     # 0 — top
    ("Orient",  "판단", "맥락·경험으로 해석"),    # 1 — right  (ACCENT, largest)
    ("Decide",  "결정", "방향·가설 선택"),        # 2 — bottom
    ("Act",     "실행", "신속 실행·검증"),        # 3 — left
]


def _node(slide, cx, cy, d, fill, en, ko, cap, num, en_size, ko_size, cap_size):
    """One circular stage node centered on (cx, cy): a step-number badge over the
    Korean name (bold), the English label, and a one-line caption — white type on the
    dark/teal fill."""
    x = int(cx - d / 2)
    y = int(cy - d / 2)
    add_rect(slide, x, y, d, d, fill=fill, line=Palette.WHITE, line_w=Pt(2),
             shape=MSO_SHAPE.OVAL)
    # Stack the labels as a vertically-centered block inside the circle.
    blk_h = int(d * 0.74)
    by = int(cy - blk_h / 2)
    row = blk_h / 4.0
    # step number badge, small and quiet, at the top of the stack
    add_text(slide, x, int(by), d, int(row * 0.8), str(num), size=int(en_size * 0.95),
             bold=True, color=Palette.WHITE, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.BOTTOM)
    # Korean stage name (the dominant label)
    add_text(slide, x, int(by + row * 0.85), d, int(row * 1.3), ko, size=ko_size,
             bold=True, color=Palette.WHITE, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    # English label
    add_text(slide, x, int(by + row * 2.1), d, int(row * 0.95), en, size=en_size,
             bold=True, color=Palette.WHITE, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    # one-line caption, muted. The caption box is widened beyond the circle diameter so
    # longer ~8-9 char Korean captions (e.g. '시장·경쟁 신호 수집') stay centered on one
    # line without their first/last glyphs being clipped at the narrow circle width; the
    # text is CENTER-aligned and word_wrap is on, so it sits over the dark fill cleanly.
    cap_w = int(d * 1.3)
    cap_x = int(cx - cap_w / 2)
    add_text(slide, cap_x, int(by + row * 3.0), cap_w, int(row), cap, size=cap_size,
             color=Palette.GREY_200, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_ooda(slide, left, top, width, height, stages=None, highlight=1,
             center_label="OODA", center_caption="의사결정 순환"):
    """Draw the OODA 루프 inside the (left, top, width, height) box.

    stages: list of 4 dicts, clockwise Observe→Orient→Decide→Act, each
        {"en": str,       # English label (default Observe/Orient/Decide/Act)
         "name": str,     # Korean stage name (default 관찰/판단/결정/실행)
         "caption": str}  # one-line description shown under the labels
        Defaults to the canonical four Boyd stages.
    highlight: index of the pivotal node — drawn LARGEST and filled in ACCENT (the
        message). Defaults to 1 / Orient — Boyd's schwerpunkt, where context reshapes the
        whole loop; the rest mute to navy/greys.
    center_label / center_caption: text for the small hub at the ring's center.

    Four nodes sit at the compass points (Observe top, Orient right, Decide bottom, Act
    left); a curved arrow in each quadrant carries the eye clockwise to the next stage,
    closing the loop so the cycle reads as never-ending and Orient reads as the pivot.
    Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or [dict(en=e, name=k, caption=c) for e, k, c in _STAGES]

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the smaller box dimension so the wheel always fits and stays round.
    span = min(width, height)
    orbit = int(span * 0.355)          # center → each node center
    d_node = int(span * 0.30)          # standard stage-node diameter
    d_pivot = int(span * 0.40)         # the pivot (Orient) is the largest node
    d_hub = int(span * 0.205)          # central hub diameter

    # Node centers at the four compass points. The horizontal radius is stretched a touch
    # on wide boxes so the ring reads round inside the (wide) content area.
    rx = orbit + int((width - height) * 0.18) if width > height else orbit
    ry = orbit
    # angles clockwise from top: Observe(-90°=top), Orient(0°=right), Decide(90°=bottom),
    # Act(180°=left)
    angles = [-math.pi / 2, 0.0, math.pi / 2, math.pi]
    centers = []
    for ang in angles:
        nx = int(cx + rx * math.cos(ang))
        ny = int(cy + ry * math.sin(ang))
        centers.append((nx, ny))

    # ── direction arrows first, so the node circles sit cleanly on top ────────────────
    # The cycle's motion is shown by one bold chevron centred in each quadrant gap (BETWEEN
    # two adjacent nodes), sitting on the orbit radius and rotated to point along the ring's
    # tangent clockwise: Observe→Orient→Decide→Act→Observe. python-pptx has no quarter-arc-
    # with-head primitive, so the chevron idiom (used elsewhere in the library) gives a
    # crisp, scalable forward cue without the oversized half-loops of the built-in curved
    # arrows. The four together read as one continuous, never-ending loop around the hub.
    chev = int(span * 0.135)                       # chevron size (square)
    gap_ang = [-math.pi / 4, math.pi / 4, 3 * math.pi / 4, 5 * math.pi / 4]  # 4 gaps, CW
    for ang in gap_ang:
        gx = int(cx + rx * math.cos(ang))
        gy = int(cy + ry * math.sin(ang))
        sp = add_rect(slide, int(gx - chev / 2), int(gy - chev / 2), chev, chev,
                      fill=Palette.GREY_400, shape=MSO_SHAPE.CHEVRON)
        # chevron points right at rotation 0; the clockwise tangent at angle θ is θ+90°.
        sp.rotation = math.degrees(ang) + 90

    # ── nodes on top: Orient = ACCENT and largest (the pivot), the rest muted ─────────
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]
    for i, (nx, ny) in enumerate(centers):
        st = stages[i] if i < len(stages) else {}
        def_en, def_ko, def_cap = _STAGES[i] if i < len(_STAGES) else ("", "", "")
        en = st.get("en", def_en)
        ko = st.get("name", def_ko)
        cap = st.get("caption", def_cap)
        is_pivot = (i == highlight)
        fill = Palette.ACCENT if is_pivot else muted[i % len(muted)]
        d = d_pivot if is_pivot else d_node
        # the larger pivot carries slightly larger type so the hierarchy is unmistakable
        ko_sz = 17 if is_pivot else 14
        en_sz = 11 if is_pivot else 9.5
        cap_sz = 9.5 if is_pivot else 9
        _node(slide, nx, ny, d, fill, en, ko, cap, i + 1,
              en_size=en_sz, ko_size=ko_sz, cap_size=cap_sz)

    # ── central hub: a quiet light disc naming the loop, the axle the four stages turn on ─
    hx = int(cx - d_hub / 2)
    hy = int(cy - d_hub / 2)
    add_rect(slide, hx, hy, d_hub, d_hub, fill=Palette.WHITE, line=Palette.ACCENT,
             line_w=Pt(1.75), shape=MSO_SHAPE.OVAL)
    hb_h = int(d_hub * 0.5)
    add_text(slide, hx, int(cy - hb_h / 2), d_hub, int(hb_h * 0.6), center_label,
             size=15, bold=True, color=Palette.ACCENT, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, hx, int(cy + hb_h * 0.08), d_hub, int(hb_h * 0.5), center_caption,
             size=8.5, color=Palette.GREY_600, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "관찰을 빠르게 판단으로 전환하고 결정·실행을 반복해야 시장 변화를 선점한다",
                     kicker="OODA 루프 · 의사결정 프레임워크",
                     source="출처: 예시 데이터 · 4단계 순환")
    # 4단계 순환: 관찰 → 판단 → 결정 → 실행 → (반복), 판단(Orient)을 가장 크게·ACCENT로 강조
    stages = [
        {"en": "Observe", "name": "관찰", "caption": "시장·경쟁 신호 수집"},
        {"en": "Orient",  "name": "판단", "caption": "맥락·경험으로 해석"},
        {"en": "Decide",  "name": "결정", "caption": "대응 방향 선택"},
        {"en": "Act",     "name": "실행", "caption": "신속 실행·피드백"},
    ]
    add_ooda(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages, highlight=1)
    add_legend(slide, MARGIN, Inches(6.7),
               ["판단 (루프의 중심축)", "관찰·결정·실행"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "OODA의 승부처는 속도다. 경쟁사보다 빠르게 루프를 돌려 상대의 의사결정 안으로 "
                "파고들어야 한다. 특히 관찰을 해석하는 '판단' 단계가 전체 루프의 질과 속도를 좌우한다.")
