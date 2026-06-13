"""PDCA 사이클 (Deming cycle) — continuous improvement as a closed four-stage loop.

A self-contained ring framework (no native chart): four stage nodes sit at the compass
points — Plan (top) → Do (right) → Check (bottom) → Act (left) — and a curved arrow in
each quadrant carries the eye clockwise from one node to the next, closing the loop back
into Plan. The whole point of PDCA is that it never stops: improvement is iterative, so
the arrows form an unbroken cycle around a central hub. Following data-ink discipline the
node that opens the loop, Plan, carries the message in ACCENT (teal) — it is where each
new turn of the wheel begins — while Do/Check/Act mute to navy/greys. python-pptx has no
quarter-arc-with-head primitive, so each node is a plain circle and each link a chevron
arrowhead seated in the gap and rotated along the ring's clockwise tangent.
"""
import math
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)

# The canonical four stages, clockwise from the top: (English, default Korean, one-line
# caption). Index 0 (Plan) is the highlight — where each turn of the cycle begins.
_STAGES = [
    ("Plan",  "계획", "목표·방법 수립"),     # 0 — top   (ACCENT highlight)
    ("Do",    "실행", "소규모 실행·시험"),    # 1 — right
    ("Check", "점검", "결과 측정·비교"),      # 2 — bottom
    ("Act",   "개선", "표준화·재적용"),       # 3 — left
]

def _node(slide, cx, cy, d, fill, en, ko, cap, num, en_size, ko_size):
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
    # one-line caption, muted
    add_text(slide, x, int(by + row * 3.0), d, int(row), cap, size=int(en_size * 0.9),
             color=Palette.GREY_200, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def add_pdca(slide, left, top, width, height, stages=None, highlight=0,
             center_label="PDCA", center_caption="지속적 개선"):
    """Draw the PDCA cycle inside the (left, top, width, height) box.

    stages: list of 4 dicts, clockwise Plan→Do→Check→Act, each
        {"en": str,       # English label (default Plan/Do/Check/Act)
         "name": str,     # Korean stage name (default 계획/실행/점검/개선)
         "caption": str}  # one-line description shown under the labels
        Defaults to the canonical four Deming stages.
    highlight: index of the one node filled in ACCENT (the message). Defaults to 0 / Plan —
        where each turn of the wheel begins; the rest mute to navy/greys.
    center_label / center_caption: text for the small hub at the ring's center.

    Four nodes sit at the compass points (Plan top, Do right, Check bottom, Act left); a
    curved arrow in each quadrant carries the eye clockwise to the next stage, closing the
    loop so the cycle reads as never-ending. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    stages = stages or [dict(en=e, name=k, caption=c) for e, k, c in _STAGES]

    cx = left + width // 2
    cy = top + height // 2

    # Sizing scales to the smaller box dimension so the wheel always fits and stays round.
    span = min(width, height)
    orbit = int(span * 0.355)          # center → each node center
    d_node = int(span * 0.34)          # stage-node diameter
    d_hub = int(span * 0.235)          # central hub diameter

    # Node centers at the four compass points. The horizontal radius is stretched a touch
    # on wide boxes so the ring reads round inside the (wide) content area.
    rx = orbit + int((width - height) * 0.18) if width > height else orbit
    ry = orbit
    # angles clockwise from top: Plan(-90°=top), Do(0°=right), Check(90°=bottom), Act(180°=left)
    angles = [-math.pi / 2, 0.0, math.pi / 2, math.pi]
    centers = []
    for ang in angles:
        nx = int(cx + rx * math.cos(ang))
        ny = int(cy + ry * math.sin(ang))
        centers.append((nx, ny))

    # ── direction arrows first, so the node circles sit cleanly on top ────────────────
    # The cycle's motion is shown by one bold chevron centred in each quadrant gap (BETWEEN
    # two adjacent nodes), sitting on the orbit radius and rotated to point along the ring's
    # tangent clockwise: Plan→Do→Check→Act→Plan. python-pptx has no quarter-arc-with-head
    # primitive, so the chevron idiom (used elsewhere in the library) gives a crisp, scalable
    # forward cue without the oversized half-loops of the built-in curved arrows. The four
    # together read as one continuous, never-ending loop around the hub.
    chev = int(span * 0.135)                       # chevron size (square)
    gap_ang = [-math.pi / 4, math.pi / 4, 3 * math.pi / 4, 5 * math.pi / 4]  # 4 gaps, CW
    for ang in gap_ang:
        gx = int(cx + rx * math.cos(ang))
        gy = int(cy + ry * math.sin(ang))
        sp = add_rect(slide, int(gx - chev / 2), int(gy - chev / 2), chev, chev,
                      fill=Palette.GREY_400, shape=MSO_SHAPE.CHEVRON)
        # chevron points right at rotation 0; the clockwise tangent at angle θ is θ+90°.
        sp.rotation = math.degrees(ang) + 90

    # ── nodes on top: Plan = ACCENT (the message), the rest muted navy/greys ──────────
    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600]
    for i, (nx, ny) in enumerate(centers):
        st = stages[i] if i < len(stages) else {}
        def_en, def_ko, def_cap = _STAGES[i] if i < len(_STAGES) else ("", "", "")
        en = st.get("en", def_en)
        ko = st.get("name", def_ko)
        cap = st.get("caption", def_cap)
        fill = Palette.ACCENT if i == highlight else muted[i % len(muted)]
        _node(slide, nx, ny, d_node, fill, en, ko, cap, i + 1, en_size=10, ko_size=15)

    # ── central hub: a quiet light disc naming the cycle, the axle the four stages turn on ─
    hx = int(cx - d_hub / 2)
    hy = int(cy - d_hub / 2)
    add_rect(slide, hx, hy, d_hub, d_hub, fill=Palette.WHITE, line=Palette.ACCENT,
             line_w=Pt(1.75), shape=MSO_SHAPE.OVAL)
    hb_h = int(d_hub * 0.5)
    add_text(slide, hx, int(cy - hb_h / 2), d_hub, int(hb_h * 0.6), center_label,
             size=16, bold=True, color=Palette.ACCENT, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.BOTTOM)
    add_text(slide, hx, int(cy + hb_h * 0.08), d_hub, int(hb_h * 0.5), center_caption,
             size=9.5, color=Palette.GREY_600, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "계획에서 시작해 실행·점검·개선을 반복해야 운영 성과가 누적된다",
                     kicker="PDCA 사이클", source="출처: 예시 데이터 · 4단계 순환")
    # 4단계 순환: 계획 → 실행 → 점검 → 개선 → (반복), 계획(Plan)을 ACCENT로 강조
    stages = [
        {"en": "Plan",  "name": "계획", "caption": "목표·KPI 설정"},
        {"en": "Do",    "name": "실행", "caption": "파일럿 실행"},
        {"en": "Check", "name": "점검", "caption": "결과 측정·분석"},
        {"en": "Act",   "name": "개선", "caption": "표준화·확산"},
    ]
    add_pdca(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3), stages)
    add_legend(slide, MARGIN, Inches(6.7),
               ["계획 (사이클의 출발점)", "실행·점검·개선"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "PDCA는 일회성 과제가 아니라 끊임없이 도는 바퀴다. 점검에서 끝내지 말고 "
                "개선 결과를 표준으로 반영해 다음 계획에 넘기면, 한 바퀴마다 성과가 쌓인다.")
