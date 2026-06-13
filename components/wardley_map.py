"""Wardley 맵 — a value chain mapped against evolution to expose where to build vs. buy.

The canonical Wardley depiction: a value chain runs UP the Y axis (visibility to the
user — the anchor user sits at the top, invisible plumbing at the bottom) against an
evolution X axis split into four stages — Genesis → Custom-Built → Product → Commodity.
Each component is a dot placed at its (visibility, evolution) position; need-dependency
links join a component to the components it relies on, so the chain reads top-down. One
component carries the message in ACCENT (teal) — typically the piece that should move
right (commoditise / outsource); the rest are muted navy/greys. The whole framework is
self-contained autoshapes (no native chart) so it always renders cleanly.

Component spec (dict):
    {"label": str, "x": float, "y": float, "highlight": bool?}
  - ``x`` is evolution in 0..1 (0 = Genesis at the left, 1 = Commodity at the right).
  - ``y`` is visibility in 0..1 (1 = visible to the user at the top, 0 = buried).
  - ``highlight`` flags the single ACCENT component (the message). Others are muted.
links: list of (i, j) index pairs into ``components`` — j is a need of i (i sits above j).
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt, Emu
from pptx.oxml.ns import qn
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)

# Evolution stages along the X axis (left → right), the canonical Wardley labels.
_STAGES = ["제네시스", "맞춤 구축", "제품", "상품·범용"]


def _stack_vertical(box, pct=130000):
    """Stack a (mostly CJK) axis label as one glyph per line with generous, even
    per-character line spacing. PowerPoint will not cleanly rotate Hangul glyphs (a
    rotated CJK line collapses into overlapping characters), so a centred vertical
    stack is the reliable way to read a Y-axis title upright."""
    tf = box.text_frame
    for p in tf.paragraphs:
        pPr = p._p.get_or_add_pPr()
        existing = pPr.find(qn('a:lnSpc'))
        if existing is not None:
            pPr.remove(existing)
        ln = pPr.makeelement(qn('a:lnSpc'), {})
        ln.append(ln.makeelement(qn('a:spcPct'), {'val': str(int(pct))}))
        pPr.insert(0, ln)
    return box


def add_wardley_map(slide, left, top, width, height, components, links=None,
                    colors=None, x_title="진화  →", y_title="가치사슬",
                    stages=None, dot=Pt(15)):
    """Draw a Wardley map inside the (left, top, width, height) box.

    components: list of dicts {"label", "x", "y", "highlight"?} (see module docstring).
        x = evolution (0 = Genesis left, 1 = Commodity right); y = visibility
        (1 = user-facing top, 0 = buried bottom). The component flagged highlight=True
        is the message and is drawn in ACCENT; the rest are muted navy/greys.
    links: list of (i, j) index pairs — j is a need of component i. Drawn as thin grey
        connectors BEHIND the dots so the dependency chain reads without clutter.
    stages: optional list[str] of length 4 overriding the evolution-stage band labels.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    links = links or []
    stages = (list(stages) + _STAGES)[:4] if stages else _STAGES
    dot = int(dot)

    # ── reserve gutters for the axis labels, leave a wide plot field ──
    pad_l = int(Inches(0.42))          # left gutter for the vertical Y-axis label
    pad_b = int(Inches(0.46))          # bottom gutter for the stage band + X title
    plot_l = left + pad_l
    plot_t = top
    plot_w = width - pad_l
    plot_h = height - pad_b
    plot_r = plot_l + plot_w
    plot_b = plot_t + plot_h

    # ── plot frame: a single clean white field with a faint border ──
    add_rect(slide, plot_l, plot_t, plot_w, plot_h,
             fill=Palette.WHITE, line=Palette.GREY_200, line_w=Pt(0.75))

    # ── evolution stage bands: three faint vertical dividers + captions below ──
    # Quarters of the field name the four canonical evolution stages; the dividers
    # stay GREY_200 (structure, never teal) so the single accent dot stays the loud one.
    for k in (1, 2, 3):
        dx = plot_l + plot_w * k // 4
        add_rect(slide, dx - int(Pt(0.6)), plot_t, int(Pt(1.2)), plot_h,
                 fill=Palette.GREY_200)
    band_w = plot_w // 4
    for k, name in enumerate(stages):
        add_text(slide, plot_l + band_w * k, plot_b + int(Inches(0.04)),
                 band_w, int(Inches(0.26)), name, size=9.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── X-axis arrow (evolution →) riding the bottom edge of the field ──
    ax_th = int(Pt(1.4))
    xa = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, plot_l, plot_b - ax_th // 2,
                                plot_w, ax_th * 2)
    xa.shadow.inherit = False
    xa.fill.solid(); xa.fill.fore_color.rgb = Palette.GREY_600
    xa.line.fill.background()
    # ── Y-axis arrow (visibility ↑) up the left edge of the field ──
    ya = slide.shapes.add_shape(MSO_SHAPE.UP_ARROW, plot_l - ax_th, plot_t,
                                ax_th * 2, plot_h)
    ya.shadow.inherit = False
    ya.fill.solid(); ya.fill.fore_color.rgb = Palette.GREY_600
    ya.line.fill.background()

    # ── axis titles ──
    # X title: centred just below the stage band labels.
    add_text(slide, plot_l, plot_b + int(Inches(0.04)) + int(Inches(0.24)),
             plot_w, int(Inches(0.22)), x_title, size=11.5, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # Y title: a vertical stack of glyphs parked in the left gutter, centred on the
    # plot's vertical midline. Directional cues are dropped; each glyph sits on its
    # own line with generous spacing so the Hangul never overlaps.
    y_glyphs = [c for c in y_title if not c.isspace() and c not in "→←↑↓➔"]
    y_text = "\n".join(y_glyphs) if y_glyphs else y_title
    ybox_w = int(Inches(0.36))
    ybox_h = min(plot_h, int(Pt(20)) * max(1, len(y_glyphs)) + int(Inches(0.2)))
    y_cx = left + pad_l // 2
    y_cy = plot_t + plot_h // 2
    yb = add_text(slide, y_cx - ybox_w // 2, y_cy - ybox_h // 2,
                  ybox_w, ybox_h, y_text, size=11.5, bold=True,
                  color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                  anchor=MSO_ANCHOR.MIDDLE)
    _stack_vertical(yb, pct=130000)
    # 사용자/보이지 않음 anchors at the top/bottom of the visibility axis (gutter, faint).
    add_text(slide, plot_l + int(Inches(0.06)), plot_t + int(Inches(0.02)),
             int(Inches(2.2)), int(Inches(0.24)), "사용자에게 보임",
             size=9, color=Palette.GREY_400, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── pixel positions for every component (clamped to 0..1 inside the field) ──
    pts = []
    for c in components:
        fx = max(0.0, min(1.0, float(c["x"])))
        fy = max(0.0, min(1.0, float(c["y"])))
        cx = plot_l + int(plot_w * fx)
        cy = plot_b - int(plot_h * fy)        # y inverted: 1 = top (visible)
        pts.append((cx, cy))

    # ── need-dependency links FIRST, so the solid dots sit cleanly on the ends ──
    lw = max(1, int(Pt(1.25)))
    for (i, j) in links:
        if not (0 <= i < len(pts) and 0 <= j < len(pts)):
            continue
        (x1, y1), (x2, y2) = pts[i], pts[j]
        ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                        int(x1), int(y1), int(x2), int(y2))
        ln.shadow.inherit = False
        ln.line.color.rgb = Palette.GREY_400
        ln.line.width = Pt(1.25)

    # ── components as dots: one ACCENT message dot, the rest muted navy/greys ──
    muted = [Palette.NAVY, Palette.GREY_600, Palette.GREY_400, Palette.NAVY,
             Palette.GREY_600]
    gap = int(Inches(0.05))
    mi = 0
    for c, (cx, cy) in zip(components, pts):
        is_hi = bool(c.get("highlight"))
        col = Palette.ACCENT if is_hi else muted[mi % len(muted)]
        if not is_hi:
            mi += 1
        d = int(dot * 1.3) if is_hi else dot
        r = d // 2
        # keep the dot fully inside the plot frame
        ccx = max(plot_l + r, min(plot_r - r, cx))
        ccy = max(plot_t + r, min(plot_b - r, cy))

        add_rect(slide, ccx - r, ccy - r, d, d,
                 fill=col, line=Palette.WHITE, line_w=Pt(2),
                 shape=MSO_SHAPE.OVAL)
        # label sits above the dot by default; drop it below when the dot hugs the top.
        lab_w = int(Inches(1.7))
        lx = max(plot_l, min(plot_r - lab_w, ccx - lab_w // 2))
        above_y = ccy - r - int(Inches(0.26))
        if above_y < plot_t + gap:
            ly = ccy + r + int(Inches(0.02))
            anch = MSO_ANCHOR.TOP
        else:
            ly = above_y
            anch = MSO_ANCHOR.BOTTOM
        add_text(slide, lx, ly, lab_w, int(Inches(0.24)), c["label"],
                 size=10, bold=is_hi,
                 color=(Palette.ACCENT if is_hi else Palette.GREY_900),
                 align=PP_ALIGN.CENTER, anchor=anch)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "결제 인프라는 이미 범용 영역에 진입했으므로 직접 구축을 멈추고 외부 서비스로 전환한다",
                     kicker="Wardley 맵", source="출처: 예시 데이터 (컴포넌트 6개)")
    # 가치사슬: 고객(상단, 보임) → 주문 앱 → 추천 엔진 → 결제 → 데이터 저장 → 컴퓨팅(하단).
    # 결제는 이미 우측(상품·범용)으로 진화 → ACCENT로 강조(전환 대상).
    components = [
        {"label": "고객",        "x": 0.30, "y": 0.96},
        {"label": "주문 앱",      "x": 0.46, "y": 0.78},
        {"label": "추천 엔진",    "x": 0.22, "y": 0.58},
        {"label": "결제",        "x": 0.86, "y": 0.40, "highlight": True},
        {"label": "데이터 저장소", "x": 0.66, "y": 0.22},
        {"label": "컴퓨팅",      "x": 0.92, "y": 0.06},
    ]
    # need-dependencies: 고객→앱, 앱→추천·결제, 추천→데이터·컴퓨팅, 결제→데이터, 데이터→컴퓨팅
    links = [(0, 1), (1, 2), (1, 3), (2, 4), (2, 5), (3, 4), (4, 5)]
    add_wardley_map(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                    components, links=links)
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.6), Inches(3.3),
                "결제는 시장이 성숙해 상품·범용 단계에 도달했다. 자체 구축을 중단하고 "
                "검증된 외부 결제 서비스로 전환해, 자원을 차별화 영역인 추천 엔진에 집중하라.")
