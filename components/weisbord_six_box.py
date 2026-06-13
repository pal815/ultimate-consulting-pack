"""Weisbord Six-Box — the six organizational diagnostic boxes inside the environment.

Marvin Weisbord's classic OD diagnostic (custom shapes, no native chart): six boxes laid
out in their canonical cross — Purpose (top), Relationships (left) · Leadership (center) ·
Structure (right), then Rewards and Helpful Mechanisms along the bottom. Leadership is the
ACCENT hub that keeps the other five boxes in balance; the rest are muted navy/grey
(data-ink discipline). The whole set sits inside an outer "Environment" ring (a hairline
border with a label) to make the point that the organization is an open system reacting to
its environment. All autoshapes so it always renders cleanly inside its box.
"""
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


# The canonical six boxes: (Korean label, English caption, one-line note).
# Order/positions: 0 Purpose(top) 1 Relationships(left) 2 Leadership(center, hub)
# 3 Structure(right) 4 Rewards(bottom-left) 5 Helpful Mechanisms(bottom-right).
_BOXES = [
    ("목적",       "Purpose",            "사업의 방향·목표 공유"),
    ("관계",       "Relationships",      "부서·사람 간 협업 방식"),
    ("리더십",     "Leadership",         "균형을 잡는 조정 역할"),
    ("구조",       "Structure",          "업무 분담·조직 체계"),
    ("보상",       "Rewards",            "동기부여·평가·인센티브"),
    ("지원 메커니즘", "Helpful Mechanisms", "기획·예산·정보 시스템"),
]


def _fit_header_size(text, avail_emu, base=10.5, floor=8.5):
    """Largest font size (pt, down to `floor`) at which `text` fits one line within
    `avail_emu`. Mixed CJK + Latin: CJK glyphs advance ~1 em, Latin/space/punct ~0.55 em
    in Arial bold. Returns `base` when it already fits; never wraps (so the bar keeps its
    single height) and the longest caption ('Helpful Mechanisms') no longer clips."""
    def _adv_units(s):                       # advance width in em units
        u = 0.0
        for ch in s:
            u += 1.0 if ord(ch) > 0x2E80 else 0.55   # CJK block ≈ full-width
        return u
    units = _adv_units(text)
    if units <= 0:
        return base
    size = base
    while size > floor:
        if int(units * Pt(size)) <= avail_emu:
            return size
        size -= 0.5
    return floor


def _box(slide, left, top, width, height, ko, en, note, highlight=False):
    """One diagnostic box: a colored header bar (KO · EN) over a one-line note on a
    light tile. ACCENT when it's the Leadership hub, muted navy otherwise."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    head_h = int(min(int(Inches(0.40)), height * 0.40))
    head_fill = Palette.ACCENT if highlight else Palette.NAVY
    body_fill = Palette.GREY_100 if highlight else Palette.WHITE
    pad = int(Inches(0.08))

    # tile background + hairline frame (accent border when it's the hub)
    add_rect(slide, left, top, width, height, fill=body_fill,
             line=(Palette.ACCENT if highlight else Palette.GREY_200),
             line_w=Pt(1.25) if highlight else Pt(0.75))
    # header bar — KO label + EN caption, never wraps so every bar keeps one height.
    # Auto-shrink the font for the longest captions so they stay inside the bar with
    # padding on both sides (e.g. '지원 메커니즘 · Helpful Mechanisms' no longer clips).
    add_rect(slide, left, top, width, head_h, fill=head_fill)
    head_txt = f"{ko} · {en}"
    head_size = _fit_header_size(head_txt, width - 2 * pad)
    head_tb = add_text(slide, left + pad, top, width - 2 * pad, head_h,
                       head_txt, size=head_size, bold=True, color=Palette.WHITE,
                       align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    head_tb.text_frame.word_wrap = False
    # one-line note, vertically centered in the body below the header
    if note:
        add_text(slide, left + pad, top + head_h + int(Inches(0.03)),
                 width - 2 * pad, height - head_h - int(Inches(0.06)),
                 note, size=9.5,
                 color=(Palette.GREY_900 if highlight else Palette.GREY_600),
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def add_weisbord_six_box(slide, left, top, width, height, boxes=None, colors=None,
                         highlight=2):
    """Draw the Weisbord Six-Box diagnostic inside the (left, top, width, height) box.

    boxes: list of (ko_label, en_caption, note) of length 6, in canonical order —
        Purpose, Relationships, Leadership, Structure, Rewards, Helpful Mechanisms.
        Index `highlight` (default 2 = Leadership) is the ACCENT hub; the rest are
        muted navy. Missing entries fall back to sensible Korean defaults.
    The six boxes are arranged in the canonical cross (Purpose top · Relationships,
    Leadership, Structure across the middle · Rewards, Helpful Mechanisms bottom) and
    enclosed in an outer "Environment" ring to read as an open system.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    bx = list(boxes) if boxes else list(_BOXES)
    bx = (bx + _BOXES[len(bx):])[:6]
    hi = max(0, min(5, int(highlight)))

    # ── outer "Environment" ring: a hairline frame the whole org sits inside ──
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_400, line_w=Pt(1.0))
    env_h = int(Inches(0.30))
    add_text(slide, left + int(Inches(0.12)), top + int(Inches(0.04)),
             width - int(Inches(0.24)), env_h, "환경 · Environment",
             size=10, bold=True, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── inner field: inset from the ring so boxes float inside the environment ──
    inset = int(Inches(0.22))
    fx = left + inset
    fy = top + env_h + int(Inches(0.06))
    fw = width - 2 * inset
    fh = top + height - fy - inset

    # 3 columns × 3 rows grid; the boxes occupy a canonical cross within it.
    gap = int(Inches(0.16))
    col_w = (fw - 2 * gap) // 3
    row_h = (fh - 2 * gap) // 3
    col_x = [fx + i * (col_w + gap) for i in range(3)]
    row_y = [fy + j * (row_h + gap) for j in range(3)]
    # right column / bottom row absorb the integer remainder so edges line up
    last_w = fx + fw - col_x[2]
    last_h = fy + fh - row_y[2]

    def _hw(c):   # width of column c (last col reaches the right edge exactly)
        return last_w if c == 2 else col_w

    def _hh(r):   # height of row r (last row reaches the bottom edge exactly)
        return last_h if r == 2 else row_h

    # canonical positions: (box-index, col, row)
    #   row0: Purpose spans the top-center
    #   row1: Relationships | Leadership(hub) | Structure
    #   row2: Rewards | (gap) | Helpful Mechanisms
    cx = col_x[1]
    cy = row_y[1]
    cw = _hw(1)
    ch = _hh(1)

    # connectors first so boxes sit on top: every box ties to the Leadership hub
    # (open-systems view — Leadership keeps the other five in balance).
    hub_cx = cx + cw // 2
    hub_cy = cy + ch // 2
    spoke_targets = [
        (col_x[1] + _hw(1) // 2, row_y[0] + _hh(0)),               # Purpose: bottom-center
        (col_x[0] + _hw(0),      row_y[1] + _hh(1) // 2),          # Relationships: right-mid
        (col_x[2],               row_y[1] + _hh(1) // 2),          # Structure: left-mid
        (col_x[0] + _hw(0) // 2, row_y[2]),                        # Rewards: top-center
        (col_x[2] + _hw(2) // 2, row_y[2]),                        # Helpful Mech.: top-center
    ]
    for (tx, ty) in spoke_targets:
        sp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                        int(hub_cx), int(hub_cy), int(tx), int(ty))
        sp.shadow.inherit = False
        sp.line.color.rgb = Palette.GREY_400
        sp.line.width = Pt(1.25)

    # ── draw the six boxes ──
    ko, en, nt = bx[0]                                   # Purpose — top center
    _box(slide, col_x[1], row_y[0], _hw(1), _hh(0), ko, en, nt, highlight=(hi == 0))
    ko, en, nt = bx[1]                                   # Relationships — middle left
    _box(slide, col_x[0], row_y[1], _hw(0), _hh(1), ko, en, nt, highlight=(hi == 1))
    ko, en, nt = bx[3]                                   # Structure — middle right
    _box(slide, col_x[2], row_y[1], _hw(2), _hh(1), ko, en, nt, highlight=(hi == 3))
    ko, en, nt = bx[4]                                   # Rewards — bottom left
    _box(slide, col_x[0], row_y[2], _hw(0), _hh(2), ko, en, nt, highlight=(hi == 4))
    ko, en, nt = bx[5]                                   # Helpful Mechanisms — bottom right
    _box(slide, col_x[2], row_y[2], _hw(2), _hh(2), ko, en, nt, highlight=(hi == 5))
    # Leadership hub last, on top of the spokes — the ACCENT center.
    ko, en, nt = bx[2]
    _box(slide, cx, cy, cw, ch, ko, en, nt, highlight=(hi == 2))

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "리더십을 축으로 6개 영역을 정렬해야 조직 변화가 환경에 적응한다",
                     kicker="와이즈보드 6박스 모델", source="출처: 예시 데이터 · 6개 박스")
    add_weisbord_six_box(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
                         [("목적",       "Purpose",            "디지털 전환 비전 공유"),
                          ("관계",       "Relationships",      "부서 간 사일로·협업 미흡"),
                          ("리더십",     "Leadership",         "변화를 조율하는 핵심 축"),
                          ("구조",       "Structure",          "기능 중심 수직 조직"),
                          ("보상",       "Rewards",            "성과 연동 보상 체계 부재"),
                          ("지원 메커니즘", "Helpful Mechanisms", "데이터·기획 시스템 노후")],
                         highlight=2)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "6개 영역은 환경 안에서 서로 맞물린다. 리더십이 목적·구조·관계·"
                "보상·지원 시스템을 함께 정렬해야 조직이 환경 변화에 적응한다.")
