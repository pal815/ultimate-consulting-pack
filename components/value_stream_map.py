"""Value stream map (VSM) — process boxes with data boxes, over a lead-time staircase.

The canonical lean-operations artefact, read left→right: a row of PROCESS boxes (each a
production step) sits across the top, every box carrying a DATA BOX beneath it (cycle time,
changeover, uptime). Between consecutive processes a striped PUSH arrow marks material flow
with WIP inventory parked on it. Along the bottom runs the LEAD-TIME STAIRCASE — the classic
sawtooth ladder: a low rung over each process is its value-add (process) time, and a raised
rung in each gap is the wait/inventory time, so the eye reads how little of total lead time is
value-add. The bottleneck process (longest cycle time) carries the message in ACCENT; the rest
of the boxes are muted navy/greys (data-ink discipline). python-pptx has no line-segment
primitive, so the staircase risers/treads are thin rectangles.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, FONT, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)

# Default metric rows shown inside each data box (label + dict key holding the value).
_METRICS = [("C/T", "ct"), ("C/O", "co"), ("가동률", "uptime")]


def _data_box(slide, x, y, w, h, metrics, accent=False):
    """The small under-process data box: stacked 'label  value' rows in one frame.

    Light card with a thin grey outline so the metrics read as a contained block; the
    bottleneck process gets a faint teal tint so its data box echoes its highlight.
    """
    fill = Palette.GREY_100 if not accent else Palette.WHITE
    add_rect(slide, x, y, w, h, fill=fill, line=Palette.GREY_400, line_w=Pt(0.75))
    box = slide.shapes.add_textbox(int(x) + int(Pt(4)), int(y) + int(Pt(3)),
                                   int(w) - int(Pt(8)), int(h) - int(Pt(6)))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    for i, (lab, val) in enumerate(metrics):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0); p.space_after = Pt(1.5)
        r = p.add_run(); r.text = f"{lab}  "
        r.font.size = Pt(9); r.font.name = FONT; r.font.color.rgb = Palette.GREY_600
        rv = p.add_run(); rv.text = str(val)
        rv.font.size = Pt(9); rv.font.bold = True; rv.font.name = FONT
        rv.font.color.rgb = Palette.ACCENT if accent else Palette.GREY_900
    return box


def add_vsm(slide, left, top, width, height, processes,
            metrics=None, highlight=None, colors=None,
            va_label="가치창출", wait_label="대기·재고", time_unit=""):
    """Draw a value stream map inside the (left, top, width, height) box.

    processes: list of dicts, one per process step (left→right)
        {"name": str,                 # process title (top box)
         "ct": str|num,               # cycle time   → data-box row "C/T"
         "co": str|num,               # changeover   → data-box row "C/O"
         "uptime": str|num,           # uptime %     → data-box row "가동률"
         "va": float,                 # value-add (process) time → low staircase rung
         "wait": float,               # queue/inventory time BEFORE the next step → raised
         "wip": str?}                 # WIP note shown on the push arrow into the next step
      `va`/`wait` share one unit (e.g. days); Σva and Σwait(over the n-1 gaps) drive
      the lead-time summary. The last process's `wait` is ignored (no downstream queue).
    metrics: optional list of (row_label, dict_key) overriding the default three data rows.
    highlight: index of the bottleneck process drawn in ACCENT (defaults to max `ct` if
        numeric, else max `va`); the rest of the boxes are muted navy/grey.
    time_unit: appended to the staircase totals (e.g. "일") — blank by default.

    The staircase makes the value-add ratio (Σva / (Σva+Σwait)) the dominant read.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    metrics = metrics or _METRICS
    n = max(1, len(processes))

    # ── pick the bottleneck (the ACCENT message) ──────────────────────────────
    if highlight is None:
        def _num(v):
            try:
                return float(str(v).replace(",", "").split()[0])
            except (ValueError, IndexError):
                return None
        cts = [_num(p.get("ct")) for p in processes]
        if all(c is not None for c in cts):
            highlight = max(range(n), key=lambda i: cts[i])
        else:
            highlight = max(range(n), key=lambda i: float(processes[i].get("va", 0)))

    # ── vertical layout: process band → data band → gap → staircase ───────────
    box_h = int(Inches(0.62))             # process title box height
    data_h = int(Inches(0.92))            # data box height
    stair_h = int(Inches(1.45))           # lead-time staircase band
    # the push-arrow row lives just below the process boxes (over the data boxes' top)
    arrow_band = int(Inches(0.30))        # vertical room reserved between process & data
    data_top = top + box_h + arrow_band
    stair_top = top + height - stair_h

    # ── horizontal grid: equal columns, a gap between boxes for push arrows ────
    gap = int(Inches(0.42))               # inter-process gap (push arrow lives here)
    col_w = (width - gap * (n - 1)) / n

    def col_x(j):
        return int(left + (col_w + gap) * j)

    cw = int(col_w)

    # ── process boxes + data boxes ────────────────────────────────────────────
    for j, p in enumerate(processes):
        x = col_x(j)
        accent = (j == highlight)
        base = Palette.ACCENT if accent else Palette.NAVY
        # process title box
        add_rect(slide, x, top, cw, box_h, fill=base, line=Palette.WHITE, line_w=Pt(1))
        add_text(slide, x + int(Pt(4)), top, cw - int(Pt(8)), box_h,
                 p.get("name", ""), size=11.5, bold=True, color=Palette.WHITE,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        # data box beneath
        rows = [(lab, p.get(key, "")) for lab, key in metrics]
        _data_box(slide, x, data_top, cw, data_h, rows, accent=accent)

    # ── push arrows + WIP triangles between processes (material flow) ──────────
    # A striped PUSH arrow (chevron) in each gap, with a WIP inventory triangle
    # parked on it — the standard "push, not pull" notation.
    arrow_y = top + int((box_h - Inches(0.22)) / 2)
    arrow_h = int(Inches(0.22))
    for j in range(n - 1):
        gx = col_x(j) + cw
        add_rect(slide, gx + int(Pt(1)), arrow_y, gap - int(Pt(2)), arrow_h,
                 fill=Palette.GREY_400, shape=MSO_SHAPE.CHEVRON)
        wip = processes[j].get("wip")
        # WIP inventory triangle sits in the gap, just below the arrow
        tri = int(Inches(0.20))
        tcx = gx + gap / 2.0
        ty = arrow_y + arrow_h + int(Pt(3))
        add_rect(slide, int(tcx - tri / 2), ty, tri, tri, fill=Palette.GREY_200,
                 line=Palette.GREY_600, line_w=Pt(0.75), shape=MSO_SHAPE.ISOSCELES_TRIANGLE)
        if wip:
            add_text(slide, int(tcx - Inches(0.45)), ty + tri + int(Pt(1)),
                     int(Inches(0.9)), int(Inches(0.22)), wip, size=8,
                     color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    # ── lead-time staircase (the sawtooth ladder) ─────────────────────────────
    # Each process contributes a LOW rung (value-add time) sitting on the staircase
    # floor; each gap contributes a RAISED rung (wait/inventory time). The risers join
    # them into the classic VA-vs-wait staircase. Rung lengths are proportional to time.
    vas = [max(0.0, float(p.get("va", 0))) for p in processes]
    waits = [max(0.0, float(p.get("wait", 0))) for p in processes]
    va_total = sum(vas)
    # wait is the inventory parked BEFORE the next step, so only the n-1 inter-process
    # gaps are queue time; the last process has no downstream gap. Summing waits[:-1]
    # keeps the staircase rungs and the lead-time total reconciled by construction.
    wait_total = sum(waits[:-1])
    lead_total = va_total + wait_total or 1.0

    floor_y = stair_top + stair_h - int(Inches(0.34))   # staircase baseline (low rungs)
    high_y = stair_top + int(Inches(0.30))              # raised wait-rung level
    riser_w = int(Pt(1.6))
    tread_t = int(Pt(2.4))                              # rung (tread) thickness

    # caption sits at the top-left of the staircase band so it never collides with rungs
    add_text(slide, left, stair_top - int(Inches(0.02)),
             int(Inches(2.2)), int(Inches(0.24)), "리드타임 사다리", size=9.5,
             bold=True, color=Palette.GREY_900, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP)

    def _tread(x0, x1, y, color):
        add_rect(slide, int(x0), int(y - tread_t / 2), max(1, int(x1 - x0)), tread_t,
                 fill=color)

    def _riser(x, y0, y1, color):
        lo, hi = (y0, y1) if y0 < y1 else (y1, y0)
        add_rect(slide, int(x - riser_w / 2), int(lo), riser_w, max(1, int(hi - lo)),
                 fill=color)

    # Low VA tread under each process column; a raised wait "hump" (up-riser → raised
    # tread → down-riser) in each inter-process gap. Every rung returns to the floor at
    # a process, so the profile is the canonical VA-vs-wait sawtooth.
    for j in range(n):
        x0 = col_x(j)
        x1 = x0 + cw
        # value-add tread (teal on the bottleneck, navy elsewhere) sitting on the floor
        _tread(x0, x1, floor_y, Palette.ACCENT if j == highlight else Palette.NAVY)
        # va time label below the rung
        add_text(slide, x0, floor_y + int(Pt(2)), cw, int(Inches(0.22)),
                 f"{vas[j]:g}", size=9, bold=(j == highlight),
                 color=Palette.ACCENT if j == highlight else Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)
        # raised wait hump in the gap after this process
        if j < n - 1:
            g0 = x1
            g1 = col_x(j + 1)
            _riser(g0, floor_y, high_y, Palette.GREY_400)
            _tread(g0, g1, high_y, Palette.GREY_400)
            add_text(slide, g0, high_y - int(Inches(0.22)), int(g1 - g0),
                     int(Inches(0.20)), f"{waits[j]:g}", size=8.5,
                     color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.BOTTOM)
            _riser(g1, high_y, floor_y, Palette.GREY_400)

    # ── lead-time summary chips on the right of the staircase band ─────────────
    # value-add ratio is the so-what: a small VA / lead-time readout.
    unit = time_unit or ""
    va_ratio = va_total / lead_total
    sum_x = left + width - int(Inches(2.0))
    add_text(slide, sum_x, stair_top + int(Inches(0.02)), int(Inches(2.0)),
             int(Inches(0.24)), f"가치창출 {va_total:g}{unit}", size=9.5, bold=True,
             color=Palette.ACCENT, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, sum_x, stair_top + int(Inches(0.26)), int(Inches(2.0)),
             int(Inches(0.24)), f"리드타임 {lead_total:g}{unit}", size=9.5, bold=True,
             color=Palette.GREY_900, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, sum_x, stair_top + int(Inches(0.50)), int(Inches(2.0)),
             int(Inches(0.24)), f"가치창출 비율 {va_ratio:.0%}", size=9.5, bold=True,
             color=Palette.NAVY, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "전체 리드타임 18일 중 가치창출은 2일뿐, 공정 간 대기를 줄여야 한다",
                     kicker="가치흐름맵(VSM)", source="출처: 예시 데이터 · 단위 일(日)")
    # 5 공정 + 시간 사다리
    processes = [
        {"name": "원자재 입고", "ct": "0.5일", "co": "10분", "uptime": "98%",
         "va": 0.5, "wait": 5, "wip": "5일분"},
        {"name": "절단·가공", "ct": "0.3일", "co": "45분", "uptime": "85%",
         "va": 0.3, "wait": 3, "wip": "3일분"},
        {"name": "용접·조립", "ct": "0.8일", "co": "60분", "uptime": "78%",
         "va": 0.8, "wait": 6, "wip": "6일분"},
        {"name": "도장·검사", "ct": "0.2일", "co": "20분", "uptime": "92%",
         "va": 0.2, "wait": 2, "wip": "2일분"},
        {"name": "출하 포장", "ct": "0.2일", "co": "5분", "uptime": "99%",
         "va": 0.2, "wait": 0},
    ]
    add_vsm(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
            processes, time_unit="일")
    add_legend(slide, MARGIN, Inches(6.5),
               ["병목 공정", "공정(가치창출)", "대기·재고", "물자 흐름(Push)"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_400, Palette.GREY_400])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.4),
                "용접·조립이 가동률 78%로 가장 낮은 병목이다. 이 공정 앞뒤의 재고 6일분을 "
                "줄이면 리드타임을 가장 크게 단축할 수 있다.")
