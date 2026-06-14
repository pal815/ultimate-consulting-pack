"""Gantt / timeline — workstreams as rows, activity bars placed on a month grid.

One horizontal row per workstream; each task is a bar spanning start..end on a shared
month/quarter time grid. Quarter boundaries are emphasised (darker rule + Q label), months
are faint gridlines. One workstream carries the message in ACCENT; the rest are muted
navy/greys (data-ink discipline). An optional "today" marker and milestone diamonds keep it
a planning artefact, not chartjunk.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, SERIES, add_text, add_rect, add_action_title,
                    add_callout, add_legend, MARGIN)

_MONTHS_KO = ["1월", "2월", "3월", "4월", "5월", "6월",
              "7월", "8월", "9월", "10월", "11월", "12월"]


def _label_color(fill):
    """Pick a readable in-bar label colour for a given bar fill.

    Uses relative luminance: light bars (e.g. the grey 후속/지원 workstreams) get a
    dark navy label, dark bars (navy / teal) keep white. Threshold ~150/255 cleanly
    separates the palette greys (GREY_400≈173 light, GREY_600≈111 dark)."""
    lum = 0.2126 * fill[0] + 0.7152 * fill[1] + 0.0722 * fill[2]
    return Palette.NAVY if lum > 150 else Palette.WHITE


def add_gantt(slide, left, top, width, height, rows, months=12, label_w=Inches(2.35),
              month_labels=None, today=None, highlight=0, colors=None):
    """Draw a Gantt/timeline inside the (left, top, width, height) box.

    rows: list of dicts, one per workstream
        {"label": str,
         "bars": [{"start": float, "end": float, "text": str?}, ...],
         "milestones": [float, ...]?}            # optional milestone marks (month index)
      start/end are month indices on a 0..`months` axis (0 = start of month 1,
      `months` = end of the last month).
    months: number of months on the axis (grid is drawn for each).
    month_labels: optional list[str] for the column heads (defaults to 1월..N월, wrapping).
    today: optional float month index -> a NAVY "오늘" marker spanning the plot.
    highlight: row index drawn in ACCENT (the message); other rows muted.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    label_w = int(label_w)
    colors = colors or SERIES
    months = max(1, int(months))

    plot_x = left + label_w
    plot_w = width - label_w
    head_h = int(Inches(0.5))            # band for month / quarter labels
    plot_y = top + head_h
    plot_h = height - head_h
    col_w = plot_w / months

    def mx(m):
        """month index -> x in EMU (clamped to the plot)."""
        m = max(0.0, min(float(m), months))
        return int(plot_x + col_w * m)

    # ── time grid: faint month gridlines, emphasised quarter boundaries ──────
    add_rect(slide, plot_x, plot_y, plot_w, plot_h, fill=Palette.GREY_100)
    for m in range(months + 1):
        x = mx(m)
        is_q = (m % 3 == 0)
        gx = x - (int(Pt(0.5)) if is_q else 0)
        add_rect(slide, gx, plot_y, max(1, int(Pt(1.0) if is_q else Pt(0.5))),
                 plot_h, fill=Palette.GREY_400 if is_q else Palette.GREY_200)

    # month labels (top band)
    labels = month_labels or [_MONTHS_KO[i % 12] for i in range(months)]
    for m in range(months):
        add_text(slide, mx(m), top + int(Inches(0.22)), int(col_w), int(Inches(0.26)),
                 labels[m] if m < len(labels) else "", size=9,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER)
    # quarter labels (top of band) — only when the axis spans full quarters
    if months % 3 == 0:
        for q in range(months // 3):
            qx = mx(q * 3)
            add_text(slide, qx, top, int(col_w * 3), int(Inches(0.22)),
                     f"Q{q + 1}", size=9.5, bold=True, color=Palette.GREY_900,
                     align=PP_ALIGN.CENTER)

    # ── rows: label gutter + activity bars ──────────────────────────────────
    # Exactly three bar referents, one per legend key (data-ink discipline):
    #   ACCENT (teal)  → the one highlight row            ("핵심 경로")
    #   NAVY           → the first muted row               ("지원 과제")
    #   GREY_400       → every remaining (follow-on) row   ("후속/지원")
    # ACCENT2 (orange) is reserved for milestone marks     ("마일스톤").
    # Keeping muted rows to two tones means every legend swatch maps to bars that
    # are actually drawn, and none are left unkeyed.
    n = len(rows)
    row_h = plot_h / n if n else plot_h
    barh = int(row_h * 0.46)
    for i, r in enumerate(rows):
        ry = plot_y + int(row_h * i)
        accent = (i == highlight)
        # first muted row (lowest non-highlight index) is NAVY; the rest are grey
        first_muted = 1 if highlight == 0 else 0
        if accent:
            base = Palette.ACCENT
        elif i == first_muted:
            base = Palette.NAVY
        else:
            base = Palette.GREY_400

        # zebra band on alternate rows for readability (very light)
        if i % 2 == 1:
            add_rect(slide, plot_x, ry, plot_w, int(row_h), fill=Palette.WHITE)

        # row label (left gutter)
        add_text(slide, left, ry, label_w - int(Inches(0.14)), int(row_h),
                 r["label"], size=11, bold=accent,
                 color=Palette.GREY_900 if accent else Palette.GREY_600,
                 anchor=MSO_ANCHOR.MIDDLE)

        bar_y = int(ry + (row_h - barh) / 2)
        for b in r.get("bars", []):
            bx = mx(b["start"])
            bw = max(int(Pt(2)), mx(b["end"]) - bx)
            add_rect(slide, bx, bar_y, bw, barh, fill=base)
            # in-bar label if it fits, else float to the right of the bar.
            # On light bars (grey 후속/지원) white is illegible, so the label colour
            # tracks the bar luminance — dark navy on light fills, white on dark.
            txt = b.get("text")
            if txt:
                if bw > int(Inches(0.9)):
                    add_text(slide, bx + int(Inches(0.06)), bar_y,
                             bw - int(Inches(0.12)), barh, txt, size=9, bold=True,
                             color=_label_color(base), align=PP_ALIGN.LEFT,
                             anchor=MSO_ANCHOR.MIDDLE)
                else:
                    add_text(slide, bx + bw + int(Inches(0.05)), bar_y,
                             int(Inches(1.4)), barh, txt, size=9,
                             color=Palette.GREY_600, align=PP_ALIGN.LEFT,
                             anchor=MSO_ANCHOR.MIDDLE)

        # milestone diamonds on this row — always ACCENT2 (orange) so the
        # "마일스톤" legend key has a single, truthful referent on every row.
        # A NAVY edge lifts the diamond off the white plot band (the bare fill
        # read as a pale wash at projection size — QA contrast fix).
        for ms in r.get("milestones", []):
            d = int(barh * 0.6)
            cx = mx(ms)
            add_rect(slide, int(cx - d / 2), int(ry + (row_h - d) / 2), d, d,
                     fill=Palette.ACCENT2, line=Palette.NAVY, line_w=Pt(1.25),
                     shape=MSO_SHAPE.DIAMOND)

    # ── today marker over the plot ───────────────────────────────────────────
    # The line spans the plot; its "오늘" caption is lifted into the clear band
    # ABOVE the month/quarter axis labels (a vertical offset, not overlapping the
    # "5월" head as it used to). A filled ACCENT2 pill with white text gives it
    # legend-strength contrast on the white slide instead of pale orange text.
    if today is not None:
        tx = mx(today)
        add_rect(slide, int(tx - Pt(1.0)), plot_y, int(Pt(2.0)), plot_h,
                 fill=Palette.ACCENT2)
        cap_h = int(Inches(0.2))
        cap_w = int(Inches(0.52))
        # sit the pill above the whole head band (top) so it clears both the
        # quarter row and the month row; clamp x so it stays inside the plot.
        cap_x = min(max(int(tx - cap_w / 2), plot_x), plot_x + plot_w - cap_w)
        cap_y = int(top - cap_h - Pt(2))
        add_rect(slide, cap_x, cap_y, cap_w, cap_h, fill=Palette.ACCENT2,
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(slide, cap_x, cap_y, cap_w, cap_h, "오늘", size=9, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # baseline under the plot
    add_rect(slide, plot_x, plot_y + plot_h, plot_w, Pt(1), fill=Palette.GREY_400)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "디지털 전환 로드맵은 데이터 기반 구축을 선결과제로 12개월 내 완수한다",
                     kicker="실행 로드맵", source="출처: 예시 데이터")
    rows = [
        {"label": "데이터 기반 구축",
         "bars": [{"start": 0, "end": 4, "text": "ETL·DW 구축"}],
         "milestones": [4]},
        {"label": "고객 분석 플랫폼",
         "bars": [{"start": 3, "end": 8, "text": "세그먼트 모델"}]},
        {"label": "프로세스 자동화",
         "bars": [{"start": 5, "end": 9, "text": "RPA 도입"}]},
        {"label": "조직·역량 강화",
         "bars": [{"start": 2, "end": 6, "text": "교육"},
                  {"start": 8, "end": 12, "text": "내재화"}]},
        {"label": "전사 확산·정착",
         "bars": [{"start": 9, "end": 12, "text": "롤아웃"}],
         "milestones": [12]},
    ]
    add_gantt(slide, MARGIN, Inches(2.05), Inches(8.05), Inches(3.95),
              rows, months=12, today=4.5, highlight=0)
    add_legend(slide, MARGIN + Inches(2.35), Inches(6.15),
               ["핵심 경로", "지원 과제", "후속/지원", "마일스톤"],
               [Palette.ACCENT, Palette.NAVY, Palette.GREY_400, Palette.ACCENT2])
    add_callout(slide, Inches(9.0), Inches(2.05), Inches(3.7), Inches(3.0),
                "데이터 기반(핵심 경로)이 4개월 차에 마무리돼야 후속 4개 과제가 지연 없이 출발한다.")
