"""Scenario planning 2x2 — four named futures spanned by two critical uncertainties.

The classic strategy-under-uncertainty view: pick the two uncertainties that matter
most and are least predictable, draw each as a continuum (one axis each), and the four
quadrants become four distinct, internally-consistent futures. Each quadrant carries a
named scenario plus a one-line narrative of what that world looks like. One scenario —
the focal / planning-case future — is drawn in solid teal ACCENT; the other three stay a
neutral faint grey, so the eye lands on the world the strategy is being stress-tested
against. The whole framework is self-contained autoshapes (no native chart) so it always
renders cleanly at presentation size.
"""
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_scenario_matrix(slide, left, top, width, height, scenarios, highlight=None,
                        x_title="불확실성 A", y_title="불확실성 B",
                        x_labels=("낮음", "높음"),
                        y_labels=("높음", "낮음")):
    """Draw a scenario-planning 2x2 inside the (left, top, width, height) box.

    scenarios: list of 4 dicts ordered [TL, TR, BL, BR] (top-left, top-right,
        bottom-left, bottom-right), each {"name": str, "text": str} — the scenario
        name and a one-line narrative of that future.
    highlight: the scenario `name` (or its 0-based quadrant index) drawn in solid
        ACCENT — the focal planning case. Default = the top-right quadrant.
    x_title / y_title: the two critical uncertainties (each axis is a continuum).
    x_labels: the X-axis poles, left→right (low → high).
    y_labels: the Y-axis poles, top→bottom (high → low).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    quads = (list(scenarios) + [{}, {}, {}, {}])[:4]      # TL, TR, BL, BR

    # ── normalise highlight to a quadrant index (default: top-right) ───────────
    hi_idx = 1
    if isinstance(highlight, int):
        hi_idx = highlight
    elif isinstance(highlight, str):
        for i, q in enumerate(quads):
            if q.get("name") == highlight:
                hi_idx = i
                break

    # ── plot frame: gutters for the rotated Y title + its pole captions, and the
    #    X title + its pole captions below the grid ────────────────────────────
    pad_l = int(Inches(0.34))      # Y-axis title (rotated, far-left gutter)
    pad_yt = int(Inches(0.40))     # Y pole captions (high / low), narrow strip
    pad_b = int(Inches(0.34))      # X-axis title (bottom gutter)
    pad_xt = int(Inches(0.30))     # X pole captions (low / high)
    pl = left + pad_l + pad_yt
    pt = top
    pr = left + width
    pb = top + height - pad_b - pad_xt
    pw = pr - pl
    ph = pb - pt
    col_w = pw // 2
    row_h = ph // 2

    # quadrant index for grid position (col, row): 0=TL,1=TR,2=BL,3=BR
    _grid = {(0, 0): 0, (1, 0): 1, (0, 1): 2, (1, 1): 3}

    # ── four cells: ONE teal ACCENT marks the focal scenario, rest faint grey ──
    for col in (0, 1):
        for row in (0, 1):
            idx = _grid[(col, row)]
            q = quads[idx]
            is_hi = (idx == hi_idx)
            cx = pl + col * col_w
            cy = pt + row * row_h
            cw = (pr - cx) if col == 1 else col_w
            ch = (pb - cy) if row == 1 else row_h

            fill = Palette.ACCENT if is_hi else Palette.GREY_100
            add_rect(slide, cx, cy, cw, ch, fill=fill,
                     line=Palette.WHITE, line_w=Pt(2))

            inset = int(Inches(0.18))
            tw = cw - 2 * inset
            # scenario name (KO bold) top-left of the cell
            name_color = Palette.WHITE if is_hi else Palette.INK
            add_text(slide, cx + inset, cy + inset, tw, int(Inches(0.34)),
                     q.get("name", ""), size=14, bold=True, color=name_color,
                     align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
            # one-line narrative, below the name
            txt = q.get("text", "")
            if txt:
                # white on the saturated highlight; GREY_900 (not GREY_600) on the
                # faint grey cell so the narrative clears presentation-distance
                # contrast instead of reading tone-on-tone.
                txt_color = Palette.WHITE if is_hi else Palette.GREY_900
                add_text(slide, cx + inset, cy + inset + int(Inches(0.40)),
                         tw, ch - inset - int(Inches(0.40)) - int(Inches(0.08)),
                         txt, size=11, bold=False, color=txt_color,
                         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── frame outline over the cells, plus a slightly stronger centre cross so the
    #    two-axis split reads as the structuring idea ──────────────────────────
    add_rect(slide, pl, pt, pw, ph, fill=None, line=Palette.GREY_400, line_w=Pt(1.25))
    xmid = pl + col_w
    ymid = pt + row_h
    add_rect(slide, xmid - int(Pt(0.75)), pt, int(Pt(1.5)), ph, fill=Palette.GREY_400)
    add_rect(slide, pl, ymid - int(Pt(0.75)), pw, int(Pt(1.5)), fill=Palette.GREY_400)

    # ── axis pole captions: X low/high below the grid, Y high/low up the strip ─
    for col, cap in enumerate(x_labels[:2]):
        al = PP_ALIGN.LEFT if col == 0 else PP_ALIGN.RIGHT
        add_text(slide, pl + col * col_w + int(Inches(0.02)),
                 pb + int(Inches(0.02)), col_w - int(Inches(0.04)), pad_xt, cap,
                 size=10, bold=False, color=Palette.GREY_600, align=al,
                 anchor=MSO_ANCHOR.TOP)
    # Rotated text needs a WIDE-SHORT unrotated box (width = the vertical run it will
    # occupy after rotating, height = one line); a tall-narrow box would spill its
    # glyphs outside the strip. Build each pole caption to span its row height, place
    # its centre in the middle of the narrow Y-pole strip, then rotate 270°. The two
    # poles align to the outer ends of their rows (high pole top, low pole bottom).
    cap_bw = row_h - int(Inches(0.04))
    cap_bh = int(pad_yt * 0.78)
    # Push the pole strip further right of the rotated y-title (was 0.66) so the two
    # rotated columns don't crowd each other, and darken the captions one step
    # (GREY_600 → GREY_900) so they clear presentation-distance contrast instead of
    # reading as faint tone-on-tone.
    cap_cx = left + pad_l + int(pad_yt * 0.80)   # pole strip, shifted right of the y-title
    for row, cap in enumerate(y_labels[:2]):
        al = PP_ALIGN.LEFT if row == 0 else PP_ALIGN.RIGHT   # → outer end after rotate
        cap_cy = pt + row * row_h + row_h // 2
        yc = add_text(slide, cap_cx - cap_bw // 2, cap_cy - cap_bh // 2,
                      cap_bw, cap_bh, cap, size=10, bold=False,
                      color=Palette.GREY_900, align=al, anchor=MSO_ANCHOR.MIDDLE)
        yc.text_frame.word_wrap = False
        yc.rotation = 270

    # ── axis titles: Y rotated up the far-left gutter, X centred along the bottom ─
    if y_title:
        # Build the box horizontal (width = plot height, a comfortable line-height
        # as thickness) then rotate 270° about its centre, which sits in the middle
        # of the far-left title gutter and vertically centred on the plot.
        bw, bh = ph, int(Inches(0.26))
        bx = left + int(pad_l / 2) - int(bw / 2)
        by = pt + int(ph / 2) - int(bh / 2)
        yt = add_text(slide, bx, by, bw, bh, y_title, size=11, bold=True,
                      color=Palette.GREY_900, align=PP_ALIGN.CENTER,
                      anchor=MSO_ANCHOR.MIDDLE)
        yt.text_frame.word_wrap = False          # keep the uncertainty on one line
        yt.rotation = 270
    if x_title:
        add_text(slide, pl, pb + pad_xt + int(Inches(0.01)), pw, int(Inches(0.28)),
                 x_title, size=11.5, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)

    return left, top, width, height


def demo(slide):
    add_action_title(slide,
                     "규제 강화·기술 빠른 채택이 겹치는 '디지털 표준 경쟁' 시나리오를 기준으로 전략을 설계하라",
                     kicker="시나리오 플래닝",
                     source="출처: 예시 데이터 · 음영 = 기준(focal) 시나리오")
    add_scenario_matrix(
        slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.3),
        # scenarios ordered [TL, TR, BL, BR]; X left=더딘 채택 right=빠른 채택,
        # Y top=강한 규제 bottom=느슨한 규제 — each narrative matches its cell.
        [{"name": "보호 장벽 고착",
          "text": "강한 규제 + 더딘 채택 — 기존 사업자 보호, 혁신 정체"},
         {"name": "디지털 표준 경쟁",
          "text": "강한 규제 + 빠른 채택 — 표준 선점과 컴플라이언스가 승부처"},
         {"name": "점진적 현상 유지",
          "text": "느슨한 규제 + 더딘 채택 — 변화 완만, 기존 구도 지속"},
         {"name": "승자독식 가속",
          "text": "느슨한 규제 + 빠른 채택 — 플랫폼 선점 기업이 시장 장악"}],
        highlight="디지털 표준 경쟁",
        x_title="기술 채택 속도  →",
        y_title="규제 강도  →",
        x_labels=("더딘 채택", "빠른 채택"),
        y_labels=("강한 규제", "느슨한 규제"))
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "두 불확실성이 모두 고조되는 '디지털 표준 경쟁'을 기준 시나리오로 삼아, "
                "표준 선점과 규제 대응 역량을 지금 확보하라. 나머지 세 시나리오에도 "
                "유효한 'no-regret' 과제부터 착수한다.")
