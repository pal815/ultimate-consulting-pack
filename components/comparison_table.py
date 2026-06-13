"""Option comparison table — options × criteria decision grid (custom shapes).

A grid with options across the top and decision criteria down the left edge. Each cell holds
either a short text value or a check / cross mark (✓ / ✗), so a mixed qualitative–binary
comparison reads at a glance. Following data-ink discipline, exactly one option — the
recommendation — is highlighted with a Palette.ACCENT column wash, an accent header, and a
"추천" tag; the rival options stay muted in greys. Use to land a single decision: the eye is
pulled to the recommended column and to the marks that justify it.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    MARGIN)

_GLYPH_FONT = "Segoe UI Symbol"   # renderer-stable check / cross marks (cf. harvey_ball)


def _is_mark(v):
    """Recognize truthy / falsy mark tokens; returns True, False, or None (= plain text)."""
    if v is True:
        return True
    if v is False:
        return False
    s = str(v).strip().lower()
    if s in ("✓", "o", "y", "yes", "true", "1", "예", "가능", "지원"):
        return True
    if s in ("✗", "x", "n", "no", "false", "0", "아니오", "불가", "미지원", "-"):
        return False
    return None


def add_comparison_table(slide, left, top, width, height, options, criteria, cells,
                         recommend=None, label_w=None, header_h=None, gap=Pt(2)):
    """Draw an options × criteria comparison table inside the (left, top, width, height) box.

    options:   list[str]              (one per column, shown across the top)
    criteria:  list[str]              (one per row, shown down the left edge)
    cells:     list[list]             (cells[r][c]; rows × cols). Each entry is either a short
                                       text string or a mark token (True/False, "✓"/"✗",
                                       "O"/"X", "가능"/"불가", …) drawn as a check / cross.
    recommend: option name (or index) to highlight as the recommendation (optional).
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    nr, nc = len(criteria), len(options)
    label_w = int(label_w) if label_w else int(Inches(2.8))
    header_h = int(header_h) if header_h else int(Inches(0.52))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nc)
    row_h = grid_h // max(1, nr)

    # resolve the recommended column index (accept a name or an int index)
    rec_idx = None
    if isinstance(recommend, int):
        rec_idx = recommend if 0 <= recommend < nc else None
    elif recommend is not None and recommend in options:
        rec_idx = options.index(recommend)

    # full-height accent wash behind the recommended column (drawn first, under everything)
    if rec_idx is not None:
        rx = grid_x + rec_idx * col_w
        add_rect(slide, rx, top, col_w, height, fill=Palette.GREY_100)

    # column headers (options, across the top). The text box is inset horizontally and the
    # font shrunk ~1.5pt so the longest label ("C안 (퍼블릭 클라우드)") keeps the same
    # left/right breathing room as the shorter A/B headers instead of filling edge-to-edge.
    head_pad = int(Inches(0.07))
    for j, opt in enumerate(options):
        cx = grid_x + j * col_w
        is_rec = (j == rec_idx)
        if is_rec:
            add_rect(slide, cx + gap, top, col_w - 2 * gap, header_h - gap,
                     fill=Palette.ACCENT)
            add_text(slide, cx + head_pad, top, col_w - 2 * head_pad, header_h, opt,
                     size=11, bold=True, color=Palette.WHITE,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_rect(slide, cx + gap, top, col_w - 2 * gap, header_h - gap,
                     fill=Palette.NAVY)
            add_text(slide, cx + head_pad, top, col_w - 2 * head_pad, header_h, opt,
                     size=10.5, bold=True, color=Palette.WHITE,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # rows: criterion label on the left, then one cell per option
    for i, crit in enumerate(criteria):
        ry = grid_y + i * row_h
        # zebra band across the label gutter only (the rec wash owns its column)
        if i % 2 == 0:
            add_rect(slide, left, ry, label_w, row_h, fill=Palette.GREY_100)
        add_text(slide, left + int(Inches(0.12)), ry, label_w - int(Inches(0.2)), row_h,
                 crit, size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        row_cells = cells[i] if i < len(cells) else []
        for j in range(nc):
            val = row_cells[j] if j < len(row_cells) else ""
            cx = grid_x + j * col_w
            is_rec = (j == rec_idx)
            mark = _is_mark(val)
            if mark is True:
                add_text(slide, cx, ry, col_w, row_h, "✓", size=15, bold=True,
                         color=(Palette.ACCENT if is_rec else Palette.NAVY),
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                         font=_GLYPH_FONT)
            elif mark is False:
                add_text(slide, cx, ry, col_w, row_h, "✗", size=14, bold=True,
                         color=Palette.GREY_400, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE, font=_GLYPH_FONT)
            else:
                txt = str(val).strip()
                add_text(slide, cx + gap, ry, col_w - 2 * gap, row_h,
                         txt if txt else "–", size=11,
                         bold=is_rec,
                         color=(Palette.NAVY if is_rec else Palette.GREY_900),
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # thin white column separators over the grid for a crisp, ruled look
    for j in range(1, nc):
        sx = grid_x + j * col_w
        add_rect(slide, sx, grid_y, Pt(0.75), grid_h, fill=Palette.WHITE)
    # thin row separators
    for i in range(1, nr):
        sy = grid_y + i * row_h
        add_rect(slide, grid_x, sy, grid_w, Pt(0.75), fill=Palette.WHITE)

    # accent outline + "추천" tag around the recommended column
    if rec_idx is not None:
        rx = grid_x + rec_idx * col_w
        add_rect(slide, rx, top, col_w, height, fill=None,
                 line=Palette.ACCENT, line_w=Pt(1.75))
        tag_w = int(Inches(0.78))
        add_rect(slide, rx + (col_w - tag_w) // 2, top + height + int(Inches(0.08)),
                 tag_w, int(Inches(0.3)), fill=Palette.ACCENT,
                 shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        add_text(slide, rx + (col_w - tag_w) // 2, top + height + int(Inches(0.08)),
                 tag_w, int(Inches(0.3)), "추천", size=10.5, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "총소유비용과 확장성을 함께 보면 B안(하이브리드)이 최적의 선택이다",
                     kicker="도입 옵션 비교", source="출처: 예시 데이터")
    criteria = ["초기 투자비", "월 운영비용", "구축 기간", "확장성", "보안 인증"]
    options = ["A안 (온프레미스)", "B안 (하이브리드)", "C안 (퍼블릭 클라우드)"]
    cells = [
        ["높음",   "중간",   "낮음"],
        ["낮음",   "중간",   "높음"],
        ["6개월",  "3개월",  "1개월"],
        [False,    True,     True],
        [True,     True,     False],
    ]
    add_comparison_table(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
                         options, criteria, cells, recommend="B안 (하이브리드)")
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "B안은 구축 기간과 비용의 균형을 갖추면서 확장성·보안을 모두 충족한다. "
                "A안은 확장성, C안은 보안에서 탈락한다.")
