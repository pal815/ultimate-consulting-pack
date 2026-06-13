"""RACI matrix — tasks × roles responsibility grid (custom shapes).

Each cell carries an R/A/C/I code (Responsible / Accountable / Consulted / Informed) drawn as
a colored chip so the responsibility split reads at a glance. Following data-ink discipline,
the single decisive role — A (Accountable) — is highlighted in Palette.ACCENT, while R/C/I are
muted with navy and greys. Use to make ownership unambiguous across a workstream: the eye
lands on the accent chips first, answering "who is on the hook?" for every task.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from .theme import (Palette, add_text, add_rect, add_action_title, add_callout,
                    add_legend, MARGIN)

# RACI code -> (chip fill, text color). A is the one highlight; the rest are muted.
_CODES = {
    "A": (Palette.ACCENT,   Palette.WHITE),   # Accountable — the highlight
    "R": (Palette.NAVY,     Palette.WHITE),   # Responsible
    "C": (Palette.GREY_400, Palette.WHITE),   # Consulted
    "I": (Palette.GREY_200, Palette.NAVY),    # Informed — letter darkened to navy for legibility
}
_LEGEND = [("A 최종책임", Palette.ACCENT), ("R 실행", Palette.NAVY),
           ("C 협의", Palette.GREY_400), ("I 보고", Palette.GREY_200)]


def add_raci(slide, left, top, width, height, tasks, roles, assignments,
             label_w=None, header_h=None, gap=Pt(2), chip=Pt(22)):
    """Draw a tasks × roles RACI grid inside the (left, top, width, height) box.

    tasks:       list[str]            (one per row, shown down the left edge)
    roles:       list[str]            (one per column, shown across the top)
    assignments: list[list[str]]      (assignments[r][c] in {"R","A","C","I",""}; rows × cols)
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    nr, nc = len(tasks), len(roles)
    label_w = int(label_w) if label_w else int(Inches(2.6))
    header_h = int(header_h) if header_h else int(Inches(0.42))

    grid_x = left + label_w
    grid_y = top + header_h
    grid_w = width - label_w
    grid_h = height - header_h
    col_w = grid_w // max(1, nc)
    row_h = grid_h // max(1, nr)
    chip = int(chip)

    # column headers (roles, across the top)
    for j, role in enumerate(roles):
        cx = grid_x + j * col_w
        add_text(slide, cx, top, col_w, header_h, role, size=11, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)

    for i, task in enumerate(tasks):
        ry = grid_y + i * row_h
        # zebra band for the full row to anchor the eye across columns
        if i % 2 == 0:
            add_rect(slide, grid_x, ry, grid_w, row_h, fill=Palette.GREY_100)
        # row header (task, down the left edge)
        add_text(slide, left, ry, label_w - int(Inches(0.16)), row_h, task,
                 size=11, bold=True, color=Palette.GREY_900,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
        row_codes = assignments[i] if i < len(assignments) else []
        for j in range(nc):
            code = (row_codes[j] if j < len(row_codes) else "") or ""
            code = code.strip().upper()
            cx = grid_x + j * col_w
            if code in _CODES:
                fill, txt_color = _CODES[code]
                chx = cx + (col_w - chip) // 2
                chy = ry + (row_h - chip) // 2
                add_rect(slide, chx, chy, chip, chip, fill=fill,
                         shape=MSO_SHAPE.ROUNDED_RECTANGLE)
                add_text(slide, chx, chy, chip, chip, code, size=12, bold=True,
                         color=txt_color, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)
            else:
                # empty cell: a faint dash keeps the grid legible without chartjunk
                add_text(slide, cx, ry, col_w, row_h, "–", size=11,
                         color=Palette.GREY_400, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)

    # thin column separators over the grid for a crisp, ruled look
    for j in range(1, nc):
        sx = grid_x + j * col_w
        add_rect(slide, sx, grid_y, Pt(0.75), grid_h, fill=Palette.WHITE)

    # legend below the grid
    add_legend(slide, left, top + height + int(Inches(0.1)),
               [n for n, _ in _LEGEND], [c for _, c in _LEGEND], size=10)
    return left, top, width, height


def demo(slide):
    add_action_title(slide, "신제품 출시의 모든 과업에 단일 최종책임자(A)를 명확히 지정했다",
                     kicker="신제품 출시 R&R", source="출처: 예시 데이터")
    tasks = ["시장 조사", "제품 기획", "디자인 설계", "양산 준비", "출시 마케팅"]
    roles = ["PM", "R&D", "디자인", "마케팅"]
    assignments = [
        ["A", "C", "I", "R"],
        ["A", "R", "C", "C"],
        ["C", "I", "A", "R"],
        ["R", "A", "I", "I"],
        ["C", "I", "C", "A"],
    ]
    add_raci(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.2),
             tasks, roles, assignments)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.0),
                "과업별 A는 정확히 한 명이다. 책임 공백이나 중복 없이 의사결정 경로가 단일화됐다.")
