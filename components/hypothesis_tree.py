"""Hypothesis tree — a root hypothesis decomposed into testable sub-hypotheses, each
backed by a concrete analysis.

The issue-tree's sibling: instead of neutral questions, every node is a *claim*. A single
주가설 (root hypothesis) on the left branches left→right into 하위가설 (sub-hypotheses),
and each sub-hypothesis carries one or more leaf 분석 (the evidence/analysis that would
prove or disprove it). Leaves wear a small status pill — supported / mixed / open — so the
reader sees at a glance where the proof stands. One sub-hypothesis branch carries the
message in ACCENT; the rest are muted navy/greys (data-ink discipline). Elbow connectors
are quiet grey rules, drawn behind the boxes so the joins stay clean.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


# Leaf evidence states → pill fill (data-ink: only "supported" earns ACCENT later;
# here the pill is a quiet status chip so the box label stays the focus).
_STATUS = {
    "supported": ("입증", Palette.ACCENT),
    "mixed":     ("부분", Palette.ACCENT2),
    "open":      ("미검증", Palette.GREY_400),
}


def _node_text(sp, title, sub=None, title_size=11, title_color=None,
               sub_color=None, anchor=MSO_ANCHOR.MIDDLE):
    """Center a bold title (and optional muted sub-line) inside a node box."""
    title_color = title_color or Palette.WHITE
    tf = sp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = int(Pt(5)); tf.margin_right = int(Pt(5))
    tf.margin_top = int(Pt(2)); tf.margin_bottom = int(Pt(2))
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.size = Pt(title_size); r.font.bold = True
    r.font.name = FONT; r.font.color.rgb = title_color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = sub
        r2.font.size = Pt(8.5); r2.font.name = FONT
        r2.font.color.rgb = sub_color or Palette.GREY_200
    return sp


def _elbow(slide, x0, y0, x1, y1, color):
    """A right-angle (horizontal→vertical→horizontal) connector from the right edge of a
    parent at (x0, y0) to the left edge of a child at (x1, y1). Drawn as thin grey rules."""
    thick = int(Pt(1.4))
    midx = int((x0 + x1) / 2)
    # horizontal stub out of the parent
    add_rect(slide, int(x0), int(y0 - thick / 2), int(midx - x0), thick, fill=color)
    # vertical riser at the midline (covers the y-gap between parent and child)
    ya, yb = (y0, y1) if y0 <= y1 else (y1, y0)
    add_rect(slide, int(midx - thick / 2), int(ya), thick, int(yb - ya) + thick, fill=color)
    # horizontal run into the child
    add_rect(slide, int(midx), int(y1 - thick / 2), int(x1 - midx), thick, fill=color)


def _leaf_pill(slide, x, y, label, fill):
    """A small rounded status chip placed at the right end of a leaf box."""
    w = int(Inches(0.46)); h = int(Inches(0.2))
    sp = add_rect(slide, int(x), int(y), w, h, fill=fill,
                  shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    try:
        sp.adjustments[0] = 0.5
    except (IndexError, KeyError):
        pass
    add_text(slide, int(x), int(y), w, h, label, size=7.5, bold=True,
             color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return w


def add_hypothesis_tree(slide, left, top, width, height, root, branches,
                        colors=None, highlight=0, vgap=Pt(9)):
    """Draw a hypothesis tree inside the (left, top, width, height) box.

    root: str — the 주가설 (root hypothesis), shown in the left column.
    branches: list of (sub_hypothesis, leaves) — each a 하위가설 with its supporting
        analyses. ``leaves`` is a list of either a plain str (the 분석) or a
        (analysis, status) tuple where status is one of "supported" | "mixed" | "open"
        (rendered as a small chip). Branch ``highlight`` is drawn in ACCENT (the message);
        the rest are muted navy/greys.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or SERIES
    vgap = int(vgap)
    nb = len(branches)

    # ── three columns: root | sub-hypotheses | analyses (leaves) ──────────────
    # The root is a narrow anchor on the left; sub-hypotheses sit in the middle;
    # the leaves take the widest column on the right (longest text).
    col_gap = int(width * 0.045)
    root_w = int(width * 0.205)
    sub_w = int(width * 0.275)
    leaf_x = left + root_w + sub_w + 2 * col_gap
    leaf_w = left + width - leaf_x
    sub_x = left + root_w + col_gap

    # Total leaf count drives the vertical rhythm: every leaf gets an equal row so
    # the whole tree stays balanced regardless of how many leaves each branch holds.
    total_leaves = sum(max(1, len(lv)) for _, lv in branches) or 1
    leaf_h = int((height - vgap * (total_leaves - 1)) / total_leaves)
    leaf_h = min(leaf_h, int(Inches(0.62)))            # cap so tall trees don't bloat
    block_h = total_leaves * leaf_h + (total_leaves - 1) * vgap
    y0 = top + max(0, (height - block_h) // 2)         # vertically center the block

    muted = [Palette.NAVY, Palette.GREY_600, Palette.NAVY, Palette.GREY_600,
             Palette.NAVY, Palette.GREY_600]

    # First pass: walk the leaves top→down, recording each branch's leaf y-centers so
    # the sub-hypothesis box can be centered on its children and the root on all of them.
    branch_geo = []          # (sub_color, [(leaf_label, status, ly)], sub_center_y)
    cursor = y0
    for bi, (sub, leaves) in enumerate(branches):
        lv = list(leaves) if leaves else [""]
        centers = []
        rows = []
        for leaf in lv:
            if isinstance(leaf, (tuple, list)):
                lab, status = (leaf[0], leaf[1] if len(leaf) > 1 else None)
            else:
                lab, status = leaf, None
            cy = cursor + leaf_h // 2
            rows.append((lab, status, cy))
            centers.append(cy)
            cursor += leaf_h + vgap
        sub_color = Palette.ACCENT if bi == highlight else muted[bi % len(muted)]
        sub_center = int(sum(centers) / len(centers))
        branch_geo.append((sub_color, rows, sub_center))

    # ── connectors first (behind the boxes) ──────────────────────────────────
    root_cx_r = left + root_w                      # right edge of the root box
    root_cy = top + height // 2
    sub_h = int(min(leaf_h * 1.35, Inches(0.78)))

    for sub_color, rows, sub_center in branch_geo:
        # root → sub-hypothesis (quiet grey; ACCENT branch gets a faint accent rule)
        edge_c = Palette.GREY_400 if sub_color != Palette.ACCENT else Palette.ACCENT
        _elbow(slide, root_cx_r, root_cy, sub_x, sub_center, Palette.GREY_400)
        # sub-hypothesis → each of its leaves
        for _, _, ly in rows:
            _elbow(slide, sub_x + sub_w, sub_center, leaf_x, ly, edge_c)

    # ── root hypothesis: the ACCENT anchor on the left, spanning the tree height ──
    root_h = int(min(height, Inches(1.6)))
    root_sp = add_rect(slide, left, int(root_cy - root_h / 2), root_w, root_h,
                       fill=Palette.ACCENT, line=Palette.WHITE, line_w=Pt(1.25))
    _node_text(root_sp, root, "주가설", title_size=12.5, title_color=Palette.WHITE,
               sub_color=Palette.GREY_100)

    # ── sub-hypotheses (middle) + their analysis leaves (right) ───────────────
    for (sub, leaves), (sub_color, rows, sub_center) in zip(branches, branch_geo):
        sp = add_rect(slide, sub_x, int(sub_center - sub_h / 2), sub_w, sub_h,
                      fill=sub_color, line=Palette.WHITE, line_w=Pt(1))
        _node_text(sp, sub, title_size=11, title_color=Palette.WHITE,
                   sub_color=Palette.GREY_200)
        for lab, status, ly in rows:
            box = add_rect(slide, leaf_x, int(ly - leaf_h / 2), leaf_w, leaf_h,
                           fill=Palette.GREY_100, line=Palette.GREY_200, line_w=Pt(0.75))
            # leave room on the right for the status pill when present
            pill = _STATUS.get(status)
            pad = int(Inches(0.62)) if pill else int(Inches(0.16))
            add_text(slide, leaf_x + int(Inches(0.12)), int(ly - leaf_h / 2),
                     leaf_w - pad, leaf_h, lab, size=9.5,
                     color=Palette.GREY_900, align=PP_ALIGN.LEFT,
                     anchor=MSO_ANCHOR.MIDDLE)
            if pill:
                plabel, pfill = pill
                _leaf_pill(slide, leaf_x + leaf_w - int(Inches(0.54)),
                           int(ly - Inches(0.1)), plabel, pfill)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "이탈 급증은 가격이 아니라 온보딩 실패에서 비롯됐다",
                     kicker="가설 트리", source="출처: 예시 데이터 · Hypothesis Tree")
    root = "신규 고객 이탈률이 업계 평균의 2배다"
    branches = [
        ("가격이 경쟁사 대비 비싸다", [
            ("동급 4사 요금제 벤치마크", "open"),
            ("가격 민감도 설문(N=600)", "mixed"),
        ]),
        ("초기 온보딩이 실패한다", [
            ("첫 7일 활성화율 코호트 분석", "supported"),
            ("온보딩 퍼널 단계별 이탈", "supported"),
            ("이탈 고객 심층 인터뷰(N=20)", "supported"),
        ]),
        ("핵심 기능이 부족하다", [
            ("기능별 사용 로그 분석", "mixed"),
            ("경쟁사 기능 격차 매핑", "open"),
        ]),
    ]
    add_hypothesis_tree(slide, MARGIN, Inches(2.0), Inches(8.05), Inches(4.5),
                        root, branches, highlight=1)
    add_legend(slide, MARGIN, Inches(6.62),
               ["입증된 분석", "부분 입증", "미검증"],
               [Palette.ACCENT, Palette.ACCENT2, Palette.GREY_400])
    add_callout(slide, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.5),
                "온보딩 가설은 3개 분석으로 모두 입증됐다. 가격·기능 가설은 근거가 약하니, "
                "자원을 첫 7일 활성화 개선에 집중하라.")
