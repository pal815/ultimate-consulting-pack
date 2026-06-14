"""Treemap — part-to-whole as nested rectangles sized by weight (squarified layout).

Each item gets a rectangle whose AREA is proportional to its weight, packed into rows
that keep aspect ratios near 1:1 (squarified). Reads as "which few items dominate the
whole". The largest item is the highlight (ACCENT); the rest are muted greys/navy.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from .theme import Palette, add_text, add_rect, add_action_title, add_callout, ink_on, MARGIN

# Treemap ramp: teal stays the ONLY accent (the dominant tile); everything else is
# navy + greys so the eye goes straight to the highlight. No secondary (orange) accent.
TREEMAP_COLORS = [Palette.ACCENT, Palette.NAVY, Palette.GREY_600, Palette.GREY_400,
                  Palette.GREY_900, Palette.GREY_200]


def _worst(row, length, scale):
    """Worst (max) aspect ratio in a row of areas given the side `length` it's laid along."""
    s = sum(row)
    if s <= 0 or length <= 0:
        return float("inf")
    s2 = (s * scale) ** 2
    rmax = max(row) * scale
    rmin = min(row) * scale
    return max((length * length * rmax) / s2, s2 / (length * length * rmin))


def _squarify(areas, x, y, w, h, scale, rects):
    """Recursively place `areas` (already scaled to fill w*h) into the box, appending
    (idx, x, y, w, h) tuples to `rects`. Lays rows along the shorter side."""
    items = list(areas)  # (orig_index, area)
    while items:
        length = min(w, h)
        row = [items[0]]
        best = _worst([a for _, a in row], length, scale)
        while len(row) < len(items):
            cand = row + [items[len(row)]]
            cw = _worst([a for _, a in cand], length, scale)
            if cw > best:
                break
            best = cw
            row = cand
        # lay this row along the shorter side, stacking on the longer side
        row_area = sum(a for _, a in row) * scale
        if w <= h:
            rh = row_area / w if w > 0 else 0
            rx = x
            for idx, a in row:
                rw = (a * scale / rh) if rh > 0 else 0
                rects.append((idx, rx, y, rw, rh))
                rx += rw
            y += rh
            h -= rh
        else:
            rw = row_area / h if h > 0 else 0
            ry = y
            for idx, a in row:
                rh = (a * scale / rw) if rw > 0 else 0
                rects.append((idx, x, ry, rw, rh))
                ry += rh
            x += rw
            w -= rw
        items = items[len(row):]


def add_treemap(slide, left, top, width, height, items, colors=None,
                gap=Pt(2), show_pct=True):
    """items: list of (label, value). Rectangle area ∝ value; largest item highlighted.

    Items are sorted descending so the dominant blocks anchor the top-left. Each cell
    shows its label, value and share; small cells drop the value to stay readable."""
    left, top, width, height = int(left), int(top), int(width), int(height)
    colors = colors or TREEMAP_COLORS
    gap = int(gap)
    data = sorted(items, key=lambda kv: kv[1], reverse=True)
    total = sum(v for _, v in data) or 1.0
    box_area = float(width) * float(height)
    scale = box_area / total

    # squarify on (orig_index, value); orig_index = rank (0 = largest = highlight)
    placed = []
    _squarify(list(enumerate(v for _, v in data)), left, top, width, height, scale, placed)
    placed.sort(key=lambda r: r[0])

    for rank, (label, val) in enumerate(data):
        _, rx, ry, rw, rh = placed[rank]
        rx, ry, rw, rh = int(rx), int(ry), int(rw), int(rh)
        # inset by the gap so tiles read as separated tiles, not one block
        cw = max(rw - gap, 1)
        ch = max(rh - gap, 1)
        fill = colors[rank % len(colors)]
        add_rect(slide, rx, ry, cw, ch, fill=fill)
        # label color: pick by the fill's actual luminance (single source of truth) so the
        # text always clears contrast — white on dark fills (navy/teal/dark grey), charcoal
        # ink on light ones. Replaces a hard-coded fill set that mis-coloured the navy tile.
        txt_color = ink_on(fill)
        share = 100.0 * val / total
        pad = int(Inches(0.07))
        # only label tiles big enough to hold text; scale detail to tile size
        if cw > int(Inches(0.7)) and ch > int(Inches(0.5)):
            big = cw > int(Inches(1.4)) and ch > int(Inches(0.95))
            label_txt = label if big else label
            add_text(slide, rx + pad, ry + pad, cw - 2 * pad,
                     ch - 2 * pad, label_txt,
                     size=12.5 if big else 10.5, bold=True, color=txt_color,
                     anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT)
            if show_pct:
                vh = int(Inches(0.5)) if big else int(Inches(0.26))
                # same "value (pct)" format on every labelled tile, large or small
                val_txt = f"{val:,.0f}  ({share:.0f}%)"
                add_text(slide, rx + pad, ry + ch - pad - vh, cw - 2 * pad, vh,
                         val_txt, size=14 if big else 10, bold=big,
                         color=txt_color, anchor=MSO_ANCHOR.BOTTOM, align=PP_ALIGN.LEFT)
        elif cw > int(Inches(0.32)) and ch > int(Inches(0.2)):
            add_text(slide, rx + pad, ry, cw - 2 * pad, ch, f"{share:.0f}%",
                     size=9, bold=True, color=txt_color,
                     anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "포트폴리오 매출의 절반 이상이 클라우드·핀테크 두 사업에서 나온다",
                     kicker="사업부별 매출 비중", source="출처: 예시 데이터")
    # Single source of truth: values chosen so shares are whole numbers summing to 100%.
    # 3700+2400+1600+1100+800+400 = 10,000  →  37+24+16+11+8+4 = 100%.
    data = [("클라우드", 3700), ("핀테크", 2400), ("커머스", 1600),
            ("광고", 1100), ("게임", 800), ("기타", 400)]
    add_treemap(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(4.5), data)
    # Drive the callout numbers off the SAME data so they always match the tiles.
    total = sum(v for _, v in data)
    (l0, v0), (l1, v1) = data[0], data[1]
    p0, p1 = round(100 * v0 / total), round(100 * v1 / total)
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.7), Inches(3.2),
                f"{l0}({p0}%)와 {l1}({p1}%)가 전체의 {p0 + p1}%를 차지한다. "
                "성장 투자와 경영진 관심을 이 두 축에 집중하라.")
