"""OKR (목표·핵심결과) — one Objective branching down to its measurable Key Results.

The canonical OKR depiction: a single qualitative OBJECTIVE sits at the top (the
ambition — what we want to achieve), and 3-4 quantitative KEY RESULTS branch below it
(how we measure progress toward it), each carrying a progress bar and a percent. A thin
trunk drops from the objective and fans into each KR's top edge, so the "one objective →
many key results" hierarchy reads at a glance. The objective carries the message in
ACCENT (white type, the one thing the eye lands on); the KR cards recede to clean white
tiles with a navy header, their progress filled in ACCENT against a grey track (data-ink
discipline — one teal accent, navy + greys for everything else). Optionally a left rail
labels the alignment level (전사 → 팀) so company and team OKRs read as cascaded tiers.
Self-contained autoshapes (no native chart) so it always renders.

Key Result spec (dict or tuple):
    {"label": str, "progress": float}   # progress in 0..1 (0.45 -> 45%)
  or the shorthand tuple ("label", 0.45). ``progress`` drives both the bar fill and the
  percent caption; values are clamped to [0, 1].
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, add_legend, MARGIN)


def _norm_kr(kr):
    """Normalize a key-result entry to (label, progress) with progress clamped to [0,1]."""
    if isinstance(kr, (tuple, list)):
        label = kr[0]
        prog = kr[1] if len(kr) > 1 else 0.0
    else:
        label = kr.get("label", "")
        prog = kr.get("progress", 0.0)
    try:
        prog = float(prog)
    except (TypeError, ValueError):
        prog = 0.0
    return label, max(0.0, min(1.0, prog))


def _progress_bar(slide, x, y, w, h, frac):
    """A thin progress meter: a grey track with an ACCENT fill spanning `frac` of it.

    The fill is the one teal ACCENT — it is the quantitative signal the eye should read —
    over a quiet GREY_200 track so even a near-zero KR still shows its full meter."""
    add_rect(slide, x, y, w, h, fill=Palette.GREY_200)
    fill_w = int(w * frac)
    if fill_w > 0:
        add_rect(slide, x, y, fill_w, h, fill=Palette.ACCENT)


def _kr_card(slide, x, y, w, h, idx, label, frac):
    """One Key Result tile: a quiet 'KR n' index + percent on top, the objective-aligned
    label, and a progress bar at the foot. White card, navy index, ACCENT progress."""
    add_rect(slide, x, y, w, h, fill=Palette.WHITE, line=Palette.GREY_200, line_w=Pt(1))
    # thin ACCENT rule on the left edge ties each KR back to the (ACCENT) objective
    add_rect(slide, x, y, Pt(3), h, fill=Palette.ACCENT)

    pad = int(Inches(0.13))
    inner_x = x + pad
    inner_w = w - 2 * pad

    # ── header row: 'KR n' marker (left) + big percent (right) ────────────────
    head_h = int(Inches(0.30))
    add_text(slide, inner_x, y + pad, int(inner_w * 0.45), head_h, f"KR {idx}",
             size=10.5, bold=True, color=Palette.NAVY,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, inner_x + int(inner_w * 0.45), y + pad, int(inner_w * 0.55), head_h,
             f"{int(round(frac * 100))}%", size=15, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # ── progress bar pinned to the foot of the card ───────────────────────────
    bar_h = int(Inches(0.16))
    bar_y = y + h - pad - bar_h
    _progress_bar(slide, inner_x, bar_y, inner_w, bar_h, frac)

    # ── KR label fills the band between the header and the bar; centered in the
    #    band (MIDDLE) so a short one-line label sits in the visual middle of the
    #    card instead of pinning to the top and leaving a dead well above the bar ─
    lbl_y = y + pad + head_h + int(Inches(0.02))
    lbl_h = bar_y - lbl_y - int(Inches(0.05))
    add_text(slide, inner_x, lbl_y, inner_w, lbl_h, label,
             size=11, bold=False, color=Palette.GREY_900,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def add_okr(slide, left, top, width, height, objective, key_results,
            level=None, obj_h=Inches(1.0), gap=Inches(0.2)):
    """Draw an OKR (objective + key results) inside the (left, top, width, height) box.

    objective: the qualitative goal string (the ambition); drawn in the top ACCENT box.
    key_results: list of 3-4 entries, each {"label": str, "progress": float in 0..1} or
        the shorthand tuple ("label", 0.45). Each becomes an equal-width KR card with a
        progress bar; ``progress`` drives both the bar fill and the percent caption.
    level: optional (top_label, bottom_label) — e.g. ("전사", "팀") — that renders a thin
        left rail tagging the objective tier and the KR tier, so company→team OKRs read
        as cascaded levels. None hides the rail (the framework then spans the full width).
    obj_h: height of the objective box. gap: gutter between cards / objective and cards.

    Layout — the objective spans the top; a thin trunk drops from its base and fans into
    each KR card's top edge; the KR cards sit on an equal-width row beneath. The objective
    is the lone ACCENT (the message); the KR cards are quiet white tiles whose progress
    bars carry the only other teal. Returns the box.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    obj_h, gap = int(obj_h), int(gap)
    krs = [_norm_kr(k) for k in key_results] or [("", 0.0)]
    n = len(krs)

    # ── optional left rail for alignment levels (전사 → 팀) ─────────────────────
    rail_w = int(Inches(0.62)) if level else 0
    rail_gap = int(Inches(0.12)) if level else 0
    body_x = left + rail_w + rail_gap
    body_w = width - rail_w - rail_gap

    # ── objective box on top (the ACCENT message) ─────────────────────────────
    obj_x, obj_y = body_x, top
    add_rect(slide, obj_x, obj_y, body_w, obj_h, fill=Palette.ACCENT)
    # a quiet "OBJECTIVE / 목표" eyebrow over the goal sentence, both in white-on-teal
    add_text(slide, obj_x + int(Inches(0.18)), obj_y + int(Inches(0.1)),
             body_w - int(Inches(0.36)), int(Inches(0.24)), "OBJECTIVE · 목표",
             size=10, bold=True, color=Palette.GREY_100,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    add_text(slide, obj_x + int(Inches(0.18)), obj_y + int(Inches(0.34)),
             body_w - int(Inches(0.36)), obj_h - int(Inches(0.42)), objective,
             size=15, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── KR row geometry ───────────────────────────────────────────────────────
    cards_y = obj_y + obj_h + gap
    cards_h = top + height - cards_y
    card_w = int((body_w - gap * (n - 1)) / n)
    card_xs = [body_x + i * (card_w + gap) for i in range(n)]

    # ── connectors (drawn before the cards so the lines tuck under the tiles) ──
    lw = max(1, int(Pt(1.4)))
    trunk_mid_y = int(obj_y + obj_h + gap / 2)        # y of the horizontal manifold
    obj_cx = int(obj_x + body_w / 2)
    # stub down from the objective's base into the manifold
    add_rect(slide, int(obj_cx - lw / 2), obj_y + obj_h, lw, trunk_mid_y - (obj_y + obj_h),
             fill=Palette.GREY_400)
    # horizontal manifold spanning the outer card centers (skip if a single KR)
    kr_cxs = [int(cx + card_w / 2) for cx in card_xs]
    if n > 1:
        x_l, x_r = min(kr_cxs), max(kr_cxs)
        add_rect(slide, x_l, int(trunk_mid_y - lw / 2), x_r - x_l, lw,
                 fill=Palette.GREY_400)
    # drop from the manifold into each card's top edge
    for cx in kr_cxs:
        add_rect(slide, int(cx - lw / 2), trunk_mid_y, lw, cards_y - trunk_mid_y,
                 fill=Palette.GREY_400)

    # ── KR cards ───────────────────────────────────────────────────────────────
    for i, (cx, (label, frac)) in enumerate(zip(card_xs, krs), start=1):
        _kr_card(slide, cx, cards_y, card_w, cards_h, i, label, frac)

    # ── left rail: stacked level tags aligned to the objective / KR bands ──────
    if level:
        top_lab, bot_lab = level[0], level[1]
        add_rect(slide, left, obj_y, rail_w, obj_h, fill=Palette.NAVY)
        add_text(slide, left, obj_y, rail_w, obj_h, top_lab, size=10.5, bold=True,
                 color=Palette.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, left, cards_y, rail_w, cards_h, fill=Palette.GREY_100,
                 line=Palette.GREY_200, line_w=Pt(0.75))
        add_text(slide, left, cards_y, rail_w, cards_h, bot_lab, size=10.5, bold=True,
                 color=Palette.GREY_600, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "북미 시장 1위 목표 아래, 세 핵심결과 중 인지도만 순항하고 매출·유지율은 지연되고 있다",
                     kicker="OKR · 목표·핵심결과", source="출처: 예시 데이터 · 2026 2분기")
    # 1 Objective + 3 Key Results (진척%); 전사→팀 정렬 레일과 함께.
    key_results = [
        ("북미 신규 매출 ₩500억 달성", 0.42),
        ("브랜드 인지도 25% → 40%", 0.78),
        ("핵심 고객 유지율 92% 확보", 0.35),
    ]
    # height sized so KR cards sit tight to their one-line labels (no dead well
    # between the centered label and the foot-pinned progress bar)
    add_okr(slide, MARGIN, Inches(2.0), Inches(8.0), Inches(2.7),
            "북미 시장에서 압도적 1위 브랜드로 자리매김한다",
            key_results, level=("전사", "팀"))
    # 2-item legend mapped 1:1 to distinct fills: ACCENT = the teal objective box
    # (also the progress fill), NAVY = the KR index / 정렬 rail. (Dropping the old
    # 3rd '진척' entry which reused the identical ACCENT teal and read redundant.)
    add_legend(slide, MARGIN, Inches(6.55),
               ["목표 (Objective)", "핵심결과 (KR)"],
               [Palette.ACCENT, Palette.NAVY])
    add_callout(slide, Inches(9.0), Inches(2.0), Inches(3.6), Inches(3.6),
                "인지도(78%)는 목표를 상회하나 매출(42%)·유지율(35%)이 분기 절반을 밑돈다. "
                "남은 기간 자원을 매출 전환과 리텐션에 집중 재배치해야 한다.")
