"""Recommendation box — one bold recommendation over 2-3 supporting reasons (custom shapes).

The decision slide's punchline: a single emphasized RECOMMENDATION block runs full width
across the top — a navy panel with an ACCENT left rail and an ACCENT "권고" tag, holding the
one-sentence call to action in large type. Below it sit the supporting reasons as a clean,
even row of cards, each led by an ACCENT number chip (1/2/3), a bold reason headline, and a
quiet detail line. Following data-ink discipline the recommendation itself is the single
ACCENT-anchored hero; the reason chips carry the accent while their bodies stay grey so the
eye lands on the statement first, then reads the support. Self-contained autoshapes (no native
chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def _reason(slide, left, top, width, height, num, headline, detail):
    """One supporting-reason card: a white panel framed in grey with an ACCENT number
    chip in the corner, a bold headline, and a muted detail line beneath it."""
    left, top, width, height = int(left), int(top), int(width), int(height)

    # panel frame — keeps the reasons reading as one even grid
    add_rect(slide, left, top, width, height, fill=Palette.WHITE,
             line=Palette.GREY_200, line_w=Pt(0.75))
    # ACCENT top rule so each card carries a sliver of the highlight color
    add_rect(slide, left, top, width, Pt(2.4), fill=Palette.ACCENT)

    pad = int(Inches(0.18))
    # ── ACCENT number chip ──
    chip = int(Inches(0.46))
    add_rect(slide, left + pad, top + pad, chip, chip, fill=Palette.ACCENT)
    add_text(slide, left + pad, top + pad, chip, chip, str(num),
             size=18, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    # ── reason headline (bold, ink) next to the chip ──
    hx = left + pad + chip + int(Inches(0.14))
    hw = left + width - hx - pad
    head_h = int(Inches(0.62))
    add_text(slide, hx, top + pad, hw, head_h, headline,
             size=12.5, bold=True, color=Palette.INK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── detail line (muted) under the chip+headline row ──
    body_t = top + pad + max(chip, head_h) + int(Inches(0.06))
    add_text(slide, left + pad, body_t, width - 2 * pad,
             top + height - body_t - pad, detail,
             size=11, bold=False, color=Palette.GREY_600,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)


def add_recommendation(slide, left, top, width, height, recommendation, reasons,
                       label="권고", banner_h=Inches(1.55), gap=Inches(0.2)):
    """Draw a recommendation box inside the (left, top, width, height) box.

    recommendation: str — the one-sentence call to action, shown large in the top banner.
    reasons: list of supporting reasons (2-3 recommended). Each item is either
        a plain str (used as the headline, no detail), or
        (headline, detail) — a bold headline plus a quiet supporting line.
    label: the eyebrow tag inside the banner (e.g. "권고").
    banner_h: height reserved for the recommendation banner.
    gap: horizontal gap between reason cards.

    The recommendation banner is the single ACCENT-anchored hero (navy panel + ACCENT rail);
    the reason cards stay quiet (grey bodies, ACCENT chips) so the eye lands on the statement.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    gap = int(gap)
    banner_h = int(banner_h)

    # normalise reasons -> list of (headline, detail)
    norm = []
    for r in reasons:
        if isinstance(r, (tuple, list)):
            headline = r[0]
            detail = r[1] if len(r) > 1 else ""
        else:
            headline, detail = r, ""
        norm.append((headline, detail))
    n = max(1, len(norm))

    # ── recommendation banner: navy panel, ACCENT left rail, eyebrow tag + statement ──
    rail_w = int(Pt(6))
    add_rect(slide, left, top, width, banner_h, fill=Palette.NAVY)
    add_rect(slide, left, top, rail_w, banner_h, fill=Palette.ACCENT)
    pad_x = int(Inches(0.28))
    bx = left + rail_w + pad_x
    bw = width - rail_w - 2 * pad_x
    # eyebrow tag (권고) — small ACCENT all-caps-style marker
    ey_h = int(Inches(0.3))
    add_text(slide, bx, top + int(Inches(0.16)), bw, ey_h, label,
             size=11.5, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    # the recommendation — large hero statement
    add_text(slide, bx, top + int(Inches(0.16)) + ey_h,
             bw, banner_h - int(Inches(0.16)) - ey_h - int(Inches(0.12)),
             recommendation, size=17, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── supporting reasons: even row of cards beneath the banner ──
    cards_t = top + banner_h + int(Inches(0.22))
    avail_h = top + height - cards_t          # space left below the banner
    card_w = (width - gap * (n - 1)) // n

    # Hug the content: size cards to the chip/headline row + the wrapped detail,
    # instead of stretching to fill the whole box (which left big empty bottoms).
    pad = int(Inches(0.18))
    chip = int(Inches(0.46))
    head_h = int(Inches(0.62))
    detail_w = card_w - 2 * pad
    # estimate wrapped detail lines (Korean-aware advance ~ one glyph per ~11.6pt)
    char_w = max(1, int(Pt(11) * 1.05))
    cpl = max(8, detail_w // char_w)
    max_chars = max((len(d) for _, d in norm), default=0)
    detail_lines = max(1, (max_chars + cpl - 1) // cpl)
    detail_h = detail_lines * int(Pt(11) * 1.45)
    content_h = pad + max(chip, head_h) + int(Inches(0.08)) + detail_h + pad
    cards_h = min(avail_h, content_h)         # never exceed the room we have

    for i, (headline, detail) in enumerate(norm):
        cx = left + i * (card_w + gap)
        _reason(slide, cx, cards_t, card_w, cards_h, i + 1, headline, detail)

    return left, top, width, height


def demo(slide):
    add_action_title(slide, "프리미엄 라인에 투자를 집중해 수익성 반전을 이끌어야 한다",
                     kicker="권고", source="출처: 예시 데이터")
    add_recommendation(
        slide, MARGIN, Inches(2.0), Inches(12.2), Inches(4.5),
        recommendation="향후 12개월간 마케팅·R&D 예산의 60%를 프리미엄 라인에 "
                       "재배분하고, 저가 라인은 수익성 기준으로 선별 운영하라.",
        reasons=[
            ("프리미엄 마진이 2배 높다",
             "프리미엄 영업이익률 24% vs 일반 11%. 매출의 24%가 이익의 절반을 책임진다."),
            ("저가 시장은 구조적으로 악화 중",
             "신규 경쟁사 진입으로 일반 라인 판가가 18% 하락했고 반전 신호가 없다."),
            ("프리미엄 수요는 두 자릿수로 성장",
             "프리미엄 세그먼트가 3년 연속 CAGR 30%로 성장해 투자 회수 기간이 짧다."),
        ])
    # SO WHAT callout sits clear of the source footnote (~y=7.12") at the slide foot:
    # its body ends near 6.4", leaving a comfortable gap below.
    add_callout(slide, MARGIN, Inches(5.85), Inches(12.2), Inches(0.55),
                "결론은 명확하다. 프리미엄 전환에 자원을 우선 배분하고, 저가 라인은 방어가 아닌 "
                "선별 운영으로 전환하라.")
