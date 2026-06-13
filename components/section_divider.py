"""Section divider — a chapter break on a navy field (custom shapes).

The transition slide between sections of a deck: a deep-navy panel carries a large muted
section number, an ACCENT rule, and the section title in white. An optional agenda runs down
the side as a quiet tick-list with the current section highlighted in ACCENT and the rest in
muted grey — so the audience always knows where they are in the storyline. Following data-ink
discipline the navy recedes and a single ACCENT element (the rule + the live agenda tick)
lands the eye. All autoshapes (no native chart) so it always renders.
"""
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt, Emu
from .theme import (Palette, SERIES, FONT, add_text, add_rect,
                    add_action_title, add_callout, MARGIN)


def add_section_divider(slide, left, top, width, height, number, title,
                        agenda=None, current=None, kicker="SECTION"):
    """Draw a section divider inside the (left, top, width, height) box.

    number: str/int — the section number (e.g. "02"); shown big and muted on the navy field.
    title:  str — the section title (e.g. "시장 분석"), shown large in white.
    agenda: optional list[str] — the full section running order, drawn as a quiet tick-list
            down the right rail so the audience can see where this chapter sits.
    current: optional int — 0-based index of the live section within ``agenda``; that tick is
            highlighted in ACCENT and the rest are muted. Defaults to matching ``number``.
    kicker: the small eyebrow tag above the number (e.g. "SECTION").

    Layout — a full navy panel. The number/title block sits on the left; if an agenda is
    supplied it occupies a right rail with a thin divider. A single ACCENT rule under the
    number, plus the live agenda tick, are the only highlights.
    """
    left, top, width, height = int(left), int(top), int(width), int(height)
    number = str(number)

    # ── navy field fills the whole box ──
    add_rect(slide, left, top, width, height, fill=Palette.NAVY)

    # ── carve an optional right rail for the agenda tick-list ──
    has_agenda = bool(agenda)
    rail_w = int(min(width * 0.30, Inches(3.6))) if has_agenda else 0
    pad = int(Inches(0.55))
    body_l = left + pad
    body_w = width - rail_w - pad - (int(Inches(0.5)) if has_agenda else pad)

    # ── eyebrow kicker ──
    ky = top + int(Inches(0.7))
    add_text(slide, body_l, ky, body_w, int(Inches(0.3)),
             str(kicker).upper(), size=12, bold=True, color=Palette.ACCENT,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── big section number — large, muted so the title reads as the message ──
    num_h = int(Inches(1.7))
    ny = ky + int(Inches(0.34))
    add_text(slide, body_l, ny, body_w, num_h, number, size=96, bold=True,
             color=Palette.GREY_600, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    # ── ACCENT rule — the one highlight, sits between number and title ──
    ry = ny + num_h + int(Inches(0.06))
    add_rect(slide, body_l + int(Pt(3)), ry, int(Inches(0.9)), Pt(3.2), fill=Palette.ACCENT)

    # ── section title — large, white, the destination ──
    add_text(slide, body_l, ry + int(Inches(0.24)), body_w, int(Inches(1.4)),
             title, size=34, bold=True, color=Palette.WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

    # ── right rail: agenda running order, current tick in ACCENT, rest muted ──
    if has_agenda:
        rail_l = left + width - rail_w
        # thin vertical divider between body and rail
        add_rect(slide, rail_l - int(Inches(0.25)), top + int(Inches(0.85)),
                 Pt(1.0), height - int(Inches(1.7)), fill=Palette.GREY_600)
        add_text(slide, rail_l, top + int(Inches(0.7)), rail_w - pad, int(Inches(0.3)),
                 "AGENDA", size=11, bold=True, color=Palette.GREY_400,
                 align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)

        # which row is live: explicit ``current`` else match the section number
        if current is None:
            try:
                current = int(number) - 1
            except ValueError:
                current = 0

        n = len(agenda)
        list_t = top + int(Inches(1.25))
        list_h = height - int(Inches(1.25)) - int(Inches(0.6))
        row_h = list_h // max(1, n)
        tick = int(Pt(7))
        for i, item in enumerate(agenda):
            iy = list_t + i * row_h
            is_live = (i == current)
            dot_c = Palette.ACCENT if is_live else Palette.GREY_600
            txt_c = Palette.WHITE if is_live else Palette.GREY_400
            # leading tick/dot, vertically centered against the text line
            add_rect(slide, rail_l, iy + (row_h - tick) // 2, tick, tick, fill=dot_c)
            # two-digit ordinal + label
            add_text(slide, rail_l + tick + int(Inches(0.14)), iy,
                     rail_w - pad - tick - int(Inches(0.14)), row_h,
                     f"{i + 1:02d}   {item}", size=12.5, bold=is_live,
                     color=txt_c, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

    return left, top, width, height


def demo(slide):
    # Full-bleed divider: the navy panel covers the whole canvas (no action-title band),
    # which is the natural use of a section break. The action title is delivered as the
    # large section title on the navy field itself.
    from .theme import SLIDE_W, SLIDE_H
    add_section_divider(
        slide, 0, 0, SLIDE_W, SLIDE_H,
        number="02", title="시장 분석",
        agenda=["시장 개요와 범위", "시장 분석", "경쟁 구도", "성장 기회", "실행 로드맵"],
        current=1, kicker="섹션")
