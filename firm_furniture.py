"""Firm-signature page furniture — the graphical-design layer.

`theme_engine.apply_theme()` re-skins the 147 content components (colours only). This
module draws the *brand-signature pages* a consulting deck opens and breaks with — covers,
chapter dividers, brand boards, agendas, closings — reproducing each firm's distinctive
graphical language (BCG black + green particle orb, EY black + spectrum blob + ㄱ-frame,
PwC floating orange parallelograms, KPMG dark navy ring-of-light, Accenture purple
liquid-glass, Deloitte green-dot minimal, McKinsey near-black serif + pale band, Bain white
+ red roundel). Geometry/colours come from the firm token (themes/<firm>.json); glow motifs
are rendered as PIL gradient PNGs for fidelity that flat autoshapes can't reach.

All functions take a live PPTX `slide`, the active token dict (`theme_engine.current()`),
and content strings. Firm wordmarks are set as styled TEXT (the real logos are trademarked);
this matches how the actual client decks substitute brand fonts with system fonts.
"""
import os
import hashlib
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE
import components as C
from components.theme import (SLIDE_W, SLIDE_H, MARGIN, add_text, add_rect)

EMU_IN = 914400
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "build", "_assets")


def _rgb(h):
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _col(tok, key, default="#000000"):
    v = tok.get("colors", {}).get(key)
    return _rgb(v) if isinstance(v, str) and v.startswith("#") else _rgb(default)


def _ensure_assets():
    os.makedirs(ASSETS, exist_ok=True)
    return ASSETS


# ───────────────────────── PIL gradient hero assets ─────────────────────────
def _png(name, render_fn, *params):
    """Cache a generated PNG by (name, params) hash so rebuilds are cheap."""
    _ensure_assets()
    key = hashlib.md5((name + repr(params)).encode()).hexdigest()[:10]
    path = os.path.join(ASSETS, f"{name}_{key}.png")
    if not os.path.exists(path):
        render_fn(path, *params)
    return path


def _radial_orb(path, size, inner_hex, outer_hex, bg_hex=None):
    """BCG-style luminous particle orb / soft radial glow."""
    from PIL import Image, ImageFilter
    import math
    W = H = size
    base = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    px = base.load()
    ir = [int(inner_hex[i:i+2], 16) for i in (1, 3, 5)]
    orr = [int(outer_hex[i:i+2], 16) for i in (1, 3, 5)]
    cx = cy = W / 2.0
    R = W / 2.0
    for y in range(H):
        for x in range(W):
            d = math.hypot(x - cx, y - cy) / R
            if d > 1:
                continue
            t = d * d
            r = int(ir[0] * (1 - t) + orr[0] * t)
            g = int(ir[1] * (1 - t) + orr[1] * t)
            b = int(ir[2] * (1 - t) + orr[2] * t)
            a = int(255 * (1 - d) ** 1.6)
            px[x, y] = (r, g, b, a)
    base = base.filter(ImageFilter.GaussianBlur(W / 60.0))
    base.save(path)


def _ring_of_light(path, size, ring_hex, glow_hex):
    """KPMG-style glowing concentric torus / data-eye burst."""
    from PIL import Image, ImageDraw, ImageFilter
    import math
    W = H = size
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dr = ImageDraw.Draw(img)
    rh = [int(ring_hex[i:i+2], 16) for i in (1, 3, 5)]
    gh = [int(glow_hex[i:i+2], 16) for i in (1, 3, 5)]
    cx = cy = W / 2.0
    # radial fiber-optic spokes
    for k in range(220):
        ang = (k / 220.0) * 2 * math.pi
        r0 = W * 0.20
        r1 = W * (0.30 + 0.18 * ((k * 97) % 13) / 13.0)
        x0, y0 = cx + r0 * math.cos(ang), cy + r0 * math.sin(ang)
        x1, y1 = cx + r1 * math.cos(ang), cy + r1 * math.sin(ang)
        dr.line([(x0, y0), (x1, y1)], fill=(gh[0], gh[1], gh[2], 120), width=max(1, W // 400))
    # concentric rings
    for rr, a in ((0.30, 230), (0.235, 150), (0.17, 90)):
        bb = [cx - W * rr, cy - W * rr, cx + W * rr, cy + W * rr]
        dr.ellipse(bb, outline=(rh[0], rh[1], rh[2], a), width=max(2, W // 130))
    img = img.filter(ImageFilter.GaussianBlur(W / 240.0))
    img.save(path)


def _spectrum_blob(path, w, h, stops):
    """EY-style full-spectrum gaussian-blurred gradient blob (transparent above)."""
    from PIL import Image, ImageFilter
    base = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    px = base.load()
    cols = [[int(s[i:i+2], 16) for i in (1, 3, 5)] for s in stops]
    n = len(cols)
    for x in range(w):
        f = x / max(1, w - 1) * (n - 1)
        i0 = int(f); i1 = min(i0 + 1, n - 1); t = f - i0
        r = int(cols[i0][0] * (1 - t) + cols[i1][0] * t)
        g = int(cols[i0][1] * (1 - t) + cols[i1][1] * t)
        b = int(cols[i0][2] * (1 - t) + cols[i1][2] * t)
        for y in range(h):
            vy = y / max(1, h - 1)
            a = int(255 * (vy ** 1.4))   # fade to transparent at the top
            px[x, y] = (r, g, b, a)
    base = base.filter(ImageFilter.GaussianBlur(min(w, h) / 9.0))
    base.save(path)


def _liquid_glass(path, size, stops):
    """Accenture-style purple/magenta liquid-glass blob."""
    from PIL import Image, ImageDraw, ImageFilter
    import math
    W = H = size
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    cols = [[int(s[i:i+2], 16) for i in (1, 3, 5)] for s in stops]
    layers = [(0.42, 0.40, 0), (0.30, 0.58, 1 % len(cols)), (0.22, 0.34, 2 % len(cols)),
              (0.16, 0.66, 1 % len(cols))]
    for rr, cyf, ci in layers:
        lay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        dr = ImageDraw.Draw(lay)
        c = cols[ci % len(cols)]
        cx, cy = W * (0.40 + 0.2 * cyf), H * cyf
        dr.ellipse([cx - W * rr, cy - W * rr * 1.2, cx + W * rr, cy + W * rr * 1.2],
                   fill=(c[0], c[1], c[2], 150))
        lay = lay.filter(ImageFilter.GaussianBlur(W / 14.0))
        img = Image.alpha_composite(img, lay)
    img.save(path)


def _soft_band(path, w, h, top_hex, bot_hex):
    """Vertical soft gradient band (McKinsey pale band / generic dark cover ground)."""
    from PIL import Image
    base = Image.new("RGB", (w, h))
    px = base.load()
    t = [int(top_hex[i:i+2], 16) for i in (1, 3, 5)]
    b = [int(bot_hex[i:i+2], 16) for i in (1, 3, 5)]
    for y in range(h):
        f = y / max(1, h - 1)
        col = (int(t[0]*(1-f)+b[0]*f), int(t[1]*(1-f)+b[1]*f), int(t[2]*(1-f)+b[2]*f))
        for x in range(w):
            px[x, y] = col
    base.save(path)


def _place(slide, png, left, top, width, height):
    return slide.shapes.add_picture(png, int(left), int(top), int(width), int(height))


# ───────────────────────── shared scaffolding ─────────────────────────
def _ground(slide, color):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=color)


def _wordmark(slide, firm, x, y, on_dark, accent):
    """Stylized firm wordmark (text stand-in for the trademarked logo)."""
    white = RGBColor(0xFF, 0xFF, 0xFF)
    dark = RGBColor(0x14, 0x14, 0x14)
    base = white if on_dark else dark
    H = Inches(0.34)
    if firm == "deloitte":
        tb = add_text(slide, x, y, Inches(2.2), H, "Deloitte", size=20, bold=True, color=base)
        add_text(slide, x + Inches(1.02), y, Inches(0.4), H, ".", size=20, bold=True, color=accent)
    elif firm == "pwc":
        add_text(slide, x, y, Inches(1.4), H, "pwc", size=22, bold=True, color=base)
        add_rect(slide, x + Inches(0.92), y + Inches(0.05), Inches(0.22), Inches(0.22),
                 fill=accent, shape=MSO_SHAPE.PARALLELOGRAM)
    elif firm == "ey":
        add_text(slide, x, y, Inches(1.0), Inches(0.5), "EY", size=30, bold=True,
                 color=RGBColor(0xFF, 0xE6, 0x00))
    elif firm == "bcg":
        add_text(slide, x, y, Inches(1.4), H, "BCG", size=22, bold=True, color=base)
    elif firm == "bain":
        add_text(slide, x, y, Inches(3.0), H, "BAIN & COMPANY", size=15, bold=True, color=base)
    elif firm == "kpmg":
        add_text(slide, x, y, Inches(1.8), H, "KPMG", size=22, bold=True, color=base)
    elif firm == "mckinsey":
        add_text(slide, x, y, Inches(3.4), H, "McKinsey & Company", size=17, bold=True, color=base)
    elif firm == "accenture":
        tb = add_text(slide, x, y, Inches(2.4), H, "accenture", size=19, bold=True, color=base)
        add_text(slide, x + Inches(1.78), y - Inches(0.02), Inches(0.4), H, ">", size=20,
                 bold=True, color=accent)
    # neutral / unknown: no firm wordmark (a generic "Neutral" label reads as a placeholder)


def _is_dark_cover(firm):
    return firm in ("accenture", "bcg", "deloitte", "ey", "kpmg")


# ───────────────────────── COVER ─────────────────────────
def cover(slide, tok, title, subtitle=None, meta=None):
    firm = tok.get("_name", "neutral")
    accent = _col(tok, "accent")
    primary = _col(tok, "primary")
    W, H = SLIDE_W, SLIDE_H

    if firm == "ey":
        _ground(slide, _rgb("#000000"))
        blob = _png("ey_spectrum", _spectrum_blob, 1280, 460,
                    ["#FFE600", "#FE6D00", "#D76388", "#0099DC", "#006B8B"])
        _place(slide, blob, 0, int(H * 0.55), W, int(H * 0.45))
        # ㄱ-frame (top + left only) around the title
        fx, fy, fw = Inches(0.8), Inches(1.5), Inches(7.2)
        add_rect(slide, fx, fy, fw, Pt(4), fill=_rgb("#FFE600"))
        add_rect(slide, fx, fy, Pt(4), Inches(2.2), fill=_rgb("#FFE600"))
        add_text(slide, fx + Inches(0.25), fy + Inches(0.3), Inches(8.0), Inches(1.9),
                 title, size=30, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        if subtitle:
            add_text(slide, fx + Inches(0.27), fy + Inches(2.35), Inches(8.5), Inches(0.5),
                     subtitle, size=14, color=RGBColor(0xFF, 0xFF, 0xFF))
        _wordmark(slide, firm, W - Inches(1.6), H - Inches(0.7), True, accent)
        add_text(slide, W - Inches(6.2), H - Inches(0.66), Inches(4.5), Inches(0.4),
                 "Shape the future with confidence", size=12,
                 color=RGBColor(0xFF, 0xFF, 0xFF), align=PP_ALIGN.RIGHT)

    elif firm == "bcg":
        _ground(slide, _rgb("#000000"))
        orb = _png("bcg_orb", _radial_orb, 720, "#7DF473", "#007C53")
        _place(slide, orb, int(W * 0.52), int(H * 0.16), int(W * 0.5), int(W * 0.5 * 1.0))
        add_text(slide, Inches(0.8), Inches(2.2), Inches(7.0), Inches(2.6), title,
                 size=34, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        if subtitle:
            add_text(slide, Inches(0.82), Inches(4.7), Inches(7.0), Inches(0.7), subtitle,
                     size=15, color=_rgb("#21C463"))
        _wordmark(slide, firm, Inches(0.8), Inches(0.55), True, accent)

    elif firm == "accenture":
        _ground(slide, _rgb("#000000"))
        lg = _png("acc_liquid", _liquid_glass, 760, ["#A100FF", "#D96AC9", "#7200BF"])
        _place(slide, lg, int(W * 0.5), int(H * 0.06), int(W * 0.52), int(W * 0.52))
        add_text(slide, Inches(0.8), Inches(2.3), Inches(7.0), Inches(2.6), title,
                 size=34, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        if subtitle:
            add_text(slide, Inches(0.82), Inches(4.8), Inches(7.0), Inches(0.7), subtitle,
                     size=15, color=_rgb("#C9A8FF"))
        _wordmark(slide, firm, Inches(0.8), Inches(0.55), True, accent)

    elif firm == "kpmg":
        _ground(slide, _rgb("#0C223B"))
        ring = _png("kpmg_ring", _ring_of_light, 760, "#A78BFA", "#510DBB")
        _place(slide, ring, int(W * 0.5), int(H * 0.10), int(W * 0.5), int(W * 0.5))
        add_text(slide, Inches(0.8), Inches(2.3), Inches(7.0), Inches(2.6), title,
                 size=33, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        if subtitle:
            add_text(slide, Inches(0.82), Inches(4.8), Inches(7.0), Inches(0.7), subtitle,
                     size=15, color=_rgb("#C2D4F4"))
        _wordmark(slide, firm, Inches(0.8), Inches(0.55), True, accent)

    elif firm == "deloitte":
        _ground(slide, _rgb("#000000"))
        # minimal: dashed orbit ring + green dot motif, title bottom-left lime
        add_rect(slide, int(W * 0.60), int(H * 0.22), Inches(3.4), Inches(3.4),
                 fill=None, line=_rgb("#86BE41"), line_w=Pt(1.2), shape=MSO_SHAPE.OVAL)
        add_text(slide, Inches(0.8), Inches(4.3), Inches(9.0), Inches(1.4), title,
                 size=32, bold=True, color=_rgb("#86BE41"))
        if subtitle:
            add_text(slide, Inches(0.82), Inches(5.7), Inches(9.0), Inches(0.7), subtitle,
                     size=14, color=RGBColor(0xFF, 0xFF, 0xFF))
        _wordmark(slide, firm, Inches(0.8), Inches(0.55), True, accent)

    elif firm == "pwc":
        _ground(slide, _rgb("#FFFFFF"))
        # floating orange parallelograms (dynamic mark)
        for i, (dx, w) in enumerate([(0.0, 2.4), (2.0, 2.0), (3.7, 1.4)]):
            add_rect(slide, Inches(4.6 + dx), Inches(4.4 + i * 0.12), Inches(w), Inches(0.9),
                     fill=accent if i == 0 else _rgb("#FD7B39"), shape=MSO_SHAPE.PARALLELOGRAM)
        add_text(slide, Inches(0.9), Inches(1.9), Inches(8.6), Inches(1.8), title,
                 size=34, bold=True, color=_rgb("#051924"))
        if subtitle:
            add_text(slide, Inches(0.92), Inches(3.5), Inches(8.0), Inches(0.5), subtitle,
                     size=14, bold=True, color=accent)
        _wordmark(slide, firm, Inches(0.9), Inches(0.6), False, accent)

    elif firm == "mckinsey":
        band = _png("mck_band", _soft_band, 1280, 720, "#0A1A2F", "#10243f")
        _place(slide, band, 0, 0, W, H)
        add_text(slide, Inches(0.9), Inches(2.4), Inches(10.0), Inches(2.2), title,
                 size=34, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), font="Georgia")
        if subtitle:
            add_text(slide, Inches(0.92), Inches(4.7), Inches(9.0), Inches(0.6), subtitle,
                     size=15, color=_rgb("#CDEBFC"))
        _wordmark(slide, firm, Inches(0.9), Inches(0.6), True, accent)

    elif firm == "bain":
        _ground(slide, _rgb("#FFFFFF"))
        add_rect(slide, 0, int(H * 0.0), W, Inches(0.18), fill=accent)   # top red rule
        # red circle-arrow roundel
        add_rect(slide, W - Inches(2.0), H - Inches(1.7), Inches(1.1), Inches(1.1),
                 fill=None, line=accent, line_w=Pt(3), shape=MSO_SHAPE.BLOCK_ARC)
        add_text(slide, Inches(0.9), Inches(2.4), Inches(9.0), Inches(2.0), title,
                 size=34, bold=True, color=_rgb("#21110C"))
        if subtitle:
            add_text(slide, Inches(0.92), Inches(4.4), Inches(8.5), Inches(0.6), subtitle,
                     size=14, color=accent)
        _wordmark(slide, firm, Inches(0.9), Inches(0.55), False, accent)

    else:  # neutral
        band = _png("neutral_band", _soft_band, 1280, 720, "#0B1F3A", "#14283f")
        _place(slide, band, 0, 0, W, H)
        add_rect(slide, Inches(0.9), Inches(2.5), Inches(0.9), Pt(5), fill=accent)
        add_text(slide, Inches(0.9), Inches(2.7), Inches(10.0), Inches(2.0), title,
                 size=34, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        if subtitle:
            add_text(slide, Inches(0.92), Inches(4.6), Inches(9.0), Inches(0.6), subtitle,
                     size=15, color=_rgb("#CFD8E2"))

    if meta:
        on_dark = _is_dark_cover(firm) or firm in ("mckinsey", "neutral")
        add_text(slide, Inches(0.9), H - Inches(0.5), Inches(9.0), Inches(0.35), meta, size=10.5,
                 color=RGBColor(0xCC, 0xCC, 0xCC) if on_dark else C.Palette.GREY_600)
    return slide


# ───────────────────────── DIVIDER ─────────────────────────
def divider(slide, tok, number, title, subtitle=None):
    firm = tok.get("_name", "neutral")
    accent = _col(tok, "accent")
    primary = _col(tok, "primary")
    W, H = SLIDE_W, SLIDE_H
    dark = _is_dark_cover(firm) or firm in ("mckinsey", "neutral")

    if firm == "pwc":
        _ground(slide, _rgb("#FFFFFF"))
        add_text(slide, Inches(0.9), Inches(0.7), Inches(4.0), Inches(2.2),
                 _roman(number), size=120, bold=True, color=accent, font="Georgia")
        add_text(slide, Inches(0.9), Inches(3.1), Inches(11.0), Inches(1.0), title,
                 size=30, bold=True, color=_rgb("#051924"))
        add_rect(slide, 0, int(H * 0.62), W, int(H * 0.38), fill=_rgb("#FCD8CA"))
        return slide

    if firm == "ey":
        _ground(slide, _rgb("#FFFFFF"))
        add_text(slide, MARGIN, Inches(0.7), Inches(11.5), Inches(1.6), title,
                 size=34, bold=True, color=_rgb("#000000"))
        if subtitle:
            add_text(slide, MARGIN, Inches(2.1), Inches(11.0), Inches(0.6), subtitle,
                     size=14, color=C.Palette.GREY_600)
        band = _png("ey_div_spectrum", _spectrum_blob, 1280, 360,
                    ["#FFE600", "#FE6D00", "#D76388", "#0099DC", "#006B8B"])
        _place(slide, band, 0, int(H * 0.5), W, int(H * 0.5))
        add_text(slide, MARGIN, int(H * 0.5) + Inches(0.3), Inches(2.0), Inches(1.2),
                 f"{number:02d}", size=44, bold=True, color=_rgb("#000000"))
        return slide

    if dark:
        ground = {"kpmg": "#0C223B", "mckinsey": "#0A1A2F"}.get(firm, "#000000")
        _ground(slide, _rgb(ground))
        add_rect(slide, MARGIN, Inches(2.7), Inches(0.9), Pt(5), fill=accent)
        add_text(slide, MARGIN, Inches(1.5), Inches(3.5), Inches(1.4), f"{number:02d}",
                 size=66, bold=True, color=accent,
                 font="Georgia" if firm == "mckinsey" else "Arial")
        add_text(slide, MARGIN, Inches(2.95), Inches(11.0), Inches(1.6), title,
                 size=32, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
                 font="Georgia" if firm == "mckinsey" else "Arial")
        if subtitle:
            add_text(slide, MARGIN, Inches(4.5), Inches(10.5), Inches(0.8), subtitle,
                     size=14, color=RGBColor(0xC6, 0xCE, 0xDA))
        return slide

    # light dividers (bain) — top color band + big number
    _ground(slide, _rgb("#FFFFFF"))
    add_rect(slide, 0, 0, W, Inches(1.5), fill=accent)
    add_text(slide, MARGIN, Inches(0.35), Inches(11.0), Inches(0.9), f"{number}. {title}",
             size=30, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    if subtitle:
        add_text(slide, MARGIN, Inches(2.2), Inches(11.0), Inches(0.8), subtitle,
                 size=15, color=C.Palette.GREY_700 if hasattr(C.Palette, "GREY_700") else C.Palette.GREY_600)
    return slide


# ───────────────────────── BRAND BOARD (design-system reference) ─────────────────────────
def brand_board(slide, tok):
    """Palette swatches + type ladder + motif strip — one design-system page per firm."""
    firm = tok.get("_name", "neutral")
    accent = _col(tok, "accent")
    label = {"mckinsey": "McKinsey & Company", "bcg": "Boston Consulting Group",
             "bain": "Bain & Company", "deloitte": "Deloitte", "pwc": "PwC", "ey": "EY",
             "kpmg": "KPMG", "accenture": "Accenture", "neutral": "Neutral"}.get(firm, firm)
    C.add_action_title(slide, f"{label} — 브랜드 디자인 시스템", kicker="DESIGN TOKENS",
                       source="픽셀 실측 기반 design_tokens/" + firm + ".json")
    cols = tok.get("colors", {})
    # ── palette swatches: left zone only (6 cols, narrow → clears the motif column) ──
    roles = [(k, v) for k, v in cols.items()
             if isinstance(v, str) and v.startswith("#") and not k.startswith("_")]
    roles = roles[:12]
    x0, y0, sw, gap = MARGIN, Inches(2.05), Inches(1.10), Inches(0.12)
    add_text(slide, x0, y0 - Inches(0.32), Inches(5), Inches(0.3), "팔레트 (실측 HEX)",
             size=12, bold=True, color=C.Palette.INK)
    for i, (k, v) in enumerate(roles):
        cx = x0 + (i % 6) * (sw + gap)
        cy = y0 + (i // 6) * Inches(1.18)
        add_rect(slide, cx, cy, sw, Inches(0.55), fill=_rgb(v))
        add_text(slide, cx, cy + Inches(0.57), sw, Inches(0.2), v, size=8, bold=True,
                 color=C.Palette.GREY_900)
        tb = add_text(slide, cx, cy + Inches(0.75), sw, Inches(0.2), k[:16], size=7,
                      color=C.Palette.GREY_600)
        tb.text_frame.word_wrap = False
    # ── type ladder: clamp display size so rows never overlap their slot ──────────
    ty = Inches(4.75)
    add_text(slide, x0, ty - Inches(0.32), Inches(5), Inches(0.3), "타이포 사다리 (pt 추정)",
             size=12, bold=True, color=C.Palette.INK)
    scale = tok.get("typography", {}).get("scale", {})
    yy = ty
    shown = 0
    for k, v in scale.items():
        if shown >= 5:
            break
        try:
            pt = float(v)
        except (TypeError, ValueError):
            continue
        sz = max(11, min(19, pt))
        add_text(slide, x0, yy, Inches(7.6), Inches(0.46), f"{k}  ·  {v}pt  Aa 가나다",
                 size=sz, bold=True, color=C.Palette.NAVY)
        yy += Inches(0.5)
        shown += 1
    # ── motif strip: right column (x=8.45) — clears the narrowed palette ──────────
    mx = Inches(8.45)
    add_text(slide, mx, Inches(1.73), Inches(4.3), Inches(0.3), "시그니처 모티프",
             size=12, bold=True, color=C.Palette.INK)
    motifs = tok.get("motifs", [])[:5]
    my = Inches(2.15)
    for m in motifs:
        add_rect(slide, mx, my + Inches(0.04), Pt(3), Inches(0.74), fill=accent)
        add_text(slide, mx + Inches(0.16), my, Inches(4.2), Inches(0.9),
                 _clip(m, 92), size=9.5, color=C.Palette.GREY_900)
        my += Inches(0.92)
    return slide


def _clip(text, n):
    """Truncate to <= n chars on a word boundary with an ellipsis (no mid-word cuts)."""
    if len(text) <= n:
        return text
    cut = text[:n]
    sp = cut.rfind(" ")
    if sp > n * 0.6:
        cut = cut[:sp]
    return cut.rstrip(" ,;·-") + "…"


# ───────────────────────── AGENDA ─────────────────────────
def agenda(slide, tok, items, active=None, title="목차"):
    firm = tok.get("_name", "neutral")
    accent = _col(tok, "accent")
    C.add_action_title(slide, title, kicker="AGENDA")
    x0, y0 = MARGIN, Inches(2.1)
    for i, it in enumerate(items):
        is_act = (active == i or active == it)
        cy = y0 + i * Inches(0.78)
        add_rect(slide, x0, cy, Inches(0.6), Inches(0.6),
                 fill=accent if is_act else C.Palette.GREY_200)
        add_text(slide, x0, cy, Inches(0.6), Inches(0.6), f"{i+1:02d}", size=16, bold=True,
                 color=RGBColor(0xFF, 0xFF, 0xFF) if is_act else C.Palette.GREY_600,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, x0 + Inches(0.85), cy, Inches(10.5), Inches(0.6), it, size=16,
                 bold=is_act, color=C.Palette.INK if is_act else C.Palette.GREY_900,
                 anchor=MSO_ANCHOR.MIDDLE)
    return slide


# ───────────────────────── CLOSING ─────────────────────────
def closing(slide, tok, title="감사합니다", contact=None):
    firm = tok.get("_name", "neutral")
    accent = _col(tok, "accent")
    dark = _is_dark_cover(firm) or firm in ("mckinsey", "neutral")
    if dark:
        ground = {"kpmg": "#0C223B", "mckinsey": "#0A1A2F"}.get(firm, "#000000")
        _ground(slide, _rgb(ground))
        tcol = RGBColor(0xFF, 0xFF, 0xFF)
    else:
        _ground(slide, _rgb("#FFFFFF"))
        tcol = C.Palette.INK
    add_rect(slide, MARGIN, Inches(3.0), Inches(0.9), Pt(5), fill=accent)
    add_text(slide, MARGIN, Inches(3.2), Inches(11.0), Inches(1.2), title, size=40, bold=True,
             color=tcol, font="Georgia" if firm == "mckinsey" else "Arial")
    if contact:
        add_text(slide, MARGIN, Inches(4.6), Inches(11.0), Inches(0.6), contact, size=13,
                 color=RGBColor(0xCC, 0xCC, 0xCC) if dark else C.Palette.GREY_600)
    _wordmark(slide, firm, SLIDE_W - Inches(3.6), SLIDE_H - Inches(0.7), dark, accent)
    return slide


def _roman(n):
    vals = [(10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = ""
    for v, s in vals:
        while n >= v:
            out += s; n -= v
    return out or "I"
