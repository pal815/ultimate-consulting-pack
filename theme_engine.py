"""Theme engine — re-skin the whole component library to any of the 8 firm themes.

The component library (`components/`) reads colour tokens from `components.theme.Palette`
and the module-level `SERIES` list AT CALL TIME. So swapping a theme is an in-place
mutation of those tokens — every one of the 147 components instantly adopts the new firm
palette with zero edits to the components themselves.

    from theme_engine import apply_theme, current, list_themes
    apply_theme("mckinsey")     # now every add_* component renders in McKinsey cobalt/orange
    apply_theme("neutral")      # back to the restrained default

Themes live in `themes/<name>.json` (the pixel-measured firm design tokens). `current()`
returns the full active token dict so the firm-furniture layer can read cover_spec, motifs,
geometry, etc. Colours never touch the page background here — apply_theme only swaps the
*content* palette (accent / structural / chart series / ink). Dark-canvas brand signatures
(KPMG, Accenture, EY covers) are drawn by `firm_furniture.py`, which reads the raw token.
"""
import os
import json
from pptx.dml.color import RGBColor
import components as C

THEMES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "themes")

# ── capture the library defaults ONCE so apply_theme('neutral') can restore them ──
_DEFAULTS = {
    "INK": C.Palette.INK, "NAVY": C.Palette.NAVY, "ACCENT": C.Palette.ACCENT,
    "ACCENT2": C.Palette.ACCENT2, "POS": C.Palette.POS, "NEG": C.Palette.NEG,
    "SERIES": list(C.SERIES),
}
_CURRENT = {"_name": "neutral"}


def _rgb(hexstr):
    h = hexstr.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _lum(rgb):
    """Relative luminance 0..1 of an RGBColor (perceptual weights)."""
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def list_themes():
    names = [os.path.splitext(f)[0] for f in os.listdir(THEMES_DIR) if f.endswith(".json")]
    return ["neutral"] + sorted(names)


def load_token(name):
    with open(os.path.join(THEMES_DIR, name + ".json"), encoding="utf-8") as f:
        return json.load(f)


def apply_theme(name):
    """Re-skin the component library in place. `name` is 'neutral' or a themes/<name>.json."""
    P = C.Palette
    if name == "neutral":
        P.INK, P.NAVY, P.ACCENT = _DEFAULTS["INK"], _DEFAULTS["NAVY"], _DEFAULTS["ACCENT"]
        P.ACCENT2, P.POS, P.NEG = _DEFAULTS["ACCENT2"], _DEFAULTS["POS"], _DEFAULTS["NEG"]
        C.SERIES[:] = list(_DEFAULTS["SERIES"])
        _CURRENT.clear(); _CURRENT["_name"] = "neutral"
        return _CURRENT

    tok = load_token(name)
    col = tok["colors"]
    accent = _rgb(col["accent"])
    primary = _rgb(col.get("primary", col["accent"]))
    ink = _rgb(col.get("ink", "#141826"))

    # ACCENT drives both thin highlights AND fills with WHITE text on them (before/after
    # headers, agenda chips, section bands). A too-light brand accent (EY yellow, Deloitte
    # lime, BCG bright green) makes white-on-accent illegible — so derive a FILL-SAFE accent
    # that white text reads on. Charts keep the firm's bright ramp via SERIES (below), and
    # firm_furniture covers/dividers read the raw bright token directly — so brand pop is kept.
    if _lum(accent) > 0.58:
        if _lum(primary) <= 0.5 and _dist(primary, accent) > 50:
            P.ACCENT = primary                      # BCG/Deloitte → dark brand green
        else:
            P.ACCENT = _darken(accent, 0.36)        # EY yellow → dark gold (white text reads)
    else:
        P.ACCENT = accent

    # NAVY = the structural dark (must differ from ACCENT). Use the brand primary when it's a
    # dark structural colour distinct from the accent; otherwise a dark neutral.
    if _lum(primary) < 0.42 and _dist(primary, P.ACCENT) > 45:
        P.NAVY = primary
    else:
        P.NAVY = ink if _lum(ink) < 0.22 else _rgb("#1F2733")
    if _dist(P.NAVY, P.ACCENT) < 45:                # never let structural == highlight
        P.NAVY = ink if _lum(ink) < 0.25 else _rgb("#101826")

    # INK = title near-black
    P.INK = _rgb(col.get("ink", "#141826"))

    # secondary highlight: an explicit secondary, else a mid chart-series colour
    cs = [_rgb(h) for h in col.get("chart_series", []) if isinstance(h, str) and h.startswith("#")]
    sec = col.get("accent_secondary") or col.get("accent2") or col.get("accent_mid")
    P.ACCENT2 = _rgb(sec) if isinstance(sec, str) and sec.startswith("#") else (cs[-2] if len(cs) > 2 else accent)

    # chart series: each token already ships a firm-tuned ramp; fall back to ACCENT+NAVY+greys
    if cs:
        C.SERIES[:] = cs
    else:
        C.SERIES[:] = [P.ACCENT, P.NAVY, P.GREY_400, P.GREY_600, P.ACCENT2, P.GREY_200]

    # RAG / waterfall pos-neg: adopt firm status colours when present, else keep defaults
    rag_pos = col.get("rag_green") or col.get("status_green") or col.get("pos")
    rag_neg = col.get("rag_red") or col.get("status_red") or col.get("neg")
    if isinstance(rag_pos, str) and rag_pos.startswith("#"):
        P.POS = _rgb(rag_pos)
    else:
        P.POS = _DEFAULTS["POS"]
    if isinstance(rag_neg, str) and rag_neg.startswith("#"):
        P.NEG = _rgb(rag_neg)
    else:
        P.NEG = _DEFAULTS["NEG"]

    _CURRENT.clear()
    _CURRENT.update(tok)
    _CURRENT["_name"] = name
    return _CURRENT


def _dist(a, b):
    return abs(a[0] - b[0]) + abs(a[1] - b[1]) + abs(a[2] - b[2])


def _darken(rgb, target_lum):
    """Scale a colour toward black until its luminance ~= target (keeps hue)."""
    cur = _lum(rgb)
    if cur <= target_lum or cur == 0:
        return rgb
    f = max(0.0, min(1.0, target_lum / cur))
    return RGBColor(int(rgb[0] * f), int(rgb[1] * f), int(rgb[2] * f))


def current():
    """The full active token dict (cover_spec, motifs, geometry, ...) for the furniture layer."""
    return _CURRENT


# Convenience: human firm names for display
FIRM_LABELS = {
    "neutral": "Neutral (라이브러리 기본)",
    "mckinsey": "McKinsey & Company",
    "bcg": "Boston Consulting Group",
    "bain": "Bain & Company",
    "deloitte": "Deloitte",
    "pwc": "PwC",
    "ey": "EY",
    "kpmg": "KPMG",
    "accenture": "Accenture",
}
