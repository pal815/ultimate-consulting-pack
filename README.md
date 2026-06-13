# Ultimate Consulting Pack

Partner-grade MBB/Big4 strategy decks with **authentic firm graphic design** — generated as
editable `.pptx`, themeable to 8 firms in one call, on Claude (opus 4.8) and Codex.

This pack fuses two assets:
- the **`consulting-deck` engine** — 147 python-pptx MBB components (charts, named frameworks,
  layouts) + action-title/Minto/MECE/SCQA discipline + a render-and-inspect visual-QA loop;
- the **`mbb_big4_reference_library`** — storyline grammar, phrasing, layout archetypes, and
  **pixel-measured firm design tokens** distilled from 30+ real MBB/Big4 decks.

## What you get
- **8 firm themes** (`themes/*.json`, pixel-measured): McKinsey, BCG, Bain, Deloitte, PwC, EY,
  KPMG, Accenture — plus `neutral`. `theme_engine.apply_theme("bcg")` re-skins all 147 components.
- **Firm-signature page furniture** (`firm_furniture.py`): covers, dividers, brand boards,
  agendas, closings reproducing each firm's graphic language (BCG black + green orb, EY spectrum
  blob + ㄱ-frame, PwC orange parallelograms, KPMG ring-of-light, Accenture liquid-glass, …).
  Glow motifs render as PIL gradient PNGs.
- **A 200-slide catalog** (`build/build_200.py`) — every theme, every component, worked examples.
- **A distilled reference library** (`reference/`) — CATALOG, storyline patterns, phrasing,
  slide archetypes, graphic-design system, per-firm graphic anatomy.

## Quick start
```bash
pip install -r requirements.txt           # python-pptx, Pillow, PyMuPDF
# install LibreOffice once for rendering:  winget install TheDocumentFoundation.LibreOffice
python build/build_200.py                  # -> build/ultimate_pack_200.pptx
python scripts/render_lo.py build/ultimate_pack_200.pptx --out build/render_200
```

Build your own themed deck:
```python
import os, sys
SKILL = os.environ.get("CLAUDE_PLUGIN_ROOT") or os.environ.get("UCP_ROOT") or "."
sys.path.insert(0, SKILL)
import components as C, theme_engine as TE, firm_furniture as F
from pptx import Presentation

prs = C.set_widescreen(Presentation())
tok = TE.apply_theme("mckinsey")          # every component now renders McKinsey cobalt/orange
F.cover(C.blank_slide(prs), tok, "AI 전략 실행 로드맵", subtitle="진단 → KPI → 로드맵 → 모니터링")
s = C.blank_slide(prs)
C.add_column_chart(s, C.MARGIN, C.Inches(2), C.Inches(8), C.Inches(4.3),
                   ["1Q","2Q","3Q","4Q"], [("프리미엄",[38,47,59,74]),("일반",[55,57,58,60])])
prs.save("my_deck.pptx")
```

## Install
- **Claude (plugin):** `/plugin marketplace add <repo>` → `/plugin install ultimate-consulting-pack@pal815-skills`
- **Codex:** `python sync_to_codex.py` mirrors the library into `~/.codex/skills/ultimate-consulting-pack`.

## The discipline (why decks come out partner-grade)
Action titles only · one slide = one message · deck = one SCQA argument · vertical logic = Q&A ·
MECE grouping · Ghost Deck Test before visuals · mandatory render-and-inspect QA loop.
See `SKILL.md` and `reference/`.

Firm fonts are proprietary and non-embeddable; per verified practice this pack substitutes
system fonts (Arial/Georgia/Noto) so decks render identically everywhere.
Client deck *content* (numbers, names) is never reused — only structure and graphic form.
