---
name: ultimate-consulting-pack
description: >-
  Generate MBB/Big4 partner-grade strategy decks with authentic FIRM GRAPHIC DESIGN, not
  just prose-and-boxes. Ships 8 pixel-measured firm themes (McKinsey, BCG, Bain, Deloitte,
  PwC, EY, KPMG, Accenture) that re-skin a 147-component MBB chart/framework library in one
  call, firm-signature page furniture (covers, dividers, brand boards), a 200-slide design
  catalog, and a distilled MBB/Big4 reference library (storyline grammar, phrasing, layout
  archetypes, graphic-design tokens). Enforces action titles, Minto Pyramid, MECE, SCQA and a
  render-and-inspect visual-QA loop. Use when the user wants a consulting deck, a
  McKinsey/BCG/Bain/Deloitte/PwC/EY/KPMG/Accenture-styled presentation, a board/executive
  readout, a branded slide template, or wants existing slides upgraded to partner quality.
---

# Ultimate Consulting Pack

Partner-grade strategy slides at the standard of a 15-year+ MBB/Big4 partner — with each
firm's **authentic graphic-design language**, not a generic deck recolored. Two things make a
deck partner-grade: **logic discipline** (action titles, Minto, MECE, SCQA) and **ruthless
visual craft** (firm palette, typography, signature page furniture, data-ink charts). This
skill enforces both. Prose paragraphs and decorative boxes are failures.

This pack = the `consulting-deck` engine (147 python-pptx components + visual-QA loop) **+**
the `mbb_big4_reference_library` (storyline grammar, phrasing, layout archetypes, and
**pixel-measured firm design tokens**) fused into one self-contained, theme-able skill that
runs identically on Claude (opus 4.8) and Codex.

## The 5 absolute rules (non-negotiable)
1. **Action titles only.** Every title is a complete sentence stating the so-what.
   ✗ "Q3 매출 분석"  ✓ "프리미엄 세그먼트가 전체 성장의 70%를 견인한다". "and/그리고" → split.
2. **One slide = one message.** Lead with the governing thought (top-down).
3. **Deck = one argument (SCQA).** Situation → Complication → Question → Answer.
4. **Vertical logic = Q&A.** Title is the claim; the body proves it.
5. **MECE grouping.** 2–4 groups, name the cut dimension, no box without a job.

**Ghost Deck Test** (gate before rendering): read ONLY the action titles top-to-bottom — they
must tell the whole story alone. Fix the storyline before touching visuals.

## What's in the pack
- **`theme_engine.py`** — `apply_theme(firm)` re-skins all 147 components to a firm palette in
  one call (in-place token mutation; zero edits to components). `list_themes()`, `current()`.
- **`themes/<firm>.json`** — 8 pixel-measured firm design tokens (colors with role + evidence,
  typography ladder, geometry, cover/divider spec, motifs, chart rules, pptx recipes) + neutral.
- **`firm_furniture.py`** — firm-signature graphic pages: `cover`, `divider`, `brand_board`,
  `agenda`, `closing`. Glow motifs (EY spectrum blob, BCG particle orb, KPMG ring-of-light,
  Accenture liquid-glass) render as PIL gradient PNGs for fidelity flat autoshapes can't reach.
- **`components/`** — the 147-component MBB library (charts, named frameworks, layouts) + theme
  tokens. Re-skins from `apply_theme`. Catalog & routing in `reference/CATALOG.md`.
- **`reference/`** — `CATALOG.md`, `action-titles.md`, `pyramid-rules.md`, `storyline.schema.json`;
  `firms/<firm>.md` (per-firm graphic anatomy); `library/` (distilled MBB/Big4 reference:
  storyline-patterns, phrasing-library, slide-archetypes, graphic-design-system, design-spec-research).
- **`build/build_200.py`** — the 200-slide catalog (intro → 8 brand boards → cover & divider
  galleries → page furniture → worked SCQA mini-deck → 147-component showcase in 7 firm-themed
  buckets → closing). A worked reference for every asset.
- **`scripts/render_lo.py`** — session-independent renderer (LibreOffice → PDF → PyMuPDF → PNG).

## The 8 firm themes (apply_theme name → signature)
| name | 주조/액센트 | 시그니처 그래픽 |
|---|---|---|
| `mckinsey` | 코발트 #0064BC / 오렌지 #F17E00 | 근흑 세리프 표지 + 페일블루 밴드; 수치내장 액션타이틀; 차트당 오렌지 갭화살표 1개 |
| `bcg` | 그린 #007C53 / 브라이트 #21C463 | 블랙 표지 + 그린 파티클 오브; 33/67 하프스플릿; 헤드라인 2–4단어만 그린 |
| `bain` | 레드 #CF2A1E | 화이트 절제 + 단일 레드 + 그레이스케일 차트; 레드 원형화살표 라운델 |
| `deloitte` | 그린 #046A38 / 라임 #86BE41 | 'Deloitte.' 그린닷; 다크 미니멀 표지; 다크그린 헤더밴드+라임 탑룰 |
| `pwc` | 오렌지 #FC5107 | 떠있는 오렌지 평행사변형(dynamic mark); 거대 로마숫자 디바이더; 단일 액센트 |
| `ey` | 옐로 #FFE600 | 블랙 캔버스 + 스펙트럼 그라데이션 블롭; 노란 ㄱ자 프레임 |
| `kpmg` | 블루 #00338D / 퍼플 #510DBB | 다크네이비 발광 링/파이버버스트; 컨덴스드 백색 타이틀; 도넛 게이지 |
| `accenture` | 퍼플 #A100FF | 흑/백 극단 + 퍼플 리퀴드글래스 3D; '>' 마크; 거대 챕터번호 |

> Firm fonts are proprietary/non-embeddable (BCG Henderson Sans, McKinsey Bower/Sans …). Per
> verified practice firms substitute system fonts in shared templates — this pack uses
> Arial/Georgia/Noto so decks render identically everywhere. See `reference/library/design-spec-research.md`.

## Paths & portability (resolve BEFORE running)
`$SKILL` = the skill root: `${CLAUDE_PLUGIN_ROOT}` (Claude plugin) · `~/.codex/skills/ultimate-consulting-pack`
(Codex) · the repo dir (dev). **Read** the library from `$SKILL`; **write** generated artifacts
(build script, `storyline.json`, `.pptx`, PNG renders) into the user's **cwd** — never into `$SKILL`.
Every build script starts with:
```python
import os, sys
SKILL = (os.environ.get("CLAUDE_PLUGIN_ROOT")
         or os.environ.get("UCP_ROOT")
         or os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, SKILL)
import components as C, theme_engine as TE, firm_furniture as F
```

## Workflow (in order)
1. **Architect the storyline first** — `deck-architect` subagent. Action-title-only outline mapped
   to SCQA; run the Ghost Deck Test; emit `storyline.json` (schema at `$SKILL/reference/storyline.schema.json`).
   Use `reference/library/storyline-patterns.md` (진단→KPI→로드맵 4단계 문법) and `phrasing-library.md`
   for Korean action-title grammar. **No visuals this pass.**
2. **Polish the phrasing** — `phrasing-polish` subagent. Refine the storyline's TEXT (titles, evidence,
   callouts, S/C/Q/A) into partner-grade consulting Korean per `$SKILL/reference/phrasing-library.md`
   (topic labels → so-what sentences; hedges & AI-tells stripped; recommendations grounded) **without
   changing any number, name, quote, or causal link**. Edit `storyline.json` in place. This is the
   *writing* pass that complements the *visual* one in step 6.
3. **Pick the firm theme.** `TE.apply_theme("<firm>")`. The whole library adopts the palette. Match
   the client/brand, or default to `neutral`. Firm graphic anatomy is in `reference/firms/<firm>.md`.
4. **Select ONE hero visual per slide** — `reference/CATALOG.md` (data-shape → component). Complex MBB
   diagrams come from `components/`; never approximate with text boxes. Open/break with `firm_furniture`
   (`cover`/`divider`/`brand_board`/`agenda`/`closing`).
5. **Build the .pptx** from `storyline.json`: iterate `slides[]`, route each by `data_shape`/`component_hint`.
   See `build/build_200.py` as a worked reference for theming + furniture + component calls.
6. **Visual-QA loop — MANDATORY.** Render with `python "$SKILL/scripts/render_lo.py" deck.pptx --out ./render`
   then hand PNGs to a FRESH `visual-qa` subagent: "Assume there are problems — find them." Check
   **layout** (overlap, overflow, alignment, contrast, dark-ground legibility, stray placeholders) and
   **logic + phrasing** (action-title test, titles-only story, any draft/AI-flavored sentence). At least
   one fix-and-verify cycle before done.

## Pipeline notes
- Native `.pptx` (editable, client-shareable) is the default — `components/` + `firm_furniture`.
- Dark-canvas firm covers/dividers (KPMG/Accenture/EY/BCG/Deloitte) are drawn by `firm_furniture`,
  which handles white text + PIL glow heroes; the 147 content components stay on white ground (the
  firm accent/series still applies) for legibility — that's intentional, not a bug.
- Rendering uses LibreOffice headless (PowerPoint COM fails in non-interactive agent shells).
  `requirements.txt` lists python-pptx + Pillow + PyMuPDF; LibreOffice must be installed once.

## Failure modes (reject in QA)
- Descriptive/topic titles instead of action titles — the #1 regression.
- Prose paragraphs / decorative boxes carrying no logic.
- Two messages on one slide ("and/그리고" in the title).
- A chart chosen for looks, not because the data shape demands it.
- Draft/AI-flavored phrasing — hedging ("~인 것으로 보인다"), 번역투 ("~을 통해 ~화하다"), empty
  adjectives, uniform robotic rhythm, meta narration — instead of dry partner register (step 2).
- White text on a white-ground component, or unreadable text on a dark firm cover.
- Declaring done without a render-and-inspect pass.
