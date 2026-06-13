---
description: Build a partner-grade, firm-branded consulting deck (storyline → theme → visuals → render → QA).
argument-hint: <topic/brief, optionally "in <firm> style", or path to source material>
---

Build a partner-grade consulting deck on: $ARGUMENTS

Follow the `ultimate-consulting-pack` skill exactly — do not skip steps. Resolve the skill root
`$SKILL` = `${CLAUDE_PLUGIN_ROOT}` (plugin) · `~/.codex/skills/ultimate-consulting-pack` (Codex) ·
the repo dir (in-repo). Read the library from `$SKILL`; write every generated file (build script,
storyline.json, .pptx, PNGs) into the current working directory.

1. **Storyline first.** Invoke the **deck-architect** subagent → action-title-only outline mapped to
   SCQA + `storyline.json`. Use `$SKILL/reference/library/storyline-patterns.md` and `phrasing-library.md`
   for the diagnose→KPI→roadmap grammar and Korean action-title forms. Show it to me; confirm it passes
   the **Ghost Deck Test** before any visuals.
2. **Pick the firm theme.** Default to the firm named in the brief, else ask (or `neutral`). The build
   script calls `theme_engine.apply_theme("<firm>")`; firm graphic anatomy is in `$SKILL/reference/firms/<firm>.md`.
3. **One hero visual per slide** from `$SKILL/reference/CATALOG.md` (defend it against the data shape).
   Open/break the deck with `firm_furniture` (`cover`/`divider`/`brand_board`/`agenda`/`closing`).
4. **Build** from `storyline.json`. Start with the portable bootstrap (resolve `$SKILL`, `sys.path.insert`,
   `import components as C, theme_engine as TE, firm_furniture as F`). Use `$SKILL/build/build_200.py` as the
   worked reference. Never fake MBB diagrams with text boxes.
5. **Render + QA (MANDATORY).** `python "$SKILL/scripts/render_lo.py" deck.pptx --out ./render`, then hand the
   PNGs to the **visual-qa** subagent ("Assume there are problems — find them"). Check layout AND logic
   (action-title test, dark-cover legibility). Complete ≥1 fix-and-verify cycle before declaring done.

Report back: the storyline, per-slide visual choices, the chosen firm theme, rendered images, the QA defect
list, and what you fixed.
