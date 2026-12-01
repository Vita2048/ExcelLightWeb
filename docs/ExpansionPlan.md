# Expansion Plan

Lean roadmap for `ExcelLightWeb`. Only the active phase is expanded into sprints; prior completed work is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Phase Overview

1. **Phase 1 — Conditional Formatting** *(Active; Section 4)*: Rule model, evaluator, formula/axis rewrites, in-cell grid rendering (fills, Data Bars, Color Scales, Icon Sets), `Home → Conditional Formatting` ribbon & dialogs, `.exlt` v1, and OOXML XLSX interchange.
2. **Phase 2 — Sparklines** *(Planned; detail after Phase 1)*: In-cell `Line`, `Column`, and `Win/Loss` sparklines, `Insert → Sparklines`, contextual `Sparkline` ribbon tab, `.exlt` v1, and OOXML `<x14:sparklineGroups>`.
3. **Phase 3 — Remaining Long-Tail Excel Functions** *(Planned; detail after Phase 2)*: ~279 remaining Excel functions in 5 categorized waves (Extended Math & 365 Grouping, Engineering, Statistical Distributions/ETS, Extended Financial, Database/Regex/Lookup/Compatibility) verified against the Windows Excel COM oracle (`16.0.17932`).

### Permanent Formula Exclusions
`WEBSERVICE`, `STOCKHISTORY`, `RTD`, `CUBE*` (×7), `FIELDVALUE`, `PY` *(Python engine)*, `COPILOT`, `TRANSLATE`, `DETECTLANGUAGE`, `CALL`, `REGISTER.ID`, `IMPORTCSV`, `IMPORTTEXT`, `IMAGE`.

## 2. Cross-Phase Invariants

1. **Pure Model Boundary (`src/core`, `src/application`)**: Zero React/DOM imports (`tsconfig.model.json`). Only session commands mutate authored workbook state.
2. **Derived Visuals & Precedence**: Evaluated conditional formatting, Data Bars, Icon Sets, and Sparklines are derived visuals that never advance `authoredRevision` or add undo history. Cell painting layers cleanly in `src/grid/draw-worksheet.ts`: authored/table fill → CF fill/Color Scale → Data Bar → gridlines → Sparkline/Icon/text → borders.
3. **Additive `.exlt` v1 & Reviewed XLSX**: New sheet/workbook fields stay optional on `.exlt` v1. Supported OOXML parts round-trip; unsupported extensions/rules report explicitly in the reviewed XLSX loss report.
4. **Excel COM Oracle (`scripts/generate-excel-oracle.ps1`)**: Formula waves (and optional CF formula/aggregate spot checks) validate against checked-in `tests/fixtures/formulas/*.json` fixtures in Vitest without requiring Excel in CI.

## 3. Execution & Doc Protocol

- Implement **only** the requested sprint, keeping `main` releasable after every sprint.
- Update [ExpansionPlanStatus.md](ExpansionPlanStatus.md) every sprint with exact pass/fail/skipped counts.
- Update [Features.md](Features.md) on user-visible behavior changes; [Architecture.md](Architecture.md) only on contract/schema changes; [Development.md](Development.md) only on command/workflow changes; [Known-Issues.md](Known-Issues.md) when limitations change; [Deployment.md](Deployment.md)/[dependencies.md](dependencies.md) only on build/dependency changes.

## 4. Phase 1 Detailed Sprints: Conditional Formatting

### Sprint 1.1 — Core Model, Evaluator, Structural Rewrites & `.exlt` v1 Persistence
- **Model (`src/core/conditional-format.ts`, `src/core/workbook.ts`)**: Immutable `ConditionalFormatRule[]` on `SheetDocument` (stable ID, priority, `stopIfTrue`, multi-area `appliesTo`, rule kinds: `cellIs`, `text`, `dateOccurring`, `duplicateUnique`, `topBottom`, `aboveAverage`, `formula`, `colorScale`, `dataBar`, `iconSet`, plus `dxf` style override).
- **Evaluator (`src/calculation/conditional-format.ts`)**: Pure rule evaluation over cell values/formulas (including relative-to-anchor formula rules evaluated per target cell via `src/calculation/`), `stopIfTrue` short-circuiting, percentile/min-max/mid-point interpolation for 2/3-color scales and Data Bars (positive/negative axis), and Excel Icon Set thresholds (3/4/5 icons, `percent`/`percentile`/`number`/`formula`, `reverse`, `showIconOnly`).
- **Session commands, rewrites & persistence (`src/application/conditional-format-commands.ts`, `src/core/formula-references.ts`, `src/persistence/native/`)**: Atomic add/update/reorder/delete/clear commands with undo/redo, range & formula reference rewrites across copy/cut/fill/sort/row-col insert-delete/sheet rename-copy-delete, and additive `.exlt` v1 round-trip.
- **Verification**: Unit & integration tests for all rule kinds, formula relative anchors, priority/`stopIfTrue`, structural rewrites, and `.exlt` v1 persistence + `npm run check`.

### Sprint 1.2 — Grid Rendering & `Home → Conditional Formatting` Ribbon
- **Canvas & accessible grid (`src/grid/draw-worksheet.ts`, `src/grid/cell-appearance.ts`)**: Paint CF fills/Color Scales, solid/gradient Data Bars (with negative bars & zero axis), Icon Sets (with text padding & `showIconOnly`), and CF font/border overrides with dark-theme & forced-colors contrast; expose effective style/icon summary cleanly.
- **Ribbon UI (`src/features/formatting/ConditionalFormattingRibbon.tsx`, `src/features/shell/Ribbon.tsx`)**: Excel `Home → Styles → Conditional Formatting` menu (`Highlight Cells Rules`, `Top/Bottom Rules`, `Data Bars`, `Color Scales`, `Icon Sets`, `New Rule…`, `Clear Rules` from Selected Cells/Entire Sheet/This Table/This PivotTable, `Manage Rules…`) plus quick threshold sub-dialogs (`Greater Than…`, `Between…`, `Top 10 Items…`, etc.) with live preview.
- **Verification**: `tests/fixtures/parity/ribbon-order.json` & `tests/e2e/ribbon-parity.spec.ts`, Playwright pixel/UI checks for bars/scales/icons/forced-colors, and `npm run check`.

### Sprint 1.3 — `Manage Rules` & `New/Edit Formatting Rule` Dialogs
- **Manage Rules (`src/features/formatting/ManageRulesDialog.tsx`)**: Scope dropdown (`Current Selection`, `This Worksheet`, other sheets), ordered rule list with preview swatch, `Applies to` range picker (`...`), `Stop If True` toggle, Move Up/Down priority buttons, `New Rule…`, `Edit Rule…`, `Delete Rule`, and `OK` / `Apply` / `Cancel` in one atomic transaction.
- **New/Edit Formatting Rule (`src/features/formatting/EditRuleDialog.tsx`)**: All 6 Excel rule types (2/3-Color Scale, Data Bar, Icon Set, Format only cells that contain, Top/Bottom, Above/Below Average, Unique/Duplicate, Use a formula with range picker) plus `Format…` launching `FormatCellsDialog` in `dxf` mode.
- **Verification**: Keyboard/focus/axe checks and Playwright E2E journeys creating, reordering, editing, and deleting rules across all rule types + `npm run check`.

### Sprint 1.4 — OOXML XLSX Interchange & Phase 1 Completion Gate
- **XLSX import/export (`src/persistence/xlsx/`)**: Parse and serialize `<conditionalFormatting>`, `<dxfs>`, and `<x14:conditionalFormattings>` (`dataBar` negative/axis, modern `iconSet`s) cleanly, updating reviewed loss reporting to omit only unsupported extension flags rather than all conditional formatting.
- **Phase 1 Completion Gate**: XLSX round-trip integration tests, `npm run check`, `npm run test:performance` (verify 10k-cell sheet with CF rules stays within budget), `npm run test:e2e`, `npm run test:worksheet`, and full doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
