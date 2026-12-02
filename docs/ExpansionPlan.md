# Expansion Plan

Lean roadmap for `ExcelLightWeb`. Only the active phase is expanded into sprints; prior completed work is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Phase Overview

1. **Phase 1 — Conditional Formatting** *(Completed; [Features.md](Features.md) F37)*: Rule model, evaluator, formula/axis rewrites, in-cell grid rendering (fills, Data Bars, Color Scales, Icon Sets), `Home → Conditional Formatting` ribbon & dialogs, `.exlt` v1, and OOXML XLSX interchange.
2. **Phase 2 — Sparklines** *(Completed; [Features.md](Features.md) F38; Section 4)*: In-cell `Line`, `Column`, and `Win/Loss` sparklines, `Insert → Sparklines`, contextual `Sparkline` ribbon tab, `.exlt` v1, and OOXML `<x14:sparklineGroups>`.
3. **Phase 3 — Remaining Long-Tail Excel Functions** *(Planned; next phase)*: ~279 remaining Excel functions in 5 categorized waves (Extended Math & 365 Grouping, Engineering, Statistical Distributions/ETS, Extended Financial, Database/Regex/Lookup/Compatibility) verified against the Windows Excel COM oracle (`16.0.17932`).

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

## 4. Phase 2 Detailed Sprints: Sparklines

### Sprint 2.1 — Core Model, Data Evaluator, Structural Rewrites & `.exlt` v1 Persistence
- **Model (`src/core/sparkline.ts`, `src/core/workbook.ts`)**: Immutable `SparklineGroup[]` on `SheetDocument` (stable group ID, `type`: `'line' | 'column' | 'stacked'` [Win/Loss], `sparklines: SparklineItem[]` mapping single-cell `location` on the owning sheet to a 1D source data range `formula`, `displayEmptyCellsAs`: `'gap' | 'zero' | 'span'`, `displayHidden`, `rightToLeft`, marker flags `markers`/`high`/`low`/`first`/`last`/`negative`, `lineWeight`, series/marker/axis colors, `displayXAxis`, `dateAxis` + optional `dateAxisRange`, and vertical axis scaling `minAxisType`/`maxAxisType`: `'individual' | 'group' | 'custom'` with `manualMin`/`manualMax`).
- **Evaluator (`src/calculation/sparkline.ts`)**: Pure evaluation over cell values/cached formula & Python scalars (including cross-sheet ranges), respecting `displayHidden` (hidden rows/columns and filtered rows via `row-mask.ts`), `displayEmptyCellsAs`, Win/Loss sign normalization, date-axis serial X positioning, per-item vs. group-wide min/max bounds, and marker indices (`high`, `low`, `first`, `last`, `negative`), memoized per workbook generation/sheet.
- **Session commands, rewrites & persistence (`src/application/sparkline-commands.ts`, `src/core/formula-references.ts`, `src/persistence/native/`)**: Atomic create/update/edit-data/group/ungroup/clear commands with undo/redo (preserving Excel's rule that `Delete` clears cell values without deleting sparklines, while `Clear All` and explicit sparkline Clear remove them), relative data-range translation on copy/cut/paste/fill, location & range rewrites across row-col insert-delete/lane shifts/sort/sheet rename-copy-delete, and additive `.exlt` v1 round-trip with strict schema validation.
- **Verification**: Unit & integration tests covering all 3 sparkline types, empty/hidden handling, group/custom/date axes, structural/clipboard rewrites, and `.exlt` v1 persistence + `npm run check`.

### Sprint 2.2 — Grid Rendering, `Insert → Sparklines` & Create Sparklines Dialog
- **Canvas & accessible grid (`src/grid/sparkline-rendering.ts`, `src/grid/draw-worksheet.ts`, `src/grid/Worksheet.tsx`)**: Paint Line (polylines, `lineWeight`, gap/zero/span, square/circle markers with Excel color precedence), Column (zero-anchored bars), and Win/Loss (equal-height positive/negative bars) sparklines in the Section 2 layer slot (`gridlines → Sparkline/Icon/text → borders`) behind any cell text, with horizontal zero axis, `rightToLeft` flip, date-axis spacing, crisp DPR/zoom 10–400% scaling, subtle sibling group-selection outline, dark-theme & forced-colors contrast, and `aria-description` summaries.
- **Insert UI (`src/features/sparklines/InsertSparklinesRibbon.tsx`, `src/features/sparklines/CreateSparklinesDialog.tsx`, `src/features/shell/Ribbon.tsx`)**: Add Excel `Insert → Sparklines` group (`Line`, `Column`, `Win/Loss`) opening `CreateSparklinesDialog` with `Data Range` and `Location Range` `"..."` worksheet range pickers, auto-seeded selection, 1D/2D orientation pairing validation, and atomic commit.
- **Verification**: Update `tests/fixtures/parity/ribbon-order.json` & `tests/e2e/ribbon-parity.spec.ts`, add rendering unit tests and Playwright pixel/UI/forced-colors tests (`tests/e2e/sparklines.spec.ts`) for inserting and rendering all 3 types + `npm run check`.

### Sprint 2.3 — Contextual `Sparkline` Ribbon Tab, Edit/Axis/Hidden-Empty Dialogs & Context Menu
- **Contextual `Sparkline` ribbon (`src/features/sparklines/SparklineRibbon.tsx`, `src/features/shell/Ribbon.tsx`)**: Show contextual `Sparkline` tab whenever the active cell contains a sparkline (with per-group tab memory and prior-tab restoration on exit): `Sparkline` (`Edit Data` menu: Edit Group Location & Data, Edit Single Sparkline's Data, Hidden & Empty Cells), `Type` (`Line`, `Column`, `Win/Loss`), `Show` (2×3 marker checkboxes), `Style` (dark-adapted preset gallery, `Sparkline Color` + `Weight` submenu, `Marker Color` submenu), and `Group` (`Axis` menu: General/Date Axis Type, Plot Right-to-Left, Show Axis, Vertical Axis Min/Max Automatic/Same for All/Custom; `Group`, `Ungroup`, `Clear` Selected Sparklines / Selected Sparkline Groups).
- **Dialogs & context menu (`src/features/sparklines/SparklineDialogs.tsx`, `src/grid/Worksheet.tsx`)**: Implement `EditSparklineDataDialog` (group & single-cell modes with `"..."` pickers), `HiddenEmptyCellsDialog`, `SparklineAxisDialog` (Date Axis range picker and Custom Min/Max inputs), and the cell right-click `Sparklines` submenu.
- **Verification**: Keyboard/focus/axe checks, contextual-tab memory checks, and Playwright E2E journeys for editing data, switching types/styles/markers/axes, grouping/ungrouping, and clearing + `npm run check`.

### Sprint 2.4 — OOXML XLSX `<x14:sparklineGroups>` Interchange & Phase 2 Completion Gate
- **XLSX import/export (`src/persistence/xlsx/xlsx-sparklines.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-report.ts`)**: Parse and serialize worksheet `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups>` (all group attributes, `<x14:color*>` RGB/theme+tint colors via `xlsx-styles.ts`, optional `<xm:f>` date-axis formula, and `<x14:sparkline>` `<xm:f>`/`<xm:sqref>` items), coexisting cleanly with `<x14:conditionalFormattings>` in the same `<extLst>` and reporting only unsupported/malformed sparkline extensions in the reviewed loss report.
- **Phase 2 Completion Gate**: XLSX sparkline round-trip integration tests (including coexisting CF + Sparklines), `npm run check`, `npm run test:performance` (verify 10k-cell sheet with sparklines stays within the 100 ms p95 budget), `npm run test:e2e`, `npm run test:worksheet`, WebKit sparkline checks, and full doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
