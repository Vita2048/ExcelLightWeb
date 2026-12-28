# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Embedded Pictures & Shared Floating Layer `F44`, Shapes, Lines, Arrows & Text Boxes `F45`, Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` `F46`, `Draw` Tab Freehand Ink & Annotation `F47`, Text to Columns `F48`, Cell Rich Text `F49`, Page Layout, Page Break Preview & Print/PDF, Worksheet & Workbook Protection, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, OOXML `xl/drawings/` + `xl/media/*` interchange, OOXML page-setup & protection round-trip, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Tiers 1–5 are complete. Tier 6 is scheduled in Sprints 6.1–6.5 below.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Completed; Sprints 3.1–3.4)*: Four sprints covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
4. **Tier 4 — Print & Protection** *(Completed; Sprints 4.1–4.5)*: Page Layout ribbon & Page Setup, Page Break Preview, Print Preview & browser Print/PDF, Cell/Sheet/Workbook Protection (`Review → Protect`), and OOXML page-setup & protection round-trip.
5. **Tier 5 — Interchange & Visual Completeness** *(Completed; Sprints 5.1–5.7)*: Allow Edit Ranges (`<protectedRanges>`), Formula & Spill-Range Defined Names, XLSX export parity for live Tables/Defined Names/2D Charts/PivotTables, CSV/TSV Import & Export (`F54`), True 3D Drawing Effects & Extrusion Rendering, and Workbook Themes & Live Re-Theming (`F55`).
6. **Tier 6 — PivotTable Interaction, Options & Layout Parity** *(Scheduled; Sprints 6.1–6.5)*: Direct caption editing (`rowHeaderCaption` / `colHeaderCaption`), outer `Values` ordering with a draggable `Σ Values` chip in `PivotTableFieldsPane`, Excel-style PivotTable context menu with submenus, the 6-tab PivotTable Options dialog (with only real, working browser-applicable controls including `Merge and center cells with labels`, omitting OLAP/non-applicable options and Classic grid-dragging), logical `Preserve cell formatting on update` (`preserveFormatting`), and PivotTable visual style polish.

### Permanently Out of Scope
- **VBA Macros (`.xlsm`), ActiveX & COM Add-ins** *(automation is covered by `=PY`)*.
- **Power Query / External DB & Web Connections**: `WEBSERVICE`, `STOCKHISTORY`, `RTD`, `CUBE*` (×7), `FIELDVALUE`, `COPILOT`, `TRANSLATE`, `DETECTLANGUAGE`, `CALL`, `REGISTER.ID`, `IMPORTCSV`, `IMPORTTEXT`, `IMAGE`.
- **Real-time cloud co-authoring / OneDrive AutoSave** *(browser-local, zero-backend architecture)*.
- **Remaining niche formula/parser edge cases**: trim-reference operator (`A1.:.E10`), 3D sheet references (`Sheet1:Sheet3!A1`), circular iterative calculation, and calendar-step `FORECAST.ETS` timelines.

## 2. Cross-Phase Invariants

1. **Pure Model Boundary (`src/core`, `src/application`)**: Zero React/DOM imports (`tsconfig.model.json`). Only session commands mutate authored workbook state.
2. **Focus, Accessibility & Dark-Only UI**: Dark-only shell with forced-colors support. Clicking ribbon tabs or non-dialog/non-input ribbon buttons keeps focus on the worksheet grid so arrow keys move the active cell caret, while preserving keyboard navigation inside the ribbon, dialogs, and editors.
3. **Derived Visuals & Layering**: Evaluated conditional formatting, Data Bars, Icon Sets, Sparklines, invalid validation circles, Formula Auditing arrows, and outline margins are derived visuals that never advance `authoredRevision` or add undo entries.
4. **Additive `.exlt` v1 & Reviewed XLSX**: New sheet/workbook fields remain optional on `.exlt` v1. Supported OOXML constructs round-trip cleanly; unsupported constructs report explicitly in the reviewed XLSX loss report.

## 3. Execution & Doc Protocol

- Implement **only** the requested sprint, keeping `main` releasable after every sprint.
- Update [ExpansionPlanStatus.md](ExpansionPlanStatus.md) every sprint with exact pass/fail/skipped counts.
- Update [Features.md](Features.md) on user-visible behavior changes; [Architecture.md](Architecture.md) only on contract/schema changes; [Development.md](Development.md) only on command/workflow changes; [Known-Issues.md](Known-Issues.md) when limitations change; [Deployment.md](Deployment.md)/[dependencies.md](dependencies.md) only on build/dependency changes.

## 4. Tier 6 Detailed Sprints: PivotTable Interaction, Options & Layout Parity

### Sprint 6.1 — Direct Caption Editing (`rowHeaderCaption` / `colHeaderCaption`) & Outer `Values` Ordering (`Σ Values` chip)
- **Model, Commands & Persistence (`src/core/pivot.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Additive optional `rowHeaderCaption?: string`, `colHeaderCaption?: string`, and `valuesPosition?: number` on `PivotTableDocument` with `.exlt` v1 and OOXML (`rowHeaderCaption`, `colHeaderCaption`, `<rowFields>`/`<colFields>` `<field x="-2"/>` ordering) import/export round-trip.
  - Undoable caption-update command and `valuesPosition` placement support across `evaluatePivotInternal`, overlays, and `GETPIVOTDATA`.
- **UI (`src/app/App.tsx`, `src/features/pivot/PivotTableFieldsPane.tsx`)**:
  - Allow direct cell / Formula Bar typing specifically on `"Row Labels"` / `"Column Labels"` banner cells, routing edits to the undoable caption-update command (other generated pivot cells remain protected).
  - Render a draggable `Σ Values` chip inside `Rows` / `Columns` in `PivotTableFieldsPane` when multiple value fields are present so users can move `Values` above or below axis fields (`pvt2` parity).
- **Verification**: Unit tests (`tests/unit/pivot-engine.test.ts`), command & XLSX round-trip tests (`tests/integration/pivot-commands.test.ts`, `tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 6.2 — Excel PivotTable Context Menu
- **UI & Commands (`src/app/App.tsx`, `src/grid/Worksheet.tsx`, `src/features/pivot/`)**:
  - Context-aware right-click menu on PivotTable cells matching Excel: `Copy`, `Format Cells...`, `Number Format...`, `Refresh`, `Sort` submenu (`Sort Smallest to Largest`, `Sort Largest to Smallest`, `More Sort Options...`), `Remove "<Field>"`, `Summarize Values By` submenu, `Show Values As` submenu, `Show Details`, `Value Field Settings...`, `PivotTable Options...`, and `Show/Hide Field List`.
  - Reuse existing pivot commands and dialogs, preserving dark-only styling, forced-colors contrast, keyboard navigation, and worksheet grid focus restoration.
- **Verification**: Playwright E2E additions in `tests/e2e/pivot-tables.spec.ts`, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 6.3 — 6-Tab PivotTable Options Dialog
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Add real, working browser-applicable options only (omitting OLAP What-If Analysis, OLAP tooltip properties, `Save source data with file`, `Retain items deleted from the data source`, and `Classic PivotTable layout` grid-dragging).
  - `Layout & Format`: `Merge and center cells with labels` (`mergeLabels` / OOXML `mergeItem`, managing pivot-owned merges on refresh), `When in compact form indent row labels` (`compactIndent`), `Display fields in report filter area` (`Down, Then Over` / `Over, Then Down`) + `Report filter fields per column`, `For error values show` checkbox + text (`errorCellText`), `For empty cells show` checkbox + text (`emptyCellText`), `Autofit column widths on update`.
  - `Totals & Filters`: `Show grand totals for rows`, `Show grand totals for columns`, `Use Custom Lists when sorting` (`useCustomLists`, wiring built-in calendar lists + `preferences.customSortLists`).
  - `Display`: `Show expand/collapse buttons`, `Show contextual tooltips`, `Display field captions and filter drop downs`, `Show the Values row` (`hideValuesRow`), `Display item labels when no fields are in the values area`, `Field List` sort radio (`Sort A to Z` / `Sort in data source order`).
  - `Printing`: `Print expand/collapse buttons when displayed on PivotTable`, `Repeat row labels on each printed page`, `Set print titles`.
  - `Data`: `Enable show details`, `Refresh data when opening the file`.
  - `Alt Text`: `Title` and `Description` (accessibility metadata + `.exlt`/`.xlsx` round-trip).
- **UI (`src/features/pivot/PivotDialogs.tsx`)**:
  - Upgrade `PivotOptionsDialog` to the 6-tab Excel layout with `PivotTable Name` at the top; verify dialog conventions in `tests/unit/dialog-consistency.test.ts`.
- **Verification**: Unit tests (`tests/unit/pivot-engine.test.ts`, `tests/unit/dialog-consistency.test.ts`), command & XLSX round-trip tests (`tests/integration/pivot-commands.test.ts`, `tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 6.4 — Preserve Cell Formatting on Update (`preserveFormatting`)
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Add `preserveFormatting?: boolean` (default `true`) and logical pivot-coordinate style overrides (keyed by cell role + row/column item path + `valueFieldId`, analogous to OOXML `<formats>` / `<pivotArea>`).
  - Replay matching overrides during `materializePivotDocument` when enabled (so manual fills/fonts/borders/alignments follow items across sort/expand/refresh) and reset manual overrides when unchecked.
  - Expose the `Preserve cell formatting on update` checkbox on `Layout & Format` in `PivotOptionsDialog` and round-trip in `.exlt` v1 and OOXML where supported.
- **Verification**: Unit & command tests covering sort/refresh/expand preservation and reset when unchecked, XLSX/`.exlt` round-trip tests, Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 6.5 — PivotTable Visual Style Polish & Tier 6 Completion Gate
- **Rendering & Engine (`src/calculation/pivot-engine.ts`, `src/grid/draw-worksheet.ts`, `src/grid/cell-overflow.ts`)**:
  - Refine `PivotStyleLight16` body borders (header bottom + Grand Total top borders instead of full body cell outlines) and dark-canvas overflow legibility (e.g. `Grand Total` header text).
  - Fix the 4 `pvtHideSubTotals` column-hierarchy layout bugs in `src/calculation/pivot-engine.ts`: (1) stop emitting empty parent-header-only columns when `subtotal: 'none'` on nested column fields (place `Apr`/`May`/`Jun` directly above their first child column without `#NULL!`), (2) omit duplicate row `Grand Total` rows when `pivot.rows` is empty (`valuesInRows: true`), (3) render clean `Values` / value field names in column A when `pivot.rows` is empty (without leading space/parentheses), and (4) apply canonical field casing from `itemOrder` across child groups (`Scone` instead of `SconE` in May).
- **Tier 6 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, Playwright E2E `tests/e2e/pivot-tables.spec.ts` + `tests/e2e/xlsx-files.spec.ts`, direct verification across all 10 PivotTable tabs in `PivotTables.xlsx`, and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
