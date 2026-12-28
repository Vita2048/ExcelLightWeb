# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Embedded Pictures & Shared Floating Layer `F44`, Shapes, Lines, Arrows & Text Boxes `F45`, Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` `F46`, `Draw` Tab Freehand Ink & Annotation `F47`, Text to Columns `F48`, Cell Rich Text `F49`, Page Layout, Page Break Preview & Print/PDF, Worksheet & Workbook Protection, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, OOXML `xl/drawings/` + `xl/media/*` interchange, OOXML page-setup & protection round-trip, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Tiers 1–6 are complete. Tier 7 is scheduled in Sprints 7.1–7.5 below.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Completed; Sprints 3.1–3.4)*: Four sprints covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
4. **Tier 4 — Print & Protection** *(Completed; Sprints 4.1–4.5)*: Page Layout ribbon & Page Setup, Page Break Preview, Print Preview & browser Print/PDF, Cell/Sheet/Workbook Protection (`Review → Protect`), and OOXML page-setup & protection round-trip.
5. **Tier 5 — Interchange & Visual Completeness** *(Completed; Sprints 5.1–5.7)*: Allow Edit Ranges (`<protectedRanges>`), Formula & Spill-Range Defined Names, XLSX export parity for live Tables/Defined Names/2D Charts/PivotTables, CSV/TSV Import & Export (`F54`), True 3D Drawing Effects & Extrusion Rendering, and Workbook Themes & Live Re-Theming (`F55`).
6. **Tier 6 — PivotTable Interaction, Options & Layout Parity** *(Completed; Sprints 6.1–6.5)*: Direct caption editing (`rowHeaderCaption` / `colHeaderCaption`), outer `Values` ordering with a draggable `Σ Values` chip in `PivotTableFieldsPane`, Excel-style PivotTable context menu with submenus & `Sort By Value` dialog, the 6-tab PivotTable Options dialog (with `Merge and center cells with labels`, fixed tab height, and per-worksheet name uniqueness), logical `Preserve cell formatting on update` (`preserveFormatting`), `PivotStyleLight16` border polish, dark-canvas overflow legibility, and `pvtHideSubTotals` column-hierarchy layout fixes.
7. **Tier 7 — Advanced PivotTable Analytics, Slicers & Consolidation** *(Scheduled; Sprints 7.1–7.5)*: `<autoSortScope>` value-sort import & Label/Value/Top-N Pivot filters, PivotTable Calculated Fields (`<cacheField formula="...">`), Date & Numeric Field Grouping (`<fieldGroup><rangePr>`), floating interactive PivotTable Slicers (`xl/slicers/` + `xl/slicerCaches/`), and Multiple Consolidation Ranges (`<cacheSource type="consolidation">`).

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

## 4. Tier 7 Detailed Sprints: Advanced PivotTable Analytics, Slicers & Consolidation

### Sprint 7.1 — Value-Sort Import (`<autoSortScope>`) & Label/Value/Top-N Pivot Filters
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Map OOXML `<autoSortScope>` (`<reference field="4294967294"><x v="..."/></reference>`) into `PivotSortRule.byValueFieldId` on import and emit `<autoSortScope>` on export (`Basic Pivot 1` `F3:G53`, `Basic Pivot 2` `A2:B8`, `Ex 1 Pivot` `A2:D52`).
  - Add additive optional `labelFilter` / `valueFilter` (including `topN` count/percent/sum with `top`/`bottom`, comparison operators, and `valueFieldId`) on `PivotAxisField`, evaluated in `buildAxisTree` after `summarizeBucket`.
  - Round-trip in `.exlt` v1 and OOXML `<filters><filter type="count|..."><autoFilter><filterColumn><top10 .../></filterColumn></autoFilter></filter></filters>`.
- **UI (`src/features/pivot/PivotFilterDropdown.tsx`, `src/features/pivot/PivotContextMenu.tsx`)**:
  - Expose `Label Filters` / `Value Filters` / `Top 10...` submenus in the in-sheet filter dropdown and context menu with undoable commands.
- **Verification**: Unit tests (`tests/unit/pivot-engine.test.ts`), command & XLSX round-trip tests (`tests/integration/pivot-commands.test.ts`, `tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 7.2 — PivotTable Calculated Fields (`<cacheField formula="...">`)
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Add additive optional `calculatedFields?: readonly PivotCalculatedField[]` (`name`, `formula`) on `PivotTableDocument`.
  - Evaluate calculated field expressions (e.g. `Profit/Sales`) over aggregated bucket sums using the native formula parser/evaluator (never `eval`) and expose them as selectable value fields (`Ex 1 Pivot` `Sum of Profit%`).
  - Round-trip `<cacheField formula="..." databaseField="0"/>` in OOXML and `.exlt` v1.
- **UI (`src/features/pivot/PivotDialogs.tsx`, `src/features/pivot/PivotAnalyzeRibbon.tsx`)**:
  - Add `PivotTable Analyze → Fields, Items, & Sets → Calculated Field...` modal (`ModalDialog` + `DialogActions`, registered in `tests/unit/dialog-consistency.test.ts`) to create, edit, and delete calculated fields.
- **Verification**: Unit tests (`tests/unit/pivot-engine.test.ts`), command & XLSX round-trip tests (`tests/integration/pivot-commands.test.ts`, `tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 7.3 — Date & Numeric Field Grouping (`<fieldGroup><rangePr>`)
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/application/pivot-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Add additive optional `fieldGroups?: readonly PivotFieldGroup[]` (`baseField`, `groupBy` for `years`/`quarters`/`months`/`days`/numeric buckets, optional `start`/`end`/`step`, synthesized field names) on `PivotTableDocument`.
  - Synthesize virtual grouped columns during `extractPivotRecords` so `Ex 1 Pivot 2` renders the compact `Years` (`2020`–`2022`) + `Months` (`Jan`–`Dec`) outline (`A3:C21`) instead of 248 individual date rows.
  - Round-trip `<fieldGroup><rangePr .../></fieldGroup>` in OOXML and `.exlt` v1.
- **UI (`src/features/pivot/PivotDialogs.tsx`, `src/features/pivot/PivotContextMenu.tsx`, `src/features/pivot/PivotAnalyzeRibbon.tsx`)**:
  - Add `Group...` dialog (`ModalDialog` + `DialogActions`, registered in `tests/unit/dialog-consistency.test.ts`) and `Ungroup` actions in the PivotTable context menu and ribbon.
- **Verification**: Unit tests (`tests/unit/pivot-engine.test.ts`), command & XLSX round-trip tests (`tests/integration/pivot-commands.test.ts`, `tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 7.4 — Native PivotTable Slicers (`xl/slicers/` & `xl/slicerCaches/`)
- **Model, Commands & Persistence (`src/core/slicer.ts`, `src/application/slicer-commands.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Add `SlicerDocument` on `WorkbookDocument` (`id`, `name`, `caption`, `sheetId`, `fieldName`, `pivotIds`, anchor position/size, `columns`, `selectedItems` / hidden items, style) persisted in `.exlt` v1.
  - Sync slicer selections directly to connected PivotTables' `hiddenItems` (`Report Connections...`) with atomic Undo/Redo.
  - Import and export OOXML `xl/slicerCaches/slicerCache*.xml`, `xl/slicers/slicer*.xml`, and `<xdr:graphicFrame>` anchors in `xl/drawings/drawing*.xml`, clearing the `drawings` warning on `Ex 1 Pivot 2`.
- **UI (`src/features/pivot/SlicerOverlay.tsx`, `src/features/pivot/SlicerDialogs.tsx`, `src/features/pivot/SlicerRibbon.tsx`)**:
  - Interactive dark/forced-colors floating slicer panel (single click, `Ctrl`-multi-select, Clear Filter, drag move, 8-edge resize).
  - `Insert Slicer` dialog (from `Insert → Filters` and `PivotTable Analyze → Filter`), contextual `Slicer` ribbon tab, and `Report Connections...` dialog (both registered in `tests/unit/dialog-consistency.test.ts`).
- **Verification**: Unit/command tests, XLSX round-trip tests, Playwright E2E (`tests/e2e/pivot-tables.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 7.5 — Multiple Consolidation Ranges & Tier 7 Completion Gate
- **Model, Engine & Persistence (`src/core/pivot.ts`, `src/calculation/pivot-engine.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-pivots.ts`)**:
  - Extend `PivotSource` with `kind: 'consolidation'` (`rangeSets` referencing multi-sheet areas + optional `pageItem` labels).
  - Unpivot consolidation ranges into `(Row, Column, Value, Page1)` records inside `extractPivotRecords` so `FAQ` (`PivotTable7`) evaluates live across `East`/`North`/`South`/`West`.
  - Round-trip `<cacheSource type="consolidation">` in OOXML and `.exlt` v1, clearing the `pivots` warning on `Basic-Pivot-Table-In-Excel.xlsx`.
- **Tier 7 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, Playwright E2E `tests/e2e/pivot-tables.spec.ts` + `tests/e2e/xlsx-files.spec.ts`, direct verification of `Basic-Pivot-Table-In-Excel.xlsx` (**0 `pivots` and 0 `drawings` warnings**, all 9 PivotTables live and matching Excel structure), and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
