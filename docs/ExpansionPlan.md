# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Tiers 1–8 are complete — including What-If Data Tables (`F56`), Goal Seek (`F57`), Scenario Manager Core (`F58`), Scenario Merge & Reports (`F59`), calendar-step `FORECAST.ETS*` timelines with detrended seasonality detection, and Forecast Sheet (`F60`) — and are documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Tiers 1–8 are complete. Tier 9 (3D Charts — Option A) is scheduled in Sprints 9.1–9.2, followed by Tier 10 (Background Formula Error Checking) in Sprints 10.1–10.2 below.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Completed; Sprints 3.1–3.4)*: Four sprints covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
4. **Tier 4 — Print & Protection** *(Completed; Sprints 4.1–4.5)*: Page Layout ribbon & Page Setup, Page Break Preview, Print Preview & browser Print/PDF, Cell/Sheet/Workbook Protection (`Review → Protect`), and OOXML page-setup & protection round-trip.
5. **Tier 5 — Interchange & Visual Completeness** *(Completed; Sprints 5.1–5.7)*: Allow Edit Ranges (`<protectedRanges>`), Formula & Spill-Range Defined Names, XLSX export parity for live Tables/Defined Names/2D Charts/PivotTables, CSV/TSV Import & Export (`F54`), True 3D Drawing Effects & Extrusion Rendering, and Workbook Themes & Live Re-Theming (`F55`).
6. **Tier 6 — PivotTable Interaction, Options & Layout Parity** *(Completed; Sprints 6.1–6.5)*: Direct caption editing (`rowHeaderCaption` / `colHeaderCaption`), outer `Values` ordering with a draggable `Σ Values` chip in `PivotTableFieldsPane`, Excel-style PivotTable context menu with submenus & `Sort By Value` dialog, the 6-tab PivotTable Options dialog (with `Merge and center cells with labels`, fixed tab height, and per-worksheet name uniqueness), logical `Preserve cell formatting on update` (`preserveFormatting`), `PivotStyleLight16` border polish, dark-canvas overflow legibility, and `pvtHideSubTotals` column-hierarchy layout fixes.
7. **Tier 7 — Advanced PivotTable Analytics, Slicers & Consolidation** *(Completed; Sprints 7.1–7.5)*: `<autoSortScope>` value-sort import & Label/Value/Top-N Pivot filters, PivotTable Calculated Fields (`<cacheField formula="...">`), Date & Numeric Field Grouping (`<fieldGroup><rangePr>`), floating interactive PivotTable Slicers (`xl/slicers/` + `xl/slicerCaches/`), and Multiple Consolidation Ranges (`<cacheSource type="consolidation">`).
8. **Tier 8 — What-If Analysis & Forecasting** *(Completed; Sprints 8.1–8.6)*: Full `Data → Forecast` group — live What-If Data Tables (`{=TABLE(row,col)}` / `<f t="dataTable">` import/export, `Automatic Except for Data Tables` mode), Goal Seek (steppable solver + status dialog), Scenario Manager Core & Merge/Reports (`<scenarios>` round-trip, local `.xlsx`/`.exlt` merge, Excel AutoFormat `Scenario Summary`, `Scenario PivotTable report`), calendar-step `FORECAST.ETS*` timelines (`38/38` Excel COM oracle cases), and Forecast Sheet (`Create Forecast Worksheet` dialog + live formulas + linked chart).
9. **Tier 9 — 3D Charts (Option A — SVG Projection & OOXML Round-Trip)** *(Scheduled; Sprints 9.1–9.2)*: Renderer-agnostic 3D chart model & `view3D` / `<c:serAx>` OOXML round-trip (`pie3D`, `column3D`, `bar3D`, `line3D`, `area3D` families), zero-dependency SVG orthographic/oblique projection with painter's-algorithm depth sorting, face shading, floor/walls & Z-axis labels, Insert Chart / Format Pane 3D Rotation controls, and print/PDF vector parity. Designed so Option B (lazy-loaded Three.js/WebGL) can plug in later without rewriting model or OOXML code.
10. **Tier 10 — Background Formula Error Checking & Diagnostics** *(Scheduled; Sprints 10.1–10.2)*: Full Excel parity for green corner-triangle background error checking (`EvaluateToError`, `NumberAsText`, `TextDate`, `InconsistentFormula`, `InconsistentListFormula`, `OmittedCells`, `UnlockedFormulaCells`, `EmptyCellReferences`, `ListDataValidation`), viewport-scoped derived evaluation, per-rule `File → Options` toggles, one-click quick fixes in `CellErrorMenu` / `ErrorCheckingDialog`, Excel 16.0 COM `Range.Errors` oracle verification, and OOXML `<ignoredErrors>` round-trip.

### Permanently Out of Scope
- **VBA Macros (`.xlsm`), ActiveX & COM Add-ins** *(automation is covered by `=PY`)*.
- **Power Query / External DB & Web Connections**: `WEBSERVICE`, `STOCKHISTORY`, `RTD`, `CUBE*` (×7), `FIELDVALUE`, `COPILOT`, `TRANSLATE`, `DETECTLANGUAGE`, `CALL`, `REGISTER.ID`, `IMPORTCSV`, `IMPORTTEXT`, `IMAGE`.
- **Real-time cloud co-authoring / OneDrive AutoSave** *(browser-local, zero-backend architecture)*.
- **Remaining niche formula/parser edge cases**: trim-reference operator (`A1.:.E10`), 3D sheet references (`Sheet1:Sheet3!A1`), and circular iterative calculation.

## 2. Cross-Phase Invariants

1. **Pure Model Boundary (`src/core`, `src/application`)**: Zero React/DOM imports (`tsconfig.model.json`). Only session commands mutate authored workbook state.
2. **Focus, Accessibility & Dark-Only UI**: Dark-only shell with forced-colors support. Clicking ribbon tabs or non-dialog/non-input ribbon buttons keeps focus on the worksheet grid so arrow keys move the active cell caret, while preserving keyboard navigation inside the ribbon, dialogs, and editors.
3. **Derived Visuals & Layering**: Evaluated conditional formatting, Data Bars, Icon Sets, Sparklines, invalid validation circles, Formula Auditing arrows, outline margins, and background error-checking triangles are derived visuals that never advance `authoredRevision` or add undo entries.
4. **Additive `.exlt` v1 & Reviewed XLSX**: New sheet/workbook fields remain optional on `.exlt` v1. Supported OOXML constructs round-trip cleanly; unsupported constructs report explicitly in the reviewed XLSX loss report.

## 3. Execution & Doc Protocol

- Implement **only** the requested sprint, keeping `main` releasable after every sprint.
- Update [ExpansionPlanStatus.md](ExpansionPlanStatus.md) every sprint with exact pass/fail/skipped counts.
- Update [Features.md](Features.md) on user-visible behavior changes; [Architecture.md](Architecture.md) only on contract/schema changes; [Development.md](Development.md) only on command/workflow changes; [Known-Issues.md](Known-Issues.md) when limitations change; [Deployment.md](Deployment.md)/[dependencies.md](dependencies.md) only on build/dependency changes.

## 4. Tier 9 Detailed Sprints: 3D Charts (Option A — Pure SVG Projection)

Tier 9 adds 3D chart parity for `pie3D`, `column3D` / `bar3D` (clustered, stacked, 100% stacked), `line3D`, and `area3D` (standard, stacked, 100% stacked) using pure SVG projection (**Option A** — zero new dependencies, instant load, crisp vector printing). The model, OOXML, and UI stay strictly renderer-agnostic so **Option B** (lazy-loaded Three.js/WebGL) can later be plugged in behind the same `ChartCanvasProps` contract without rewriting model or persistence code.

### Sprint 9.1 — 3D Chart Model, OOXML Import/Export & SVG Projection Engine
- **Model & Persistence (`src/core/chart.ts`, `src/core/workbook-validation.ts`, `src/persistence/native/native-package.ts`)**:
  - Add additive 3D chart types: `pie3D`, `column3D`, `stackedColumn3D`, `stackedColumn100_3D`, `bar3D`, `stackedBar3D`, `stackedBar100_3D`, `line3D`, `area3D`, `stackedArea3D`, `stackedArea100_3D`.
  - Add optional `view3D?: Chart3DView` (`rotX`, `rotY`, `perspective`, `depthPercent`, `rAngAx`, `hPercent`) and optional Z-axis (`seriesAxis` / `<c:serAx>`) settings on `ChartDocument`.
- **OOXML Round-Trip (`src/persistence/xlsx/xlsx-charts.ts`)**:
  - Import and export `<c:pie3DChart>`, `<c:bar3DChart>`, `<c:line3DChart>`, `<c:area3DChart>`, `<c:view3D>`, `<c:floor>`, `<c:sideWall>`, `<c:backWall>`, and `<c:serAx>`.
  - Keep unsupported 3D constructs (e.g., `surface3DChart`) explicitly reported in the reviewed XLSX loss report.
- **SVG Projection Engine (`src/charts/layout/projection-3d.ts`, `src/charts/layout/advanced-layout.ts`, `src/features/charts/ChartCanvas.tsx`)**:
  - Pure orthographic/oblique projection helper (zero React/DOM imports in `src/charts/`).
  - Painter's-algorithm back-to-front sorting, directional face shading (top/side/front/back), 3D floor/side/back walls, Z-axis ticks/labels, extruded 3D pie wedges, and extruded 3D columns/bars/line ribbons/area bands.
- **Verification**:
  - Unit tests (`tests/unit/charts-3d.test.ts`): projection math, depth-sort ordering, shading factors, and Z-axis layout across all 3D chart families.
  - Integration tests (`tests/integration/xlsx-charts-3d.test.ts`): full round-trip of `<c:pie3DChart>`, `<c:bar3DChart>`, `<c:line3DChart>`, `<c:area3DChart>`, `<c:view3D>`, and `<c:serAx>`.
  - Tier A Excel COM corpus audit (`node scripts/audit-xlsx-corpus.mjs`): `poi_45544.xlsx` and `lo_chart2_qa_extras_data_xlsx_test3DAreaChartZAxis.xlsx` import cleanly, dropping `withStructureDiffs` from `2` to `0`.
  - `npm run typecheck`, Vitest, `npm run build`.

### Sprint 9.2 — Insert Chart & Format Pane 3D Controls, Print Parity & Tier 9 Completion Gate
- **UI Controls (`src/features/charts/chart-catalog.tsx`, `src/features/charts/InsertChartsRibbon.tsx`, `src/features/charts/InsertChartDialog.tsx`, `src/features/charts/ChartDesignRibbon.tsx`, `src/features/charts/FormatChartPane.tsx`)**:
  - Add 3D chart gallery entries (`3-D Pie`, `3-D Clustered/Stacked Column`, `3-D Clustered/Stacked Bar`, `3-D Line`, `3-D Area`).
  - Add `3D Rotation` controls in `FormatChartPane` (`X Rotation`, `Y Rotation`, `Perspective`, `Depth %`, `Right Angle Axes`) backed by undoable session commands.
  - Preserve grid focus on non-dialog/non-input ribbon clicks and dark-only forced-colors support.
- **Print/PDF Parity (`src/features/page-layout/PrintChartRasterizer.tsx`)**:
  - Confirm crisp vector SVG rendering in Print Preview and browser PDF export.
- **Tier 9 Completion Gate**:
  - `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, Playwright E2E (including new 3D chart specs) in Chromium, Firefox, and WebKit, `dialog-consistency.test.ts` green, Tier A COM corpus audit with `withStructureDiffs: 0`, and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).

## 5. Tier 10 Detailed Sprints: Background Formula Error Checking

Tier 10 expands the existing `EvaluateToError` green corner triangle (`CellErrorMenu.tsx`, `ErrorCheckingDialog.tsx`, `File → Options → Formulas → Error Checking`) into all 9 Excel background error-checking rules (`Range.Errors.Item(1..9).Value`), with viewport-scoped derived evaluation, per-rule toggles, one-click quick fixes, and OOXML `<ignoredErrors>` round-trip.

### Sprint 10.1 — Pure Error-Checking Engine, Viewport Evaluation & Excel COM Oracle
- **Engine (`src/calculation/error-checking.ts`)**:
  - Pure ES2022 module (zero React/DOM imports, compiled under `tsconfig.model.json`) implementing all 9 Excel rules with Excel's default enabled flags:
    1. `evalError` (`EvaluateToError` — default **on**): formula evaluates to an Excel error value.
    2. `textDate` (`TextDate` — default **on**): text string resembling a date with a 2-digit year.
    3. `numberAsText` (`NumberAsText` — default **on**): numeric text stored as text (not apostrophe-exempted when flagged).
    4. `inconsistentFormula` (`InconsistentFormula` — default **on**): formula differs in R1C1 pattern from contiguous row/column neighbors.
    5. `omittedCells` (`OmittedCells` — default **on**): range argument in `SUM`/`AVERAGE`/`AGGREGATE`/etc. omits immediately adjacent numeric cells.
    6. `unlockedFormula` (`UnlockedFormulaCells` — default **on**): formula cell is unlocked (on worksheets with locked/protected context).
    7. `emptyCellRef` (`EmptyCellReferences` — default **off** in Excel unless enabled): formula references blank cells inside range/scalar inputs.
    8. `listDataValidation` (`ListDataValidation` — default **on**): cell fails its list data-validation rule.
    9. `inconsistentListFormula` (`InconsistentListFormula` — default **on**): calculated column formula inside an Excel Table differs from the table column's formula pattern.
  - Accepts a `rules` config object and `ignoredErrors` map, returning structured findings `{ row, column, rule, message, quickFix? }`.
- **Viewport Integration (Canvas grid renderer)**:
  - Evaluate background error checks lazily on the **visible viewport plus a 1-row/1-column margin** (never synchronously scanning 10k–200k cells on keystrokes, preserving the `<50 ms` main-thread interaction budget).
  - Render the existing configurable green corner triangle (`errorIndicatorColor`, forced-colors safe) on matching cells; never mutate authored state or add undo entries.
- **Verification**:
  - Unit tests (`tests/unit/error-checking.test.ts`): each of the 9 rules, false-positive boundaries (headers, subtotal rows, blank separators), rule toggle filtering, and viewport performance on a 10,000-cell sheet.
  - Excel 16.0 COM oracle (`scripts/generate-error-checking-oracle.ps1` + `tests/parity/error-checking-oracle.test.ts`) reading `Range.Errors.Item(1..9).Value` on real fixtures including `lo_sc_qa_unit_data_xlsx_functions-excel-2010.xlsx` (`E5`, `E10`, `S17`, `G25`, etc.). Record any heuristic differences honestly in [Known-Issues.md](Known-Issues.md).
  - `npm run typecheck`, Vitest, `npm run build`.

### Sprint 10.2 — Quick-Fix Actions, Per-Rule Options, OOXML `<ignoredErrors>` Round-Trip & Tier 10 Completion Gate
- **Options UI (`src/features/files/FileDialogs.tsx`)**:
  - Add Excel's per-rule checkboxes under `File → Options → Formulas → Error checking rules`, persisted in browser-local preferences alongside `Enable background error checking` and `errorIndicatorColor`.
- **Quick-Fix Actions (`src/features/formulas/CellErrorMenu.tsx`, `src/features/formulas/ErrorCheckingDialog.tsx`)**:
  - Show rule-specific descriptions and one-click undoable session commands:
    - `NumberAsText` → `Convert to Number` (writes parsed numeric constant).
    - `InconsistentFormula` / `InconsistentListFormula` → `Copy Formula from Above` / `Copy Formula from Left` / `Restore Column Formula`.
    - `OmittedCells` → `Update Formula to Include Cells` (expands the referenced range).
    - All rules → `Ignore Error` (adds to per-sheet `ignoredErrors`), `Error Checking Options...`.
  - Keep modal dialogs compliant with [Development.md](Development.md) `Dialog conventions` and registered in `tests/unit/dialog-consistency.test.ts`.
- **Model & OOXML Persistence (`src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - Add additive optional `ignoredErrors?: readonly SheetIgnoredError[]` on `SheetDocument` (`sqref` + boolean rule flags matching OOXML `<ignoredError>` attributes).
  - Round-trip `<ignoredErrors><ignoredError sqref="..." evalError="1" numberStoredAsText="1" formula="1" formulaRange="1" unlockedFormula="1" emptyCellReference="1" listDataValidation="1" twoDigitTextYear="1" calculatedColumn="1"/></ignoredErrors>` on XLSX import/export and in `.exlt` v1.
- **Tier 10 Completion Gate**:
  - `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, Playwright E2E (including new error-checking indicator + quick-fix + options specs) in Chromium, Firefox, and WebKit, Excel 16.0 COM `Range.Errors` + `<ignoredErrors>` round-trip verification, `dialog-consistency.test.ts` green, and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
