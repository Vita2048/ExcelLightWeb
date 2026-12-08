# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, OOXML Dynamic Array records, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Only the active tier (**Tier 1**) is expanded into sprints; later tiers stay high-level until scheduled.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Active; Section 4)*: Five sprints (`1.1`–`1.5`) covering Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw**:
   - **Insert → Illustrations (Pictures, Shapes & Text Boxes)**: Embedded PNG/JPEG/SVG/WebP pictures (`Insert → Pictures`) with crop/aspect-ratio lock/borders/opacity; Shapes & Text Boxes gallery (rectangles, ovals, lines, arrows, connectors, callouts, flowcharts, formatted shape text, rotation handle); shared floating-layer architecture alongside native Charts and Python Figures (anchor/move-and-size modes, z-order, 8-handle resize, selection, keyboard nudge); `Shape Format` contextual ribbon tab (`Bring Forward`/`Send Backward`, `Align`, `Group`/`Ungroup`, `Size`); lossless `.exlt` v1 persistence; and OOXML `xl/drawings/` + `xl/media/*` (`<xdr:pic>`, `<xdr:sp>`, `<xdr:cxnSp>`) import/export.
   - **Draw Tab (Freehand Ink & Annotation)**: Dedicated `Draw` ribbon tab (`Select`, `Eraser`, `Pen`, `Pencil`, `Highlighter` with thickness/color palettes), zoom- and freeze-aware vector stroke layer in worksheet coordinates, atomic undoable add/erase commands, `.exlt` v1 persistence, and clean pointer coexistence with grid selection.
3. **Tier 3 — Data Analysis & Cell Content**:
   - **Text to Columns (`Data → Data Tools`)**: Delimited and fixed-width Text to Columns wizard.
   - **Rich Text in Cells**: Per-run inline bold/italic/underline/color/superscript formatting inside a single cell (`<r>` runs in OOXML XLSX import/export, canvas rendering/wrapping, inline editor, and `.exlt` v1 persistence).
4. **Tier 4 — Print & Protection**:
   - **Page Layout & Print / Export to PDF**: `Page Layout` ribbon tab (`Margins`, `Orientation`, `Size`, `Print Area`, `Page Breaks`, `Print Titles`, `Scale to Fit`, `Headers & Footers`), Page Break Preview, and browser Print/PDF output.
   - **Worksheet & Workbook Protection (`Review → Protect`)**: Cell `locked`/`hidden` formula flags (`Format Cells → Protection`), sheet lock enforcement, and OOXML `<sheetProtection>` round-trip *(workflow/UI guard rather than cryptographic security, matching desktop workbook protection behavior)*.
5. **Tier 5 — Interchange Completeness**:
   - **XLSX Export Parity for Live Native Objects**: OOXML write-back for Excel Tables (`xl/tables/*.xml`), 2D Charts (`xl/drawings/` + `xl/charts/*.xml`), and PivotTables (`xl/pivotTables/*.xml` + `xl/pivotCache/*.xml`).
   - **Threaded Comments (`xl/threadedComments/*.xml`)**: Modern reply threads and `@mentions` alongside existing Classic Notes (`F40`).
   - **CSV / TSV Import & Export**: Delimiter/encoding/locale wizard *(requires explicitly lifting the CSV exclusion in [Features.md](Features.md) when scheduled)*.

### Permanently Out of Scope
- **VBA Macros (`.xlsm`), ActiveX & COM Add-ins** *(automation is covered by `=PY`)*.
- **Power Query / External DB & Web Connections**: `WEBSERVICE`, `STOCKHISTORY`, `RTD`, `CUBE*` (×7), `FIELDVALUE`, `COPILOT`, `TRANSLATE`, `DETECTLANGUAGE`, `CALL`, `REGISTER.ID`, `IMPORTCSV`, `IMPORTTEXT`, `IMAGE`.
- **Real-time cloud co-authoring / OneDrive AutoSave** *(browser-local, zero-backend architecture)*.
- **Remaining niche formula/parser edge cases**: trim-reference operator (`A1.:.E10`), 3D sheet references (`Sheet1:Sheet3!A1`), legacy CSE array formula evaluation, circular iterative calculation, and calendar-step `FORECAST.ETS` timelines.

## 2. Cross-Phase Invariants

1. **Pure Model Boundary (`src/core`, `src/application`)**: Zero React/DOM imports (`tsconfig.model.json`). Only session commands mutate authored workbook state.
2. **Focus, Accessibility & Dark-Only UI**: Dark-only shell with forced-colors support. Clicking ribbon tabs or non-dialog/non-input ribbon buttons keeps focus on the worksheet grid so arrow keys move the active cell caret, while preserving keyboard navigation inside the ribbon, dialogs, and editors.
3. **Derived Visuals & Layering**: Evaluated conditional formatting, Data Bars, Icon Sets, Sparklines, invalid validation circles, Formula Auditing arrows, and outline margins are derived visuals that never advance `authoredRevision` or add undo entries.
4. **Additive `.exlt` v1 & Reviewed XLSX**: New sheet/workbook fields remain optional on `.exlt` v1. Supported OOXML constructs round-trip cleanly; unsupported constructs report explicitly in the reviewed XLSX loss report.

## 3. Execution & Doc Protocol

- Implement **only** the requested sprint, keeping `main` releasable after every sprint.
- Update [ExpansionPlanStatus.md](ExpansionPlanStatus.md) every sprint with exact pass/fail/skipped counts.
- Update [Features.md](Features.md) on user-visible behavior changes; [Architecture.md](Architecture.md) only on contract/schema changes; [Development.md](Development.md) only on command/workflow changes; [Known-Issues.md](Known-Issues.md) when limitations change; [Deployment.md](Deployment.md)/[dependencies.md](dependencies.md) only on build/dependency changes.

## 4. Tier 1 Detailed Sprints: Everyday Worksheet & Editing Parity

### Sprint 1.1 — Multi-level Sort & AutoFilter Enhancements
- **Model & Commands (`src/core/workbook.ts`, `src/core/row-mask.ts`, `src/application/data-commands.ts`)**:
  - Multi-key sort specification (`SortRule[]`: column, `values`/`cellColor`/`fontColor`, ascending/descending/custom list, headers toggle, case sensitivity) preserving stable sort semantics and merged/table/Python guards.
  - Additive conditional filter predicates on `SheetFilter` (number/text/date comparisons, `between`, top 10, above/below average, `contains`/`beginsWith`/`endsWith`, color filters, and custom 2-clause `AND`/`OR` rules) evaluated in `src/core/row-mask.ts` alongside formatted checklist choices.
- **UI & XLSX (`src/features/data/`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - `Data → Sort & Filter → Sort` multi-level dialog (`Add Level`, `Delete Level`, `Copy Level`, reorder levels, `Options...`).
  - Enhanced filter dropdown (`Sort A→Z`/`Z→A`, `Sort by Color`, `Text Filters` / `Number Filters` / `Date Filters` flyouts, `Custom Filter...`).
  - Lossless `.exlt` v1 persistence and OOXML `<autoFilter>` / `<filterColumn>` / `<customFilters>` / `<sortState>` import/export (reducing `filter-freeze` warnings).
- **Verification**: Integration tests (`tests/integration/data-commands.test.ts`), XLSX import/export tests, Playwright E2E (`tests/e2e/data-sort-filter.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 1.2 — Native Cell Hyperlinks
- **Model & Commands (`src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/editing-commands.ts`)**:
  - Pure immutable `CellHyperlink` map/list on `SheetDocument` (`row`, `column`, `target`, optional `location` for internal sheet/cell reference, optional `tooltip`), validated against safe schemes (`http:`, `https:`, `mailto:`, or internal sheet/cell target; reject `javascript:`/`data:`).
  - Atomic commands for `setHyperlink` / `removeHyperlink` / `clearHyperlinks`, plus reference rewrites on copy/cut/paste, row/column/lane insert & delete, sort, Remove Duplicates, and sheet rename/copy/delete (`Clear Contents` preserves hyperlinks; `Clear Formats` / `Clear All` rules match Excel; `Home → Clear` includes hyperlink clearing).
- **UI & Persistence (`src/grid/`, `src/features/editing/`, `src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - `Insert → Links → Link` (`Ctrl+K`) and right-click `Link...` / `Edit Hyperlink...` / `Open Hyperlink` / `Remove Hyperlink`.
  - Underlined dark-mode link styling, hover tooltip, keyboard/click activation with external confirmation or safe internal jump, lossless `.exlt` v1 round-trip, and OOXML `<hyperlinks>` + worksheet `.rels` import/export (removing the routine `hyperlinks` import loss warning).
- **Verification**: Unit/integration tests, XLSX hyperlink round-trip tests, Playwright E2E, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 1.3 — Paste Special Dialog & Operations
- **Engine & Commands (`src/application/editing-commands.ts`)**:
  - Extend clipboard paste execution with pure Paste Special transforms: mode (`All`, `Formulas`, `Values`, `Formats`, `Comments`, `Validation`, `All except borders`, `Column widths`, `Formulas and number formats`, `Values and number formats`), `Operation` (`None`, `Add`, `Subtract`, `Multiply`, `Divide`), `Skip blanks`, and `Transpose`, enforcing spill/merge/table/pivot occupancy guards and atomic Undo/Redo.
- **UI (`src/features/editing/`, `src/features/dialogs/`)**:
  - `Home → Clipboard → Paste` dropdown quick buttons + `Paste Special...` (`Ctrl+Alt+V`) modal dialog and cell context menu `Paste Special` submenu, restoring grid focus cleanly on `OK` or `Cancel`.
- **Verification**: Integration tests (`tests/integration/editing-commands.test.ts`), Playwright E2E (`tests/e2e/editing.spec.ts` or dedicated Paste Special cases), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 1.4 — Formula Auditing (`Trace Precedents`/`Dependents`, `Evaluate Formula`, `Watch Window`)
- **Pure Calculation Queries (`src/calculation/`, `src/core/formula-references.ts`)**:
  - Single-step and multi-step same-sheet/cross-sheet precedent and dependent resolver over parsed ASTs and range dependencies.
  - Pure step-by-step sub-expression tracer for `Evaluate Formula` (`Evaluate`, `Step In`, `Step Out`, `Restart`).
- **UI & Overlay (`src/features/formulas/`, `src/grid/`)**:
  - `Formulas → Formula Auditing` ribbon group: `Trace Precedents`, `Trace Dependents`, `Remove Arrows` dropdown (`Remove Precedent Arrows`, `Remove Dependent Arrows`, `Remove All Arrows`), `Error Checking`, `Evaluate Formula...`, `Watch Window`.
  - Derived zoom- and freeze-aware arrow overlay (blue precedent/dependent arrows, red error arrows, cross-sheet dashed symbol + double-click jump) and docked/floating `Watch Window` pane (`Add Watch`, `Delete Watch`, live recalculation readout, click-to-navigate).
- **Verification**: Unit/integration tests for precedent/dependent graphs and step evaluation, Playwright E2E, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 1.5 — Row/Column Grouping & Outlining + Tier 1 Completion Gate
- **Model & Commands (`src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/row-mask.ts`, `src/application/structure-commands.ts`, `src/application/data-commands.ts`)**:
  - Optional per-row/column outline levels (`1`–`7`), collapsed markers, and sheet outline summary settings (`summaryBelow`, `summaryRight`) validated and persisted in `.exlt` v1 (`src/persistence/native/native-package.ts`).
  - Atomic `Group`, `Ungroup`, `Clear Outline`, `Show Detail`, `Hide Detail`, outline level collapse (`1`–`8`), and `Data → Outline → Subtotal...` dialog (inserting `SUBTOTAL` rows with automatic grouping).
- **UI & XLSX (`src/grid/`, `src/features/data/`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - Zoom- and freeze-aware outline margin gutter on row/column headers (`+`/`-` buttons and level toggles) and `Data → Outline` ribbon group.
  - OOXML `<row outlineLevel collapsed>` / `<col outlineLevel collapsed>` / `<outlinePr>` import/export.
- **Tier 1 Completion Gate**: `npm run typecheck`, full Vitest suite, `npm run build`, `npm run test:performance`, `npm run test:worksheet`, Playwright E2E suites, and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
