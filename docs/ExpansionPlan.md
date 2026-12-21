# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Embedded Pictures & Shared Floating Layer `F44`, Shapes, Lines, Arrows & Text Boxes `F45`, Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` `F46`, `Draw` Tab Freehand Ink & Annotation `F47`, Text to Columns `F48`, Cell Rich Text `F49`, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, OOXML `xl/drawings/` + `xl/media/*` interchange, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Tiers 1–3 are complete. Later tiers stay high-level until scheduled.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Completed; Sprints 3.1–3.4)*: Four sprints covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
4. **Tier 4 — Print & Protection** *(Scheduled; Sprints 4.1–4.5)*:
   - **Page Layout & Print / Export to PDF**: `Page Layout` ribbon tab (`Margins`, `Orientation`, `Size`, `Print Area`, `Page Breaks`, `Print Titles`, `Scale to Fit`, `Headers & Footers`), Page Break Preview, and browser Print/PDF output.
   - **Worksheet & Workbook Protection (`Review → Protect`)**: Cell `locked`/`hidden` formula flags (`Format Cells → Protection`), sheet lock enforcement, and OOXML `<sheetProtection>` round-trip *(workflow/UI guard rather than cryptographic security, matching desktop workbook protection behavior)*.
5. **Tier 5 — Interchange Completeness**:
   - **XLSX Export Parity for Live Native Objects**: OOXML write-back for Excel Tables (`xl/tables/*.xml`), 2D Charts (`xl/drawings/` + `xl/charts/*.xml`), and PivotTables (`xl/pivotTables/*.xml` + `xl/pivotCache/*.xml`).
   - **Threaded Comments (`xl/threadedComments/*.xml`)**: Modern reply threads and `@mentions` alongside existing Classic Notes (`F40`).
   - **CSV / TSV Import & Export**: Delimiter/encoding/locale wizard *(requires explicitly lifting the CSV exclusion in [Features.md](Features.md) when scheduled)*.
   - **True 3D Drawing Effects & Extrusion Rendering**: Parametric 3D shape/picture model (`extrusionH`, top/bottom bevel dimensions, contour, 11 materials, 17 light rigs, camera FOV/X-Y-Z rotation), 2D-to-3D mesh/bevel extrusion, shared WebGL2 shading/compositing renderer, full `3-D Format` / `3-D Rotation` Format-pane controls, and full `<a:scene3d>` / `<a:sp3d>` OOXML parity.
   - **Workbook Themes & Live Re-Theming (`Page Layout → Themes`: `Themes`, `Colors`, `Fonts`, `Effects`)**: Workbook-level `WorkbookTheme` (12-slot color scheme, major/minor font pair, and `<a:fmtScheme>` effect style matrix) with semantic theme-color (`slot` + `tint`) and font-scheme (`major`/`minor`) references alongside RGB/font values across cells, rich text, borders, conditional formatting, sparklines, tables, pivots, charts, and drawings; live re-theming across Canvas, Print, Chart, and Drawing renderers; `.exlt` v1 persistence; and full `xl/theme/theme1.xml` + `theme`/`tint`/`<a:schemeClr>` OOXML import/export *(document content themes only; app shell stays dark-only)*.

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

## 4. Tier 4 Detailed Sprints: Print & Protection

### Sprint 4.1 — Page Setup Model, Commands, `.exlt` v1 Persistence & `Page Layout` Ribbon Tab
- **Model, Commands & Persistence (`src/core/page-setup.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/page-setup-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Additive optional `pageSetup?: SheetPageSetup` on `SheetDocument`: `orientation` (`portrait` | `landscape`), standard `paperSize` codes, `margins` + presets (`Normal`, `Wide`, `Narrow`), `scaleMode` (percent `10–400` or fit-to-width/height), `printArea`, `printTitles` (repeat rows/columns), manual `rowBreaks`/`colBreaks`, `headerFooter` (odd/even/first sections supporting Excel tokens `&[Page]`, `&[Pages]`, `&[Date]`, `&[Time]`, `&[Tab]`, `&[File]`), and `sheetOptions` (print gridlines, print headings, horizontal/vertical centering, page order, black-and-white).
  - Pure pagination calculator deriving automatic/manual page ranges from row heights, column widths, paper size, margins, scaling, and print titles without React/DOM dependencies.
  - Atomic Undo/Redo session commands and lossless optional `.exlt` v1 persistence in `sheets/<guid>.json`.
- **UI (`src/features/page-layout/PageLayoutRibbon.tsx`, `src/features/page-layout/PageSetupDialog.tsx`, `src/features/shell/Ribbon.tsx`, `src/features/shell/desktop-glyphs.ts`)**:
  - Insert `Page Layout` tab between `Draw` and `Formulas` with `Page Setup` (`Margins`, `Orientation`, `Size`, `Print Area`, `Breaks`, `Print Titles`), `Scale to Fit` (`Width`, `Height`, `Scale`), and `Sheet Options` (`Gridlines`/`Headings` Print toggles + dialog launcher) groups.
  - Dark-mode tabbed `PageSetupDialog` (`Page`, `Margins`, `Header/Footer`, `Sheet` with range pickers). Preserve worksheet grid focus on non-dialog/non-input ribbon clicks.
- **Verification**: Unit tests (`tests/unit/page-setup.test.ts`), command & `.exlt` round-trip tests (`tests/integration/page-setup-commands.test.ts`), Playwright E2E (`tests/e2e/page-layout.spec.ts` + `ribbon-parity`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 4.2 — Page Break Preview, Print Preview & Browser Print / Export to PDF
- **Page Break Preview (`src/grid/draw-worksheet.ts`, `src/grid/Worksheet.tsx`, `src/features/shell/Ribbon.tsx`, `src/app/App.tsx`)**:
  - `View → Workbook Views` (`Normal` / `Page Break Preview`) and status-bar toggle (view-only mode that never advances `authoredRevision` or adds undo entries).
  - Dimmed non-print region, dashed automatic and solid manual break lines, `Page N` watermarks, and drag-to-adjust break lines / print area edges committing via session commands.
- **Print Preview & Browser Print / PDF (`src/features/page-layout/PrintPreviewDialog.tsx`, `src/features/page-layout/print-renderer.ts`, `src/app/App.tsx`, `src/styles/app.css`)**:
  - `File → Print` backstage entry and `Ctrl+P` shortcut with active sheet / entire workbook / selection scope and quick page-setup overrides.
  - Paginated preview (`Page X of Y`) backed by a high-DPI Canvas 2D offscreen white-paper renderer (adapting dark-mode default ink to print ink and honoring gridlines, headings, repeat titles, headers/footers, charts, drawings, and ink).
  - `@media print` `@page` rules and `window.print()` output with zero external PDF dependencies.
- **Verification**: Unit tests (`tests/unit/print-renderer.test.ts`), Playwright E2E (`tests/e2e/print-preview.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 4.3 — OOXML Page Setup, Breaks & Print Titles Interchange (`xlsx-import.ts`, `xlsx-export.ts`)
- **XLSX Import & Export (`src/persistence/xlsx/xlsx-page-setup.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Import and export `<pageMargins>`, `<pageSetup>`, `<sheetPr><pageSetUpPr fitToPage="1"/>`, `<printOptions>`, `<headerFooter>`, `<rowBreaks>`/`<colBreaks>` (`man="1"`), and sheet-scoped built-in `<definedNames>` (`_xlnm.Print_Area` and `_xlnm.Print_Titles`).
  - Report unsupported extensions (such as `<legacyDrawingHF>` or multi-area print unions) explicitly in `XlsxReport`.
- **Verification**: Integration tests (`tests/integration/xlsx-page-setup.test.ts`), Playwright E2E additions in `tests/e2e/xlsx-files.spec.ts`, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 4.4 — Cell Protection Flags, Sheet & Workbook Protection Model, Commands & UI Enforcement (`Review → Protect`)
- **Model, Commands & Persistence (`src/core/protection.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/protection-commands.ts`, `src/application/style-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Additive optional `locked?: boolean` (default `true`) and `hidden?: boolean` (default `false`) on `CellStyle`.
  - Additive optional `protection?: SheetProtection` on `SheetDocument` (workflow/UI guard with optional salted hash verifier and granular permission flags: `selectLockedCells`, `selectUnlockedCells`, `formatCells`, `formatColumns`, `formatRows`, `insertColumns`, `insertRows`, `insertHyperlinks`, `deleteColumns`, `deleteRows`, `sort`, `autoFilter`, `pivotTables`, `objects`, `scenarios`).
  - Additive optional `protection?: WorkbookProtection` (`lockStructure`, optional verifier) on `WorkbookDocument`.
  - Enforce protection in the command layer across editing, formatting, structure, data, drawing, and comment commands.
- **UI (`src/features/formatting/FormatCellsDialog.tsx`, `src/features/protection/ProtectionTab.tsx`, `src/features/protection/ProtectSheetDialog.tsx`, `src/features/protection/ProtectWorkbookDialog.tsx`, `src/features/protection/ReviewProtectRibbon.tsx`, `src/features/shell/Ribbon.tsx`, `src/grid/Worksheet.tsx`, `src/app/App.tsx`)**:
  - `Protection` tab in `FormatCellsDialog`; `Review → Protect` (`Protect Sheet`/`Unprotect Sheet`, `Protect Workbook`/`Unprotect Workbook`).
  - Selection gating for `selectLockedCells`/`selectUnlockedCells`, formula bar masking for `hidden` cells on protected sheets, disabled disallowed commands, and clear blocked-edit feedback.
- **Verification**: Unit tests (`tests/unit/protection.test.ts`), command & `.exlt` round-trip tests (`tests/integration/protection-commands.test.ts`), Playwright E2E (`tests/e2e/protection.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 4.5 — OOXML `<sheetProtection>`, `<workbookProtection>` & Cell `<protection>` Round-Trip + Tier 4 Completion Gate
- **XLSX Import & Export (`src/persistence/xlsx/xlsx-protection.ts`, `src/persistence/xlsx/xlsx-styles.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Import and export `<protection locked="..." hidden="..."/>` on `<xf>` styles, `<sheetProtection>` (mapping OOXML inverted-sense permission flags plus legacy hex and SHA-512 hash attributes), and `<workbookProtection lockStructure="1" .../>`.
  - Remove the unconditional `protection` omission warning for supported constructs; retain `protection` notices only for unsupported constructs (`<protectedRanges>`, `<fileSharing>`, `lockWindows`).
- **Tier 4 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, `npm run test:performance`, `npm run test:worksheet`, Playwright E2E suites (Page Layout, Print Preview, Protection, XLSX round-trip, ribbon-parity, editing), and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
