# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Embedded Pictures & Shared Floating Layer `F44`, Shapes, Lines, Arrows & Text Boxes `F45`, Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` `F46`, `Draw` Tab Freehand Ink & Annotation `F47`, Text to Columns `F48`, Cell Rich Text `F49`, Page Layout, Page Break Preview & Print/PDF, Worksheet & Workbook Protection, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, OOXML `xl/drawings/` + `xl/media/*` interchange, OOXML page-setup & protection round-trip, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Tiers 1–4 are complete. Tier 5 is scheduled in Sprints 5.1–5.8 below.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Completed; Sprints 3.1–3.4)*: Four sprints covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
4. **Tier 4 — Print & Protection** *(Completed; Sprints 4.1–4.5)*: Page Layout ribbon & Page Setup, Page Break Preview, Print Preview & browser Print/PDF, Cell/Sheet/Workbook Protection (`Review → Protect`), and OOXML page-setup & protection round-trip.
5. **Tier 5 — Interchange & Visual Completeness** *(Scheduled; Sprints 5.1–5.8)*:
   - **Allow Edit Ranges (`<protectedRanges>`)**: Per-range editable exceptions on protected sheets with optional password unlock (`Review → Protect → Allow Edit Ranges`) and OOXML `<protectedRanges>` round-trip.
   - **Formula & Spill-Range Defined Names (`WorkbookName.formula`)**: Named constants, `=OFFSET(...)`, `=LAMBDA(...)`, and spill-range names (`=Sheet!$B$5#` / OOXML `_xlfn.ANCHORARRAY(...)`) across calculation, Data Validation lists, structural rewrites, Name Manager, `.exlt` v1, and XLSX import.
   - **XLSX Export Parity for Live Native Objects**: OOXML write-back for Excel Tables (`xl/tables/*.xml`), user-defined `<definedNames>`, 2D Charts (`xl/drawings/` + `xl/charts/*.xml`), and PivotTables (`xl/pivotTables/*.xml` + `xl/pivotCache/*.xml`).
   - **Threaded Comments (`xl/threadedComments/*.xml`)**: Modern reply threads and `@mentions` alongside existing Classic Notes (`F40`).
   - **CSV / TSV Import & Export**: Delimiter/encoding/locale wizard *(requires explicitly lifting the CSV exclusion in [Features.md](Features.md) when scheduled)*.
   - **True 3D Drawing Effects & Extrusion Rendering**: Parametric 3D shape/picture model (`extrusionH`, top/bottom bevel dimensions, contour, 11 materials, 17 light rigs, camera FOV/X-Y-Z rotation), 2D-to-3D mesh/bevel extrusion, shared WebGL2 shading/compositing renderer, full `3-D Format` / `3-D Rotation` Format-pane controls, and full `<a:scene3d>` / `<a:sp3d>` OOXML parity.
   - **Workbook Themes & Live Re-Theming (`Page Layout → Themes`: `Themes`, `Colors`, `Fonts`, `Effects`)**: Workbook-level `WorkbookTheme` (12-slot color scheme, major/minor font pair, and `<a:fmtScheme>` effect style matrix) with semantic theme-color (`slot` + `tint`) and font-scheme (`major`/`minor`) references alongside RGB/font values across cells, rich text, borders, conditional formatting, sparklines, tables, pivots, charts, and drawings; live re-theming across Canvas, Print, Chart, and Drawing renderers; `.exlt` v1 persistence; and full `xl/theme/theme1.xml` + `theme`/`tint`/`<a:schemeClr>` OOXML import/export *(document content themes only; app shell stays dark-only)*.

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

## 4. Tier 5 Detailed Sprints: Interchange & Visual Completeness

### Sprint 5.1 — Allow Edit Ranges (`Review → Protect` & OOXML `<protectedRanges>`)
- **Model, Commands & Persistence (`src/core/protection.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/protection-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Additive optional `protectedRanges?: readonly ProtectedRange[]` on `SheetDocument` (title, `sqref` cell ranges, optional `ProtectionPassword` verifier).
  - Session-scoped unlocked range tracking (view/session state that never advances `authoredRevision` or adds undo entries).
  - Command-layer edit gating allowing edits inside protected sheets when the target falls within an unlocked or password-unlocked range.
  - Lossless optional `.exlt` v1 persistence.
- **UI (`src/features/protection/AllowEditRangesDialog.tsx`, `src/features/protection/UnlockRangePasswordDialog.tsx`, `src/features/protection/ReviewProtectRibbon.tsx`, `src/features/shell/Ribbon.tsx`, `src/app/App.tsx`)**:
  - `Review → Protect → Allow Edit Ranges` button & range CRUD dialog (New/Modify/Delete, range picker, optional password) plus password prompt on protected-sheet edit.
  - Register new modal dialogs in `tests/unit/dialog-consistency.test.ts` and preserve worksheet grid focus on non-dialog ribbon clicks.
- **OOXML (`src/persistence/xlsx/xlsx-protection.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Import and export `<protectedRanges><protectedRange .../></protectedRanges>` with `SHA-512`/`SHA-256`/legacy XOR hashes.
  - Retain explicit `protection` notice only for unsupported Windows/AD `securityDescriptor` ACLs (and `<fileSharing>` / `lockWindows`).
- **Verification**: Unit tests (`tests/unit/protection.test.ts`), command & `.exlt` round-trip tests (`tests/integration/protection-commands.test.ts`), XLSX round-trip tests (`tests/integration/xlsx-protection.test.ts`), Playwright E2E (`tests/e2e/protection.spec.ts` + `dialog-consistency`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.2 — Formula & Spill-Range Defined Names
- **Model, Helpers & Validation (`src/core/workbook.ts`, `src/core/workbook-names.ts`, `src/core/workbook-validation.ts`)**:
  - Additive optional `formula?: string` on `WorkbookName` alongside `findWorkbookName`, `nameRefersTo`, and `normalizeAnchorArrayFormula`.
- **Calculation & Data Validation (`src/calculation/native-calculator.ts`, `src/calculation/data-validation.ts`)**:
  - Evaluate formula-based names (constants, dynamic ranges, relative references, spill-range `#` references, named `LAMBDA` invocation) with recursion cycle guards (`#REF!`) and Data Validation list resolution.
- **Persistence, Structural Rewrites & UI (`src/persistence/native/native-package.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/application/structure-commands.ts`, `src/features/tables/TableDialogs.tsx`, `src/app/App.tsx`)**:
  - `.exlt` v1 `Formula` serialization, OOXML `_xlfn.ANCHORARRAY(...)`/formula `<definedName>` import, sheet-rename & axis-shift formula rewrites, and Name Manager / Define Name editing.
- **Verification**: `tests/unit/formula-defined-names.test.ts`, `tests/e2e/formula-defined-names.spec.ts`, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.3 — XLSX Export Parity: Excel Tables, User Defined Names & Live 2D Charts
- **Tables & Defined Names (`src/persistence/xlsx/xlsx-tables.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-page-setup.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Write `xl/tables/table*.xml` (name, `ref`, header/totals rows, `<tableColumns>`, `<autoFilter>`, `<tableStyleInfo>`), worksheet `<tableParts>`, sheet `.rels`, `[Content_Types].xml` overrides, and user-defined workbook/sheet `<definedNames>` alongside print names.
- **Live 2D Charts (`src/persistence/xlsx/xlsx-charts.ts`, `src/persistence/xlsx/xlsx-drawings.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - Write `xl/charts/chart*.xml` (`<c:chartSpace>`, plot area, series formulas & cached values, axes, title, legend, styles), embed `<xdr:graphicFrame>` chart anchors into `xl/drawings/drawing*.xml` (merging cleanly with pictures/shapes/ink on the same sheet), drawing `.rels` to `../charts/chart*.xml`, and `[Content_Types].xml` overrides.
  - Update `inspectXlsxExport` to remove `tables`, `definedNames`, and `charts` omission warnings for supported constructs.
- **Verification**: XLSX round-trip integration tests (`tests/integration/xlsx-tables-export.test.ts`, `tests/integration/xlsx-charts-export.test.ts`), Playwright E2E additions in `tests/e2e/xlsx-files.spec.ts`, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.4 — XLSX Export Parity: Live PivotTables & PivotCaches
- **PivotTables & Caches (`src/persistence/xlsx/xlsx-pivots.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Write `xl/pivotCache/pivotCacheDefinition*.xml`, `xl/pivotCache/pivotCacheRecords*.xml`, `xl/pivotTables/pivotTable*.xml` (location, row/column/page/data fields, aggregations, number formats, filters, layout & style info), `<pivotCaches>` in `xl/workbook.xml`, worksheet/cache `.rels`, and `[Content_Types].xml` overrides alongside materialized output cells.
  - Remove the `pivots` omission warning for supported PivotTables.
- **Verification**: XLSX round-trip integration tests (`tests/integration/xlsx-pivots-export.test.ts`), Playwright E2E additions in `tests/e2e/xlsx-files.spec.ts`, `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.5 — Threaded Comments (`xl/threadedComments/*.xml`)
- **Model, Commands & Persistence (`src/core/threaded-comment.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/threaded-comment-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Additive optional `threadedComments?: readonly ThreadedCommentThread[]` on `SheetDocument` (thread id, cell anchor, resolved state, replies with author, timestamp, text, and `@mentions`) coexisting with classic Notes (`F40`).
  - Atomic Undo/Redo commands and `.exlt` v1 persistence.
- **UI (`src/features/comments/ThreadedCommentPane.tsx`, `src/features/comments/CommentOverlay.tsx`, `src/features/comments/ReviewCommentsRibbon.tsx`, `src/grid/draw-worksheet.ts`, `src/app/App.tsx`)**:
  - `Review → Comments` (`New Comment`, `Reply`, `Resolve`/`Reopen`, `Show Comments` pane) distinct from `Notes`, purple threaded-comment cell indicators, and accessible keyboard/focus behavior.
- **OOXML (`src/persistence/xlsx/xlsx-threaded-comments.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - Import and export `xl/threadedComments/threadedComment*.xml` and `xl/persons/person.xml` (plus compatibility note links where required).
- **Verification**: Unit tests (`tests/unit/threaded-comments.test.ts`), command & XLSX round-trip tests (`tests/integration/xlsx-threaded-comments.test.ts`), Playwright E2E (`tests/e2e/threaded-comments.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.6 — CSV / TSV Import & Export
- **Codec (`src/persistence/csv/csv-codec.ts`)**:
  - Pure RFC 4180 parser/serializer supporting delimiter detection/selection (comma, tab, semicolon, custom), encoding (UTF-8, UTF-8 BOM, UTF-16LE, Windows-1252), decimal/thousands locale & date parsing, and bounded-size / formula-text safeguards.
- **UI (`src/features/files/CsvImportDialog.tsx`, `src/features/files/CsvExportDialog.tsx`, `src/features/files/FileBackstage.tsx`, `src/app/App.tsx`)**:
  - `File → Open / Import CSV/TSV` preview wizard and `File → Export → CSV / TSV` (active sheet) dialog.
  - Register dialogs in `tests/unit/dialog-consistency.test.ts`; explicitly lift the CSV exclusion in [Features.md](Features.md) and [Known-Issues.md](Known-Issues.md).
- **Verification**: Unit tests (`tests/unit/csv-codec.test.ts`), Playwright E2E (`tests/e2e/csv-files.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.7 — True 3D Drawing Effects & Extrusion Rendering
- **Model, Commands & Persistence (`src/core/drawing-3d.ts`, `src/core/drawing.ts`, `src/core/workbook-validation.ts`, `src/application/drawing-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Parametric 3D shape/picture model (`extrusionH`, top/bottom bevel presets & dimensions, contour, 11 materials, 17 light rigs, camera FOV and X/Y/Z rotation) with `.exlt` v1 persistence.
- **Renderer & UI (`src/features/drawings/drawing-3d-mesh.ts`, `src/features/drawings/drawing-3d-renderer.ts`, `src/features/drawings/DrawingOverlay.tsx`, `src/features/drawings/FormatEffectsSections.tsx`, `src/features/drawings/FormatShapePane.tsx`, `src/features/drawings/FormatPicturePane.tsx`, `src/features/page-layout/print-renderer.ts`)**:
  - 2D-to-3D mesh/bevel extrusion, shared WebGL2 shading/compositing renderer with deterministic fallback, and full `3-D Format` / `3-D Rotation` Format-pane controls.
- **OOXML (`src/persistence/xlsx/xlsx-drawings.ts`)**:
  - Full `<a:scene3d>` and `<a:sp3d>` import/export, removing the 3D extrusion/materials/camera omission notice for supported constructs.
- **Verification**: Unit tests (`tests/unit/drawing-3d.test.ts`), XLSX round-trip tests (`tests/integration/xlsx-drawings-3d.test.ts`), Playwright E2E (`tests/e2e/drawings-3d.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 5.8 — Workbook Themes & Live Re-Theming (`Page Layout → Themes`) + Tier 5 Completion Gate
- **Model, Commands & Persistence (`src/core/theme.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/theme-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Workbook-level `WorkbookTheme` (12-slot color scheme, major/minor font pair, `<a:fmtScheme>` effect style matrix) with semantic theme-color (`slot` + `tint`) and font-scheme (`major`/`minor`) references alongside RGB/font values across cells, rich text, borders, conditional formatting, sparklines, tables, pivots, charts, and drawings; `.exlt` v1 persistence.
- **UI & Live Re-Theming (`src/features/page-layout/ThemesRibbonGroup.tsx`, `src/features/page-layout/PageLayoutRibbon.tsx`, Canvas/Print/Chart/Drawing renderers)**:
  - `Page Layout → Themes` (`Themes`, `Colors`, `Fonts`, `Effects`) galleries and live document-content re-theming (app shell remains dark-only).
- **OOXML (`src/persistence/xlsx/xlsx-theme.ts`, `src/persistence/xlsx/xlsx-colors.ts`, `src/persistence/xlsx/xlsx-styles.ts`, `src/persistence/xlsx/xlsx-sparklines.ts`, `src/persistence/xlsx/xlsx-drawings.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`)**:
  - Full `xl/theme/theme1.xml` + `theme`/`tint`/`<a:schemeClr>` import/export across styles, sparklines, charts, and drawings.
- **Tier 5 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, `npm run test:performance`, `npm run test:worksheet`, Playwright E2E suites covering all Tier 5 areas, and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
