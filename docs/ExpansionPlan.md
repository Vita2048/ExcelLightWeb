# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Only the active tier (**Tier 2**) is expanded into sprints; later tiers stay high-level until scheduled.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Active; Section 4)*: Five sprints (`2.1`–`2.5`) covering shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping & `Shape Format`, OOXML `xl/drawings/` + `xl/media/*` import/export, and the `Draw` freehand ink tab.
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
   - **True 3D Drawing Effects & Extrusion Rendering**: Parametric 3D shape/picture model (`extrusionH`, top/bottom bevel dimensions, contour, 11 materials, 17 light rigs, camera FOV/X-Y-Z rotation), 2D-to-3D mesh/bevel extrusion, shared WebGL2 shading/compositing renderer, full `3-D Format` / `3-D Rotation` Format-pane controls, and full `<a:scene3d>` / `<a:sp3d>` OOXML parity.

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

## 4. Tier 2 Detailed Sprints: Visual Objects — Illustrations & Draw

### Sprint 2.1 — Shared Floating Layer, Pictures (`Insert → Pictures`) & `.exlt` v1 Media Persistence
- **Model & Commands (`src/core/drawing.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/application/drawing-commands.ts`, `src/grid/figure-geometry.ts`)**:
  - Pure immutable `DrawingObject` union (starting with `PictureObject`) and workbook-level validated `MediaAsset` store (`png`, `jpeg`, `webp`, sanitized `svg`) with bounded byte/pixel limits and shared `DrawingPlacement` (`sheetId`, `row`, `column`, `offsetX`, `offsetY`, `width`, `height`, `mode: 'moveAndSize' | 'moveOnly' | 'freeFloating'`, `zIndex`, `rotation`, `flipH`, `flipV`).
  - Atomic session commands for insert/move/resize/crop/style/reorder/delete/duplicate/copy-paste of pictures, plus structural anchor adjustments on row/column insert & delete and sheet copy/delete.
- **UI & Persistence (`src/features/drawings/`, `src/features/shell/Ribbon.tsx`, `src/persistence/native/native-package.ts`)**:
  - `Insert → Illustrations → Pictures` local file picker (PNG/JPEG/WebP/SVG with SVG sanitization stripping scripts/event handlers/foreignObject/external URLs).
  - Floating picture overlay sharing z-order and geometry helpers with Charts and Python Figures: click selection, drag-to-move, 8-handle resize with aspect-ratio lock (`Shift` toggle), interactive crop handles, keyboard nudge (`Arrow`/`Shift+Arrow`) & `Delete`, and contextual `Picture Format` ribbon tab (`Crop`, `Reset Picture`, `Picture Border`, `Opacity`, `Arrange`, `Size`, `Alt Text`), restoring worksheet grid focus on `Escape`/deselect and non-dialog ribbon clicks.
  - Lossless `.exlt` v1 persistence for drawings and validated media entries within existing ZIP size budgets.
- **Verification**: Unit tests (`tests/unit/drawings.test.ts`), command & `.exlt` round-trip tests (`tests/integration/drawing-commands.test.ts`), Playwright E2E (`tests/e2e/pictures.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 2.2 — Shapes, Lines, Arrows & Text Boxes
- **Model & Commands (`src/core/drawing.ts`, `src/application/drawing-commands.ts`)**:
  - Extend `DrawingObject` with `ShapeObject` (rectangles, rounded rectangles, ovals, triangles, diamonds, stars, callouts, flowchart symbols, Text Boxes) and `ConnectorObject` (lines, straight/elbow arrows with start/end arrowheads), supporting solid/no fill, outline color/width/dash, opacity, rotation/flip, adjustment parameters, and formatted text (`text`, font family/size/bold/italic/underline/color, horizontal/vertical alignment, padding).
  - Atomic commands for insert, style update, text edit, rotation, and shape-type conversion with Undo/Redo and Copy/Cut/Paste.
- **UI & Persistence (`src/features/drawings/`, `src/features/shell/Ribbon.tsx`, `src/persistence/native/native-package.ts`)**:
  - `Insert → Illustrations → Shapes` gallery flyout and `Insert → Text → Text Box` with click-to-insert or drag-to-draw (`Shift` proportion/45° angle lock).
  - SVG-backed dark-mode and forced-colors shape/connector renderer with top rotation handle (`Shift` 15° snap), endpoint handles for lines/arrows, and inline text editor (`Enter`/double-click) that commits cleanly and restores grid focus on exit.
  - Lossless `.exlt` v1 persistence for shapes, connectors, and text formatting.
- **Verification**: Unit/integration tests for shape geometry, text editing, and `.exlt` persistence, Playwright E2E (`tests/e2e/shapes.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 2.3 — Multi-Object Selection, Grouping, Alignment & `Shape Format` Contextual Ribbon
- **Model & Commands (`src/core/drawing.ts`, `src/application/drawing-commands.ts`)**:
  - `DrawingGroupObject` (group/ungroup with relative child coordinates, nested bounds transforms, and atomic undo/redo), bulk move/resize/delete/align/distribute commands (`Left`, `Center`, `Right`, `Top`, `Middle`, `Bottom`, `Distribute Horizontally`/`Vertically`, `Snap to Grid`), and unified z-order commands (`Bring Forward`, `Bring to Front`, `Send Backward`, `Send to Back`) across pictures, shapes, text boxes, charts, and Python figures.
- **UI (`src/features/drawings/`, `src/features/shell/Ribbon.tsx`)**:
  - Multi-selection (`Ctrl`/`Shift`+click and `Select Objects` marquee), shared selection bounding box, right-click object context menu (`Cut`, `Copy`, `Edit Text`, `Group`, `Bring to Front`, `Send to Back`, `Size and Properties...`).
  - Complete `Shape Format` contextual ribbon tab (`Insert Shapes`, `Change Shape`, `Shape Styles` presets, `Shape Fill`, `Shape Outline`, `Arrange` z-order/Align/Group/Rotate, `Size` width/height/rotation/aspect-lock & placement mode) and docked `Selection Pane` (visibility toggle, rename, select, reorder across all floating objects).
- **Verification**: Integration tests for group/ungroup, align/distribute, and unified z-order, Playwright E2E (`tests/e2e/shape-format.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 2.4 — OOXML Drawings & Media Interchange (`xl/drawings/` + `xl/media/*`)
- **XLSX Import & Export (`src/persistence/xlsx/xlsx-drawings.ts`, `src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-charts.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Import `<xdr:twoCellAnchor>`, `<xdr:oneCellAnchor>`, `<xdr:absoluteAnchor>` for `<xdr:pic>`, `<xdr:sp>`, `<xdr:cxnSp>`, and `<xdr:grpSp>` alongside existing `xlsx-charts.ts` chart anchors; resolve `xl/media/*` PNG/JPEG/WebP/SVG images via `.rels` with bounded validation/sanitization and `<a:schemeClr>`+`tint` via `xlsx-colors.ts`; report only unsupported drawing constructs (SmartArt, 3D/WordArt effects, EMF/WMF, ActiveX) under `drawings`.
  - Export `xl/drawings/drawing*.xml`, `xl/drawings/_rels/drawing*.xml.rels`, `xl/media/image*.*`, `[Content_Types].xml` media entries, and worksheet `<drawing r:id="..."/>` + sheet `.rels` (coexisting with comments/VML and hyperlinks), keeping omitted chart/pivot/ink notices explicit in the reviewed loss report.
- **Verification**: XLSX drawings import/export round-trip tests (`tests/integration/xlsx-drawings.test.ts`), Playwright E2E (`tests/e2e/xlsx-files.spec.ts` or `tests/e2e/drawings-xlsx.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 2.5 — `Draw` Tab (Freehand Ink & Annotation) + Tier 2 Completion Gate
- **Model & Commands (`src/core/ink.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/application/ink-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Pure immutable `InkStroke[]` on `SheetDocument` (`id`, `tool: 'pen' | 'pencil' | 'highlighter'`, `colorRgb`, `width`, `opacity`, `points` in logical worksheet coordinates) with atomic Undo/Redo `addInkStroke`, `eraseInkStrokes`, and `clearSheetInk` commands, bounded point/stroke limits, sheet copy/delete handling, and lossless `.exlt` v1 persistence.
- **UI & Overlay (`src/features/draw/`, `src/features/shell/Ribbon.tsx`, `src/grid/`)**:
  - Dedicated `Draw` ribbon tab (`Select`, `Eraser`, `Pen`, `Pencil`, `Highlighter` with thickness/color palettes, `Clear Ink`), zoom- and freeze-aware vector stroke layer (`InkOverlay`), smooth pointer-capture stroke drawing and drag-to-erase, `Escape` returning to `Select` + grid focus, clean pointer coexistence with grid selection and floating objects, and explicit XLSX loss-report notice for native ink annotations.
- **Tier 2 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, `npm run test:performance`, `npm run test:worksheet`, Playwright E2E suites (pictures, shapes, shape-format, drawings XLSX, ink, charts, ribbon-parity), and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
