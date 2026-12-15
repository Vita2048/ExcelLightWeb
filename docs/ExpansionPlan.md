# Expansion Plan

Excel functional parity roadmap for `ExcelLightWeb`. Prior completed work (Conditional Formatting `F37`, Sparklines `F38`, Data Validation `F39`, Classic Comments `F40`, Native Cell Hyperlinks `F41`, Formula Auditing `F42`, Row/Column Grouping, Outlining & `Subtotal...` `F43`, Embedded Pictures & Shared Floating Layer `F44`, Shapes, Lines, Arrows & Text Boxes `F45`, Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` `F46`, `Draw` Tab Freehand Ink & Annotation `F47`, Multi-level Sort & AutoFilter enhancements, Paste Special, OOXML Dynamic Array records, OOXML `xl/drawings/` + `xl/media/*` interchange, workbook theme/indexed color resolution, per-sheet default dimensions, and the 504-function Phase 2 formula wave) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and open risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Tier Overview

Only the active tier (**Tier 3**) is expanded into sprints; later tiers stay high-level until scheduled.

1. **Tier 1 — Everyday Worksheet & Editing Parity** *(Completed; Sprints 1.1–1.5)*: Multi-level Sort & AutoFilter enhancements, native Cell Hyperlinks, Paste Special, Formula Auditing, and Row/Column Grouping & Outlining.
2. **Tier 2 — Visual Objects: Illustrations & Draw** *(Completed; Sprints 2.1–2.5)*: Shared floating-layer Pictures, Shapes & Text Boxes, multi-object selection/alignment/grouping/`Shape Format`/`Selection Pane`, OOXML `xl/drawings/` + `xl/media/*` import/export, and `Draw` freehand ink tab.
3. **Tier 3 — Data Analysis & Cell Content** *(Active; Section 4)*: Four sprints (`3.1`–`3.4`) covering the `Data → Data Tools → Text to Columns` delimited/fixed-width wizard, Cell Rich Text model/commands/`.exlt` v1 persistence & Canvas 2D rendering, Inline & Formula Bar rich-text editing with Ribbon/`Format Cells` sub-range formatting, and OOXML `<r>`/`<rPr>` `sharedStrings.xml` + `inlineStr` import/export.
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

## 4. Tier 3 Detailed Sprints: Data Analysis & Cell Content

### Sprint 3.1 — Text to Columns (`Data → Data Tools` Wizard & Engine)
- **Model & Commands (`src/core/text-to-columns.ts`, `src/application/data-commands.ts`)**:
  - Pure delimited splitter (Tab, Semicolon, Comma, Space, Other single custom char; `Treat consecutive delimiters as one`; text qualifier `"`, `'`, `{none}` with escaped-quote handling) and fixed-width splitter (sorted character-index break positions with auto-suggested initial breaks).
  - Per-column data format conversion: `General` (locale/custom decimal & thousands separator numeric coercion, trailing minus for negative numbers, boolean/date parsing, fallback to text — never `eval`), `Text` (verbatim text with `@` format), `Date` (`MDY`/`DMY`/`YMD`/`MYD`/`DYM`/`YDM` explicit order to Excel serial + default date format), and `Skip` (omit column).
  - Single-column source selection validation, configurable destination top-left cell, overwrite detection for non-empty target cells outside the source column, guards against merged cells / Table boundaries / spill-owned cells and `documentLimits`, and one atomic Undo/Redo session command.
- **UI (`src/features/data/TextToColumnsDialog.tsx`, `src/features/shell/Ribbon.tsx`, `src/features/shell/desktop-glyphs.ts`)**:
  - `Data → Data Tools → Text to Columns` large ribbon button; dark-mode 3-step `ModalDialog` wizard (Step 1: `Delimited` vs `Fixed width` + live source preview; Step 2: delimiter checkboxes/qualifier or interactive clickable/draggable fixed-width ruler + live column preview; Step 3: clickable preview columns with `General`/`Text`/`Date` (6 orders)/`Skip` radio controls, `Destination` input with range picker `...`, `Advanced...` decimal/thousands/trailing-minus sub-dialog, and overwrite confirmation). Restores worksheet grid focus on commit/cancel.
- **Verification**: Unit tests (`tests/unit/text-to-columns.test.ts`), command integration tests (`tests/integration/text-to-columns-commands.test.ts`), Playwright E2E (`tests/e2e/text-to-columns.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 3.2 — Cell Rich Text Model, Commands, `.exlt` v1 Persistence & Canvas 2D Rendering
- **Model, Commands & Persistence (`src/core/rich-text.ts`, `src/core/workbook.ts`, `src/core/workbook-validation.ts`, `src/core/workbook-delta.ts`, `src/application/style-commands.ts`, `src/application/editing-commands.ts`, `src/persistence/native/native-package.ts`)**:
  - Additive optional `richText?: readonly CellTextRun[]` on `CellDocument` (valid only on `kind: 'text'` cells; `content.value` remains the canonical concatenated string so formulas, sort/filter, Find/Replace, and Python `xl()` stay unaffected). `CellTextRun` (`{ text, style?: CellRunStyle }`) supporting per-run `fontFamily`, `fontSize`, `bold`, `italic`, `underline`, `doubleUnderline`, `underlineKind`, `strikethrough`, `textRgb`, `script` (`'superscript' | 'subscript'`), inheriting omitted properties from effective cell/row/column style.
  - Pure run normalization, range-style patching, and diff-preserving text updates (consistent with `src/core/shape-text-runs.ts`), bounded validation, undo/redo deltas, cell-level style propagation / Clear Formats / Copy-Paste / Format Painter / Fill semantics, and additive lossless `.exlt` v1 persistence in `sheets/<guid>.json`.
- **Canvas 2D Rendering & AutoFit (`src/grid/cell-appearance.ts`, `src/grid/draw-worksheet.ts`, `src/grid/cell-overflow.ts`, `src/grid/autofit.ts`)**:
  - Per-run Canvas 2D measurement and painting with mixed fonts/sizes/weights/colors, shared baseline alignment across mixed sizes and superscript/subscript vertical offsets, per-run underlines/double-underlines/strikethrough, dark-mode & forced-colors system palette support, multi-line wrapping across run boundaries (plus explicit `\n`), alignment/indent/shrink-to-fit/rotation/overflow across empty adjacent cells, and accurate per-run AutoFit metrics.
- **Verification**: Unit tests (`tests/unit/rich-text.test.ts`), command & `.exlt` round-trip tests (`tests/integration/rich-text-commands.test.ts`), Playwright E2E (`tests/e2e/rich-text-render.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 3.3 — Inline & Formula Bar Rich-Text Editing, Ribbon & `Format Cells` Sub-Range Formatting
- **Editors & Formatting (`src/grid/Worksheet.tsx`, `src/app/App.tsx`, `src/features/formatting/FontRibbon.tsx`, `src/features/formatting/FormatCellsDialog.tsx`, `src/application/editing-commands.ts`)**:
  - Live styled rich-text editing in both the inline cell editor and Formula Bar for text cells, preserving runs across typing/deletion/paste and tracking character selection spans.
  - Applying `Ctrl+B`/`Ctrl+I`/`Ctrl+U`, Home `Font` ribbon controls (family, size, grow/shrink, bold, italic, underline, font color), and `Format Cells → Font` (including strikethrough, superscript, subscript) to the selected character range without losing editor focus or selection; ribbon `Font` buttons reflect active/mixed state for the current selection.
  - Atomic commit storing normalized `richText` (omitting it when all runs match cell base style), clean `Escape` cancel restoring grid focus, and internal clipboard / Paste Special rich-text preservation (`All`/`Formulas` keep runs; `Values` strips runs).
- **Verification**: Integration tests for sub-range run editing & clipboard/Paste Special (`tests/integration/rich-text-editing.test.ts`), Playwright E2E (`tests/e2e/rich-text-editing.spec.ts`), `npm run typecheck`, Vitest, `npm run build`.

### Sprint 3.4 — OOXML Rich Text (`sharedStrings.xml` `<r>`/`<rPr>` & `inlineStr`) + Tier 3 Completion Gate
- **XLSX Import & Export (`src/persistence/xlsx/xlsx-import.ts`, `src/persistence/xlsx/xlsx-export.ts`, `src/persistence/xlsx/xlsx-styles.ts`, `src/persistence/xlsx/xlsx-colors.ts`, `src/persistence/xlsx/xlsx-report.ts`)**:
  - Import `<si><r><rPr>...</rPr><t xml:space="preserve">...</t></r></si>` in `xl/sharedStrings.xml` and inline `<is><r>...</r></is>` (`t="inlineStr"`), mapping `<rFont>`, `<sz>`, `<b/>`, `<i/>`, `<u val="..."/>`, `<strike/>`, `<vertAlign val="superscript|subscript"/>`, and `<color>` (RGB, `theme`+`tint`, `indexed`, `auto` via `xlsx-colors.ts`) while preserving whitespace. Report `rich-text` loss only when unsupported run features (such as phonetic `<rPh>` furigana runs) are omitted.
  - Export `CellDocument.richText` as OOXML `<si><r>...</r></si>` entries in `xl/sharedStrings.xml` with deduplication keyed by canonical text + run styles so identically worded cells with different run formatting never collide.
- **Tier 3 Completion Gate**: `npm run typecheck`, full Vitest suite (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`), `npm run build`, `npm run test:performance`, `npm run test:worksheet`, Playwright E2E suites (Text to Columns, Rich Text rendering & editing, XLSX round-trip, ribbon-parity, editing/clipboard), and doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
