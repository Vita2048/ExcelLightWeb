# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Completed work (`F01`–`F49`, the 504-function Phase 2 formula wave, OOXML Dynamic Arrays, OOXML `xl/drawings/` + `xl/media/*` interchange, workbook theme/indexed color resolution, and per-sheet default dimensions) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Completed Sprint Matrix — Tier 3 (Data Analysis & Cell Content)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **3.1** | Text to Columns (`Data → Data Tools` Wizard & Engine) | Done | `typecheck` exit 0; `vitest run` (`101/101` files, `2832` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files); Chromium E2E `text-to-columns`+`flash-fill`+`ribbon-parity` (`10/10` passed) | 2026-12-15 |
| **3.2** | Cell Rich Text Model, Commands, `.exlt` v1 Persistence & Canvas 2D Rendering | Done | `typecheck` exit 0; `vitest run` (`103/103` files, `2840` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files); Chromium E2E `rich-text-render`+`text-to-columns`+`appearance` (`11/11` passed) | 2026-12-15 |
| **3.3** | Inline & Formula Bar Rich-Text Editing, Ribbon & `Format Cells` Sub-Range Formatting | Done | `typecheck` exit 0; `vitest run` (`104/104` files, `2844` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files); Chromium E2E `rich-text-editing`+`editing` (`13/13` passed) | 2026-12-18 |
| **3.4** | OOXML Rich Text (`sharedStrings.xml` `<r>`/`<rPr>` & `inlineStr`) + Tier 3 Completion Gate | Done | `typecheck` exit 0; `vitest run` (`105/105` files, `2847` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.57 MiB` uncompressed / `34.25 MiB` gzip); `npm run test:performance` exit 0 (`8/8` passed); `npm run test:worksheet` exit 0 (`12/12` passed across Chromium, Firefox, and WebKit); Chromium E2E `text-to-columns`+`rich-text-render`+`rich-text-editing`+`xlsx-files`+`ribbon-parity`+`editing` (`25/25` passed) | 2026-12-18 |

## Completed Sprint Matrix — Tier 2 (Visual Objects: Illustrations & Draw)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **2.1** | Shared Floating Layer, Pictures (`Insert → Pictures`) & `.exlt` v1 Media Persistence | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2782` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `pictures`+`ribbon-parity` (`7/7` passed) | 2026-12-13 |
| **2.2** | Shapes, Lines, Arrows & Text Boxes | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2789` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `shapes`+`pictures` (`3/3` passed); WebKit E2E `shapes` (`2/2` passed); `ribbon-parity`+`alignment` Chromium (`12/12` passed prior to final drag/z-order fix) | 2026-12-14 |
| **2.3** | Multi-Object Selection, Grouping, Alignment & `Shape Format` Contextual Ribbon | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2796` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `shape-format`+`shapes`+`pictures`+`ribbon-parity` (`12/12` passed); WebKit E2E `shape-format` (`3/3` passed) | 2026-12-14 |
| **2.4** | OOXML Drawings & Media Interchange (`xl/drawings/` + `xl/media/*`) | Done | `typecheck` exit 0; `vitest run` (`96/96` files, `2809` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `drawings-xlsx`+`xlsx-files` (`3/3` passed) | 2026-12-14 |
| **2.5** | `Draw` Tab (Freehand Ink & Annotation) + Tier 2 Completion Gate & UX/Perf/Parity Polish | Done | `typecheck` exit 0; `vitest run` (`99/99` files, `2823` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files); Chromium E2E `ink`+`pictures`+`shapes`+`shape-format`+`charts` (`17/17` passed) + prior `drawings-xlsx`+`ribbon-parity` | 2026-12-15 |

## Completed Sprint Matrix — Tier 1 (Everyday Worksheet & Editing Parity)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Multi-level Sort & AutoFilter Enhancements | Done | `typecheck` exit 0; `vitest run` (`87/87` files, `2726` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `data-sort-filter`+`xlsx-files` (`10/10` passed) | 2026-12-08 |
| **1.2** | Native Cell Hyperlinks (`Ctrl+K`, `<hyperlinks>`) | Done | `typecheck` exit 0; `vitest run` (`89/89` files, `2734` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `hyperlinks`+`xlsx-files` (`5/5` passed) | 2026-12-08 |
| **1.3** | Paste Special Dialog & Operations | Done | `typecheck` exit 0; `vitest run` (`89/89` files, `2742` passed, `2` skipped, `0` failed); `npm run build` exit 0; cross-browser E2E `paste-special` (`21/21` passed across Chromium/Firefox/WebKit); Chromium E2E `editing` (`10/10` passed) | 2026-12-09 |
| **1.4** | Formula Auditing (`Trace Precedents`/`Dependents`, `Evaluate Formula`, `Watch Window`) | Done | `typecheck` exit 0; `vitest run` (`90/90` files, `2748` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `formula-auditing`+`formulas`+`ribbon-parity` (`15/15` passed) | 2026-12-09 |
| **1.5** | Row/Column Grouping & Outlining + Tier 1 Gate | Done | `typecheck` exit 0; `vitest run` (`93/93` files, `2764` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `outline`+`data-sort-filter` (`10/10` passed on current build) | 2026-12-13 |

## Completed Baseline Verification Ledger

- **Date**: 2026-12-18 (Sprint 3.4 — OOXML rich text import/export and the Tier 3 completion gate)
- **Commands Run**:
  - `npm run typecheck` (`tsc --noEmit -p tsconfig.model.json && tsc --noEmit`) -> exit 0 (also re-run inside `npm run build`).
  - `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`105/105` files: `2847` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed).
  - `npm run build` -> exit 0 (`73` files, `46.57 MiB` uncompressed / `34.25 MiB` gzip).
  - `npm run test:performance` -> exit 0 (`tests/performance/workbook-stress.test.ts`: `8` passed, `0` failed).
  - `npm run test:worksheet` -> exit 0 (`12/12` passed: Chromium, Firefox, and WebKit).
  - `npx playwright test tests/e2e/text-to-columns.spec.ts tests/e2e/rich-text-render.spec.ts tests/e2e/rich-text-editing.spec.ts tests/e2e/xlsx-files.spec.ts tests/e2e/ribbon-parity.spec.ts tests/e2e/editing.spec.ts --project=chromium` -> exit 0 (`25/25` passed).
  - *Not re-run in this pass*: the remaining Playwright E2E specs outside that list, and Firefox/WebKit for those six specs. Firefox did launch for `npm run test:worksheet`.
- **Completed Capabilities Summary**:
  - Core grid, native formula engine (`504` functions synced against Excel `16.0` build `17932` COM oracle), Pyodide `=PY` runtime, Excel Tables, PivotTables & PivotCharts, 39 chart subtypes, Conditional Formatting (`F37`), Sparklines (`F38`), Data Validation (`F39`), Flash Fill & Remove Duplicates, Text to Columns (`F48`), Cell Rich Text model, inline and formula-bar editing, commands, `.exlt` v1 persistence, Canvas 2D rendering & AutoFit, and OOXML `<r>`/`<rPr>` shared-string and inline-string import/export (`F49`), Classic Cell Comments + `File → Account` author (`F40`), Native Cell Hyperlinks (`F41`), Formula Auditing (`F42`), Row/Column Grouping, Outlining & `Subtotal...` (`F43`), Embedded Pictures & Shared Floating Layer (`F44`), Shapes, Lines, Arrows & Text Boxes (`F45`), Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` (`F46`), OOXML `xl/drawings/` + `xl/media/*` Import & Export (Sprint 2.4), `Draw` Tab Freehand Ink & Annotation, Ink Context Menu, Docked `Format Ink` Pane & Contextual `Shape Format` Ink Integration (`F47`), Multi-level Sort & AutoFilter enhancements (Sprint 1.1), Paste Special dialog & operations (Sprint 1.3), OOXML `xl/theme/theme1.xml` + indexed color resolution, and custom `<sheetFormatPr>` sheet default dimensions.

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 1–5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
