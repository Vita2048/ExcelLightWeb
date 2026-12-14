# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Completed work (`F01`–`F42`, the 504-function Phase 2 formula wave, OOXML Dynamic Arrays, workbook theme/indexed color resolution, and per-sheet default dimensions) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Active Sprint Matrix — Tier 2 (Visual Objects: Illustrations & Draw)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **2.1** | Shared Floating Layer, Pictures (`Insert → Pictures`) & `.exlt` v1 Media Persistence | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2782` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `pictures`+`ribbon-parity` (`7/7` passed) | 2026-12-13 |
| **2.2** | Shapes, Lines, Arrows & Text Boxes | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2789` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `shapes`+`pictures` (`3/3` passed); WebKit E2E `shapes` (`2/2` passed); `ribbon-parity`+`alignment` Chromium (`12/12` passed prior to final drag/z-order fix) | 2026-12-14 |
| **2.3** | Multi-Object Selection, Grouping, Alignment & `Shape Format` Contextual Ribbon | Done | `typecheck` exit 0; `vitest run` (`95/95` files, `2796` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `shape-format`+`shapes`+`pictures`+`ribbon-parity` (`12/12` passed); WebKit E2E `shape-format` (`3/3` passed) | 2026-12-14 |
| **2.4** | OOXML Drawings & Media Interchange (`xl/drawings/` + `xl/media/*`) | Done | `typecheck` exit 0; `vitest run` (`96/96` files, `2809` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `drawings-xlsx`+`xlsx-files` (`3/3` passed) | 2026-12-14 |
| **2.5** | `Draw` Tab (Freehand Ink & Annotation) + Tier 2 Completion Gate | Pending | — | — |

## Completed Sprint Matrix — Tier 1 (Everyday Worksheet & Editing Parity)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Multi-level Sort & AutoFilter Enhancements | Done | `typecheck` exit 0; `vitest run` (`87/87` files, `2726` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `data-sort-filter`+`xlsx-files` (`10/10` passed) | 2026-12-08 |
| **1.2** | Native Cell Hyperlinks (`Ctrl+K`, `<hyperlinks>`) | Done | `typecheck` exit 0; `vitest run` (`89/89` files, `2734` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `hyperlinks`+`xlsx-files` (`5/5` passed) | 2026-12-08 |
| **1.3** | Paste Special Dialog & Operations | Done | `typecheck` exit 0; `vitest run` (`89/89` files, `2742` passed, `2` skipped, `0` failed); `npm run build` exit 0; cross-browser E2E `paste-special` (`21/21` passed across Chromium/Firefox/WebKit); Chromium E2E `editing` (`10/10` passed) | 2026-12-09 |
| **1.4** | Formula Auditing (`Trace Precedents`/`Dependents`, `Evaluate Formula`, `Watch Window`) | Done | `typecheck` exit 0; `vitest run` (`90/90` files, `2748` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `formula-auditing`+`formulas`+`ribbon-parity` (`15/15` passed) | 2026-12-09 |
| **1.5** | Row/Column Grouping & Outlining + Tier 1 Gate | Done | `typecheck` exit 0; `vitest run` (`93/93` files, `2764` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `outline`+`data-sort-filter` (`10/10` passed on current build) | 2026-12-13 |

## Completed Baseline Verification Ledger

- **Date**: 2026-12-14 (Sprint 2.4 — OOXML Drawings & Media Interchange `xl/drawings/` + `xl/media/*`)
- **Commands Run**:
  - `npm run typecheck` (`tsc --noEmit -p tsconfig.model.json && tsc --noEmit`) -> exit 0.
  - `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`96/96` files: `2809` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed).
  - `npm run build` -> exit 0 (`73` files, `46.38 MiB` uncompressed / `34.21 MiB` gzip).
  - `npx playwright test tests/e2e/drawings-xlsx.spec.ts tests/e2e/xlsx-files.spec.ts --project=chromium` -> exit 0 (`3/3` passed).
  - *Earlier in Sprint 2.3 (2026-12-14)*: Chromium E2E `shape-format`, `shapes`, `pictures`, `ribbon-parity` (`12/12`) and WebKit E2E `shape-format` (`3/3`) passed; *Earlier in Tier 1 Gate (2026-12-13)*: Chromium E2E `outline`, `data-sort-filter`, `names-tables`, `editing`, `vitest.performance.config.ts` (`8/8`), and `test:worksheet` Chromium+WebKit (`8/8`) passed; *not re-run in this pass*: Firefox Playwright suites (local Firefox fails to launch on this Windows machine per [Known-Issues.md](Known-Issues.md)), WebKit E2E suites, and remaining `tests/e2e/*.spec.ts` files.
- **Completed Capabilities Summary**:
  - Core grid, native formula engine (`504` functions synced against Excel `16.0` build `17932` COM oracle), Pyodide `=PY` runtime, Excel Tables, PivotTables & PivotCharts, 39 chart subtypes, Conditional Formatting (`F37`), Sparklines (`F38`), Data Validation (`F39`), Flash Fill & Remove Duplicates, Classic Cell Comments + `File → Account` author (`F40`), Native Cell Hyperlinks (`F41`), Formula Auditing (`F42`), Row/Column Grouping, Outlining & `Subtotal...` (`F43`), Embedded Pictures & Shared Floating Layer (`F44`), Shapes, Lines, Arrows & Text Boxes (`F45`), Contextual `Shape Format` Ribbon, Multi-Object Arrange, `Select Objects` Marquee & Docked `Selection Pane` (`F46`), OOXML `xl/drawings/` + `xl/media/*` Import & Export (Sprint 2.4), Multi-level Sort & AutoFilter enhancements (Sprint 1.1), Paste Special dialog & operations (Sprint 1.3), OOXML `xl/theme/theme1.xml` + indexed color resolution, and custom `<sheetFormatPr>` sheet default dimensions.

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 1–5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
