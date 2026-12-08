# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Completed work (`F01`–`F40`, the 504-function Phase 2 formula wave, OOXML Dynamic Arrays, workbook theme/indexed color resolution, and per-sheet default dimensions) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Active Sprint Matrix — Tier 1 (Everyday Worksheet & Editing Parity)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Multi-level Sort & AutoFilter Enhancements | Done | `typecheck` exit 0; `vitest run` (`87/87` files, `2726` passed, `2` skipped, `0` failed); `npm run build` exit 0; Chromium E2E `data-sort-filter`+`xlsx-files` (`10/10` passed) | 2026-12-08 |
| **1.2** | Native Cell Hyperlinks (`Ctrl+K`, `<hyperlinks>`) | Not started | — | — |
| **1.3** | Paste Special Dialog & Operations | Not started | — | — |
| **1.4** | Formula Auditing (`Trace Precedents`/`Dependents`, `Evaluate Formula`, `Watch Window`) | Not started | — | — |
| **1.5** | Row/Column Grouping & Outlining + Tier 1 Gate | Not started | — | — |

## Completed Baseline Verification Ledger

- **Date**: 2026-12-08 (Sprint 1.1 — Multi-level Sort, Conditional Formatting Icon / Color / Custom List (`NEW LIST`) Sort, Range/Table `sortState` Memory & Header Arrows, OOXML `<sortState>` / `<autoFilter>` interchange)
- **Commands Run**:
  - `npm run typecheck` (`tsc --noEmit -p tsconfig.model.json && tsc --noEmit`) -> exit 0.
  - `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`87/87` files: `2726` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed).
  - `npm run build` -> exit 0 (`73` files, `45.72 MiB` uncompressed / `34.06 MiB` gzip).
  - `$env:PLAYWRIGHT_TEST_PORT='4179'; npm run test:e2e -- tests/e2e/data-sort-filter.spec.ts tests/e2e/xlsx-files.spec.ts --project=chromium` -> exit 0 (`10/10` passed).
  - *Not re-run in this pass*: remaining Playwright specs under `tests/e2e/`, Firefox/WebKit full `tests/e2e/`, `npm run test:worksheet`, and `npm run test:performance` (last passed cleanly prior to Sprint 1.1).
- **Completed Capabilities Summary**:
  - Core grid, native formula engine (`504` functions synced against Excel `16.0` build `17932` COM oracle), Pyodide `=PY` runtime, Excel Tables, PivotTables & PivotCharts, 39 chart subtypes, Conditional Formatting (`F37`), Sparklines (`F38`), Data Validation (`F39`), Flash Fill & Remove Duplicates, Classic Cell Comments + `File → Account` author (`F40`), OOXML `xl/theme/theme1.xml` + indexed color resolution, and custom `<sheetFormatPr>` sheet default dimensions.

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 1–5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
