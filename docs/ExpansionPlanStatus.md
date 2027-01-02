# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–7 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Sprint Matrix — Tier 8 (What-If Analysis & Forecasting)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **8.1** | What-If Data Tables (`{=TABLE(r,c)}` / `<f t="dataTable">` import/export, `Automatic Except for Data Tables` mode w/ adopt-on-open & save-active-mode, `Data Table` dialog, `Data → Forecast` group) | Not started | Not run | — |
| **8.2** | Goal Seek (steppable solver, `Goal Seek` + `Goal Seek Status` dialogs) | Not started | Not run | — |
| **8.3** | Scenario Manager Core (`<scenarios>` round-trip, Add/Edit/Values/Show, 32-cell limit, protection) | Not started | Not run | — |
| **8.4** | Scenario Merge & Reports (`Merge Scenarios` w/ local `.xlsx`/`.exlt` picker, `Scenario Summary` & `Scenario PivotTable report`) | Not started | Not run | — |
| **8.5** | Calendar-Step `FORECAST.ETS*` Timelines & Season Detection (oracle exit criteria) | Not started | Not run | — |
| **8.6** | Forecast Sheet (`Create Forecast Worksheet` dialog) & Tier 8 Completion Gate | Not started | Not run | — |

Record exact typecheck / Vitest (files, passed, skipped, failed) / build / Playwright (per engine) counts and any unrun checks in the Verification column when a sprint completes.

## Current Baseline

Latest baseline recorded on **2026-12-28** (after Sprint 7.5 Tier 7 Completion Gate) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> `130/130` files (`3087` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed)
- `npm run build` -> exit 0 (`78` files, `47.76 MiB` uncompressed / `34.58 MiB` gzip)
- Chromium E2E Tier 7 gate -> `16/16` passed (`8/8` `pivot-tables.spec.ts` + `8/8` `xlsx-files.spec.ts`)
- `Basic-Pivot-Table-In-Excel.xlsx` -> `0` warnings (`all issues: []`), `9/9` live PivotTables (incl. `FAQ` `PivotTable7` consolidation), `Product_1` slicer live, `Ex 1 Pivot` `<formats>` currency override applied

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 6 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
