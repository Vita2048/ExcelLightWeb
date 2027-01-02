# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–7 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Sprint Matrix — Tier 8 (What-If Analysis & Forecasting)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **8.1** | What-If Data Tables (`{=TABLE(r,c)}` / `<f t="dataTable">` import/export, `Automatic Except for Data Tables` mode w/ adopt-on-open & save-active-mode, `Data Table` dialog, `Data → Forecast` group) | Completed | Typecheck: exit 0; Vitest: `141/141` files (`3221` passed, `2` pre-existing skipped, `0` failed); Build: exit 0 (`48.11 MiB` / `34.66 MiB` gzip, `78` files); Playwright E2E `what-if.spec.ts`: `6/6` passed (`2/2` Chromium, `2/2` Firefox, `2/2` WebKit); Chromium `xlsx-files.spec.ts`: `8/8` passed; `lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx`: `0` warnings, live `B4:M15` (`1..144`), `<f t="dataTable">` round-trip clean; Excel `16.0 build 17932` COM oracle (`tests/parity/what-if-oracle.test.ts`): `4/4` Data Table cases passed | 2027-01-02 |
| **8.2** | Goal Seek (steppable solver, `Goal Seek` + `Goal Seek Status` dialogs) | Completed | Typecheck: exit 0; Vitest: `141/142` initial (`timeline-commands.test.ts` 5s timeout flake -> re-run `11/11` passed; `142/142` green, `3228` passed, `2` pre-existing skipped, `0` failed; `goal-seek.test.ts` `6/6`, `dialog-consistency.test.ts` `4/4`, `what-if-commands.test.ts` `7/7`); Build: exit 0 (`48.12 MiB` / `34.67 MiB` gzip, `78` files); Playwright E2E `what-if.spec.ts`: `9/9` passed (`3/3` Chromium, `3/3` Firefox, `3/3` WebKit); Excel `16.0 build 17932` COM oracle (`tests/parity/what-if-oracle.test.ts`): `7/7` Goal Seek cases passed (`11/11` total oracle file) | 2027-01-02 |
| **8.3** | Scenario Manager Core (`<scenarios>` round-trip, Add/Edit/Values/Show, 32-cell limit, protection) | Completed | Typecheck: exit 0; Vitest: `145/146` initial (`timeline-commands.test.ts` 5s timeout flake -> re-run `11/11` passed; `146/146` green, `3247` passed, `2` pre-existing skipped, `0` failed; `scenarios.test.ts` `4/4`, `scenario-commands.test.ts` `2/2`, `xlsx-scenarios.test.ts` `3/3` incl. Excel-authored fixture, `dialog-consistency.test.ts` `4/4`); Build: exit 0 (`48.14 MiB` / `34.67 MiB` gzip, `78` files); Playwright E2E `what-if.spec.ts`: `12/12` passed (`4/4` Chromium, `4/4` Firefox, `4/4` WebKit); Excel `16.0 build 17932` COM bidirectional interop verified (`excel_scenarios.xlsx` import 0 warnings + `writeXlsx` export opened cleanly in Excel COM with `COUNT=2`, matching names, `Changing=B2,D4`, comments, `Locked`, `Hidden`) | 2027-01-02 |
| **8.4** | Scenario Merge & Reports (`Merge Scenarios` w/ local `.xlsx`/`.exlt` picker, `Scenario Summary` & `Scenario PivotTable report`) | Completed | Typecheck: exit 0; Vitest: `146/146` files (`3250` passed, `2` pre-existing skipped, `0` failed; `scenarios.test.ts` `5/5`, `scenario-commands.test.ts` `3/3`, `xlsx-scenarios.test.ts` `3/3`, `dialog-consistency.test.ts` `4/4`); Build: exit 0 (`48.15 MiB` / `34.67 MiB` gzip, `78` files); Playwright E2E `what-if.spec.ts`: `15/15` passed (`5/5` Chromium, `5/5` Firefox, `5/5` WebKit); Excel `16.0` COM `CreateSummary` values verified (`105`, `105`, `280`) | 2027-01-02 |
| **8.5** | Calendar-Step `FORECAST.ETS*` Timelines & Season Detection (oracle exit criteria) | Completed | Typecheck: exit 0; Vitest: `148/148` files (`3293` passed, `2` pre-existing skipped, `0` failed; `forecast-timeline.test.ts` `5/5`, `formula-sprint-23.test.ts` `6/6`, `forecast-ets-oracle.test.ts` `38/38`, `native-formulas.test.ts` `1754` passed / `2` skipped); Build: exit 0 (`48.16 MiB` / `34.68 MiB` gzip, `78` files); Excel `16.0 build 17932` COM oracle (`tests/parity/forecast-ets-oracle.test.ts`): `38/38` passed (monthly 1st & EOM, quarterly, yearly, daily, hourly, gaps, `<30%` missing limit, duplicate aggregation 1–7) | 2027-01-02 |
| **8.6** | Forecast Sheet (`Create Forecast Worksheet` dialog) & Tier 8 Completion Gate | Completed | Typecheck: exit 0; Vitest: `150/150` files (`3297` passed, `2` pre-existing skipped, `0` failed; `forecast-sheet.test.ts`, `forecast-commands.test.ts`, `dialog-consistency.test.ts` `4/4`, `what-if-oracle.test.ts` `11/11`, `forecast-ets-oracle.test.ts` `38/38`); Build: exit 0 (`48.19 MiB` / `34.68 MiB` gzip, `78` files); Playwright E2E `what-if.spec.ts`: `18/18` passed (`6/6` Chromium, `6/6` Firefox, `6/6` WebKit — `15/15` initial + `3/3` Forecast Sheet rerun after narrowing strict-mode tab locator); Chromium `xlsx-files.spec.ts`: `8/8` passed; `lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx`: `0` warnings | 2027-01-02 |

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
