# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–6 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Upcoming Sprint Matrix — Tier 7 (Advanced PivotTable Analytics, Slicers & Consolidation)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **7.1** | Value-Sort Import (`<autoSortScope>`) & Label/Value/Top-N Pivot Filters | Completed | Typecheck: exit 0; Vitest: `129/129` files (`3076` passed, `2` skipped, `0` failed); Build: exit 0 (`47.66 MiB` / `34.56 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `8/8` passed (`7/8` initial + compact filter row re-run `1/1`); `Basic-Pivot-Table-In-Excel.xlsx`: `Basic Pivot 1` & `Ex 1 Pivot` sorted desc by `Sum of Sales`, `Basic Pivot 2` filtered to Top 5 (`7` rows) | 2026-12-28 |
| **7.2** | PivotTable Calculated Fields (`<cacheField formula="...">`) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`128/129` initial + `pivot-engine.test.ts` `20/20` after fixing test `columns: []`/float tolerance -> `3079` passed, `2` skipped, `0` failed); Build: exit 0 (`47.67 MiB` / `34.56 MiB` gzip, `78` files); `Ex 1 Pivot` `Profit%` matches Excel cached XML exactly (CA `0.12979737440810807`, NY `0.12330587295932202`, IL `0.1244965513924498`, TX `0.3016547823640325`) | 2026-12-28 |
| **7.3** | Date & Numeric Field Grouping (`<fieldGroup><rangePr>`) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`127/129` initial + `pivot-engine.test.ts` `21/21` & `xlsx-pivots-export.test.ts` `10/10` after fixes -> `3082` passed, `2` skipped, `0` failed); Build: exit 0 (`47.68 MiB` / `34.56 MiB` gzip, `78` files); `Ex 1 Pivot 2` renders `30×3` `Years` (`2020`–`2022`) + chronological `Months` outline | 2026-12-28 |
| **7.4** | Native PivotTable Slicers (`xl/slicers/` & `xl/slicerCaches/`) | Completed | Typecheck: exit 0; Vitest: `130/130` files (`3083` passed, `2` skipped, `0` failed); Build: exit 0 (`47.71 MiB` / `34.57 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `8/8` passed; `Basic-Pivot-Table-In-Excel.xlsx`: `Product_1` slicer imported (`selectedItems: ["Potato Chips"]`, `PivotTable5` filtered to `19×3`, `Grand Total: 1651.77`, `drawings` warning cleared) | 2026-12-28 |
| **7.5** | Multiple Consolidation Ranges & Tier 7 Completion Gate | Planned | — | — |

## Current Baseline

Latest baseline recorded on **2026-12-28** (after Sprint 6.5 Tier 6 Completion Gate + `draw-worksheet.ts` `save()`/`restore()` fix) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> `129/129` files (`3072` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `draw-worksheet-cache.test.ts` `8/8` passed after `save()`/`restore()` fix)
- `npm run build` -> exit 0 (`78` files, `47.64 MiB` uncompressed / `34.55 MiB` gzip)
- Chromium E2E Tier 6 gate -> `16/16` passed (`8/8` `pivot-tables.spec.ts` + `8/8` `xlsx-files.spec.ts`)
- `PivotTables.xlsx` -> `0` pivot warnings, `10/10` tabs evaluated cleanly (`pvt1`, `pvt2`, `pvt3` preserve name `'pvt'`; `pvtHideSubTotals` verified)

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 6 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
