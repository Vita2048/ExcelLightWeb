# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–4 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Upcoming Sprint Matrix — Tier 5 (Interchange & Visual Completeness)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **5.1** | Allow Edit Ranges (`Review → Protect` & OOXML `<protectedRanges>`) | Completed | Typecheck: exit 0; Vitest: `114/114` files (`2926` passed, `2` skipped, `0` failed); Build: exit 0 (`46.94 MiB` / `34.34 MiB` gzip, `73` files); Chromium E2E `protection.spec.ts`: `7/7` passed | 2026-12-21 |
| **5.2** | Formula & Spill-Range Defined Names (`WorkbookName.formula`, `_xlfn.ANCHORARRAY(...)`, Named `LAMBDA`s) | Completed | Typecheck: exit 0; Vitest: `117/117` files (`2940` passed, `2` skipped, `0` failed); Build: exit 0 (`46.96 MiB` / `34.34 MiB` gzip, `73` files); Chromium E2E `formula-defined-names.spec.ts`: `1/1` passed | 2026-12-22 |
| **5.3** | XLSX Export Parity: Excel Tables, User Defined Names & Live 2D Charts | Completed | Typecheck: exit 0; Vitest: `119/119` files (`2948` passed, `2` skipped, `0` failed); Build: exit 0 (`46.97 MiB` / `34.35 MiB` gzip, `73` files); Chromium E2E `xlsx-files.spec.ts`: `7/7` passed; `drawings-xlsx.spec.ts`: `1/1` passed | 2026-12-22 |
| **5.4** | XLSX Export Parity: Live PivotTables & PivotCaches + `File → Export` Backstage page | Completed | Typecheck: exit 0; Vitest: `120/120` files (`2952` passed, `2` skipped, `0` failed; `xlsx-export.test.ts` updated for live pivot re-materialization and re-run `12/12` passed); Build: exit 0 (`46.99 MiB` / `34.35 MiB` gzip, `73` files); Chromium E2E: `25/25` passed (`16/16` `files.spec.ts`, `8/8` `xlsx-files.spec.ts`, `1/1` `drawings-xlsx.spec.ts`) | 2026-12-22 |
| **5.5** | CSV / TSV Import & Export | Completed | Typecheck: exit 0; Vitest: `121/121` files (`2968` passed, `2` skipped, `0` failed); Build: exit 0 (`47.01 MiB` / `34.36 MiB` gzip, `73` files); Chromium E2E: `18/18` passed (`2/2` `csv-files.spec.ts`, `16/16` `files.spec.ts`; prior run: `8/8` `xlsx-files.spec.ts`) | 2026-12-25 |
| **5.6** | True 3D Drawing Effects & Extrusion Rendering | Planned | — | — |
| **5.7** | Workbook Themes & Live Re-Theming (`Page Layout → Themes`) + Tier 5 Completion Gate | Planned | — | — |

## Current Baseline

Latest baseline recorded on **2026-12-25** (after Sprint 5.5 CSV / TSV Import & Export; Threaded Comments removed from Tier 5 and CSV exclusion lifted in [Features.md](Features.md) / [Known-Issues.md](Known-Issues.md)) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> `121/121` files (`2968` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed)
- `npm run build` -> exit 0 (`73` files, `47.01 MiB` uncompressed / `34.36 MiB` gzip)
- `npx playwright test tests/e2e/csv-files.spec.ts tests/e2e/files.spec.ts --project=chromium` -> exit 0 (`18/18` passed: `2/2` `csv-files.spec.ts`, `16/16` `files.spec.ts`; `xlsx-files.spec.ts` unrun after the latest CSV hang fix, prior run: `8/8` passed)
- `npx playwright test tests/e2e/drawings-xlsx.spec.ts --project=chromium` -> unrun (prior Sprint 5.4 baseline: `1/1` passed)
- `npx playwright test tests/e2e/formula-defined-names.spec.ts --project=chromium` -> unrun (prior Sprint 5.2 baseline: `1/1` passed)
- `npx playwright test tests/e2e/outline.spec.ts --project=chromium` -> unrun (prior Sprint 5.2 baseline: `4/4` passed)
- `npx playwright test tests/e2e/protection.spec.ts --project=chromium` -> unrun (prior Sprint 5.2 baseline: `7/7` passed)
- `npx playwright test tests/e2e/cse-arrays.spec.ts --project=chromium` -> unrun (prior Sprint 5.2 baseline: `1/1` passed)
- `npm run test:performance` -> unrun (prior Sprint 4.5 baseline: `8/8` passed)
- `npm run test:worksheet` -> unrun (prior Sprint 4.5 baseline: `12/12` passed across Chromium, Firefox, and WebKit)

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
