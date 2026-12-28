# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–5 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Upcoming Sprint Matrix — Tier 6 (PivotTable Interaction, Options & Layout Parity)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **6.1** | Direct Caption Editing (`rowHeaderCaption` / `colHeaderCaption`) & Outer `Values` Ordering (`Σ Values` chip) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`3063` passed, `2` skipped, `0` failed); Build: exit 0 (`47.59 MiB` / `34.54 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `7/7` passed (`performance.spec.ts`: `2/2` passed) | 2026-12-28 |
| **6.2** | Excel PivotTable Context Menu (submenus + existing commands/dialogs) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`3063` passed, `2` skipped, `0` failed); Build: exit 0 (`47.60 MiB` / `34.54 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `8/8` passed (`performance.spec.ts`: `2/2` passed) | 2026-12-28 |
| **6.3** | 6-Tab PivotTable Options Dialog (working options incl. `Merge and center cells with labels`) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`3068` passed, `2` skipped, `0` failed); Build: exit 0 (`47.63 MiB` / `34.55 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `8/8` passed (`7/8` initial + fixed selector retry `1/1`) | 2026-12-28 |
| **6.4** | Preserve Cell Formatting on Update (`preserveFormatting` logical style overrides) | Completed | Typecheck: exit 0; Vitest: `129/129` files (`128/129` initial + `pivot-engine.test.ts` `17/17` after fixing duplicate-label assertion -> `3071` passed, `2` skipped, `0` failed); Build: exit 0 (`47.64 MiB` / `34.55 MiB` gzip, `78` files); Chromium E2E `pivot-tables.spec.ts`: `8/8` passed | 2026-12-28 |
| **6.5** | PivotTable Visual Style Polish & Tier 6 Completion Gate | Completed | Typecheck: exit 0; Vitest: `129/129` files (`3072` passed, `2` skipped, `0` failed); Build: exit 0 (`47.64 MiB` / `34.55 MiB` gzip, `78` files); Chromium E2E: `16/16` passed (`8/8` `pivot-tables.spec.ts` + `8/8` `xlsx-files.spec.ts`); `PivotTables.xlsx`: `0` pivot warnings, `10/10` tabs evaluated cleanly | 2026-12-28 |

## Current Baseline

Latest baseline recorded on **2026-12-25** (after Sprint 5.7 Workbook Themes & Live Re-Theming + `.wdp` JPEG XR WASM decoder) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> `127/127` files (`2998` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `xlsx-export.test.ts` + `xlsx-theme.test.ts` re-run `15/15` passed after `fontId !== 0` fix for default Normal font)
- `npm run build` -> exit 0 (`77` files, `47.33 MiB` uncompressed / `34.46 MiB` gzip; includes lazy-loaded `dist/wasm/jxr/` `jxr-decoder.wasm` + `jxr-decoder.js` + `LICENSE.jxrlib`)
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run --config vitest.performance.config.ts` -> exit 0 (`8/8` passed in `31.21s`)
- Chromium E2E Tier 5 gate -> `24/24` passed (`1/1` `themes.spec.ts`, `1/1` `page-layout.spec.ts`, `2/2` `drawings-3d.spec.ts`, `1/1` `drawings-xlsx.spec.ts`, `9/9` `xlsx-files.spec.ts`, `2/2` `csv-files.spec.ts`, `7/7` `protection.spec.ts`, `1/1` `formula-defined-names.spec.ts`, plus `1/1` `pictures.spec.ts` run prior to Sprint 5.7)
- `npm run test:worksheet` -> timed out waiting on `config.webServer` (60s) (prior Sprint 4.5 baseline: `12/12` passed across Chromium, Firefox, and WebKit)

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 6 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
