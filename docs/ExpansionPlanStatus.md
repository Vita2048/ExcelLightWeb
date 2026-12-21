# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–3 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Upcoming Sprint Matrix — Tier 4 (Print & Protection)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **4.1** | Page Setup Model, Commands, `.exlt` v1 Persistence & `Page Layout` Ribbon Tab | Done | `typecheck` exit 0; `vitest run` (`107/107` files, `2869` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.73 MiB` uncompressed / `34.28 MiB` gzip); Chromium E2E `page-layout`+`ribbon-parity` (`7/7` passed) | 2026-12-20 |
| **4.2** | Page Break Preview, Print Preview & Browser Print / Export to PDF | Done | `typecheck` exit 0; `vitest run` (`108/108` files, `2877` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.78 MiB` uncompressed / `34.29 MiB` gzip); Chromium E2E `page-layout`+`ribbon-parity`+`files` (`23/23` passed) + `print-preview` (`2/2` passed after Backstage focus restore) | 2026-12-20 |
| **4.3** | OOXML Page Setup, Breaks & Print Titles Interchange (`xlsx-import.ts`, `xlsx-export.ts`) | Done | `typecheck` exit 0; `vitest run` (`109/109` files, `2890` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.85 MiB` uncompressed / `34.31 MiB` gzip); Chromium E2E `xlsx-files` (`3/3` passed) | 2026-12-20 |
| **4.4** | Cell Protection Flags, Sheet & Workbook Protection Model, Commands & UI Enforcement (`Review → Protect`) | Done | `typecheck` exit 0; `vitest run` (`111/111` files, `2911` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.90 MiB` uncompressed / `34.33 MiB` gzip); Chromium E2E `protection`+`dynamic-arrays`+`ribbon-parity` (`12/12` passed) | 2026-12-21 |
| **4.5** | OOXML `<sheetProtection>`, `<workbookProtection>` & Cell `<protection>` Round-Trip + Tier 4 Completion Gate | Done | `typecheck` exit 0; `vitest run` (`113/113` files, `2919` passed, `2` skipped, `0` failed); `npm run build` exit 0 (`73` files, `46.91 MiB` uncompressed / `34.33 MiB` gzip); `test:performance` (`8/8` passed); `test:worksheet` (`12/12` passed across Chromium, Firefox, and WebKit); Chromium E2E `page-layout`+`print-preview`+`protection`+`xlsx-files`+`ribbon-parity`+`editing` (`30/30` passed) | 2026-12-21 |

## Current Baseline

Latest baseline recorded on **2026-12-21** (after Sprint 4.5 OOXML Protection Round-Trip & Tier 4 Completion Gate) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`113/113` files: `2919` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed)
- `npm run build` -> exit 0 (`73` files, `46.91 MiB` uncompressed / `34.33 MiB` gzip)
- `npm run test:performance` -> exit 0 (`8/8` passed)
- `npm run test:worksheet` -> exit 0 (`12/12` passed across Chromium, Firefox, and WebKit)
- Chromium E2E `page-layout`+`print-preview`+`protection`+`xlsx-files`+`ribbon-parity`+`editing` -> exit 0 (`30/30` passed)

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 4–5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
