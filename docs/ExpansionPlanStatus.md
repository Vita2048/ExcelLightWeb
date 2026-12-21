# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–4 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Upcoming Sprint Matrix — Tier 5 (Interchange & Visual Completeness)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **5.1** | Allow Edit Ranges (`Review → Protect` & OOXML `<protectedRanges>`) | Planned | — | — |
| **5.2** | XLSX Export Parity: Excel Tables, User Defined Names & Live 2D Charts | Planned | — | — |
| **5.3** | XLSX Export Parity: Live PivotTables & PivotCaches | Planned | — | — |
| **5.4** | Threaded Comments (`xl/threadedComments/*.xml`) | Planned | — | — |
| **5.5** | CSV / TSV Import & Export | Planned | — | — |
| **5.6** | True 3D Drawing Effects & Extrusion Rendering | Planned | — | — |
| **5.7** | Workbook Themes & Live Re-Theming (`Page Layout → Themes`) + Tier 5 Completion Gate | Planned | — | — |

## Current Baseline

Latest baseline recorded on **2026-12-21** (after Sprint 4.5 OOXML Protection Round-Trip & Tier 4 Completion Gate) for regression comparison:

- `npm run typecheck` -> exit 0
- `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`113/113` files: `2919` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed)
- `npm run build` -> exit 0 (`73` files, `46.91 MiB` uncompressed / `34.33 MiB` gzip)
- `npm run test:performance` -> exit 0 (`8/8` passed)
- `npm run test:worksheet` -> exit 0 (`12/12` passed across Chromium, Firefox, and WebKit)
- Chromium E2E `page-layout`+`print-preview`+`protection`+`xlsx-files`+`ribbon-parity`+`editing` -> exit 0 (`30/30` passed)

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free across all Tier 5 additions.
2. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
3. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
