# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Tiers 1–8 are complete and documented in [Features.md](Features.md) and [Architecture.md](Architecture.md).

## Sprint Matrix — Future Tiers

### Tier 9 — 3D Charts (Option A — Pure SVG Projection)

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **9.1** | 3D Chart Model, OOXML Import/Export (`pie3D`, `bar3D`/`column3D`, `line3D`, `area3D`, `<c:view3D>`, `<c:serAx>`) & SVG Projection Engine | Done | `typecheck` exit 0; Vitest targeted `5/5` files (`74/74` passed: `charts-3d.test.ts` 10, `xlsx-charts-3d.test.ts` 9, `hierarchy-charts.test.ts` 4, `xlsx-export.test.ts` 14, `xlsx-import.test.ts` 37); Tier A COM audit `withStructureDiffs: 0`, `43` clean, `12,888/12,932` (`99.66%`); `build` exit 0 | 2027-01-02 |
| **9.2** | Insert Chart & Format Pane 3D Controls, Print/PDF Vector Parity & Tier 9 Completion Gate | Done | `typecheck` exit 0; full Vitest `154/154` files (`3,328` passed, `2` pre-existing skipped, `timeline-commands.test.ts` 5s flake passed `11/11` isolated); `build` exit 0 (`48.23 MiB` / `34.69 MiB` gzip, `78` files); Playwright `charts-3d.spec.ts` `3/3` (Chromium/Firefox/WebKit), `charts.spec.ts` `7/7` (Chromium); Tier A COM audit `withStructureDiffs: 0`, `43` clean, `12,888/12,932` (`99.66%`) | 2027-01-02 |

### Tier 10 — Background Formula Error Checking

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **10.1** | Pure Error-Checking Engine (9 Excel rules), Viewport-Scoped Grid Indicators & Excel COM `Range.Errors` Oracle | Not started | Not run | — |
| **10.2** | Quick-Fix Actions, Per-Rule `File → Options` Toggles, OOXML `<ignoredErrors>` Round-Trip & Tier 10 Completion Gate | Not started | Not run | — |

Record exact typecheck / Vitest (files, passed, skipped, failed) / build / Playwright (per engine) counts and any unrun checks in the Verification column when a sprint completes.

## Current Baseline

Latest verified baseline recorded on **2027-01-02** (post-Tier 8 + Tier A COM corpus fixes + legacy `@` implicit intersection + hierarchy chart layout) for regression comparison:

- `npm run typecheck` -> exit 0
- Full Vitest (`node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`) -> `149/151` initial (`xlsx-import.test.ts` updated expectation + `timeline-commands.test.ts` 5s timeout flake -> targeted re-run `3/3` files, `54/54` passed; `3303` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed)
- `npm run build` -> exit 0 (`78` files, `48.20 MiB` uncompressed / `34.69 MiB` gzip)
- Tier 8 Playwright E2E `what-if.spec.ts` -> `18/18` passed (`6/6` Chromium, `6/6` Firefox, `6/6` WebKit)
- Tier A Excel `16.0 build 17932` COM corpus audit (`scripts/audit-xlsx-corpus.mjs`, 60 files) -> `12,888 / 12,932` formulas matched (`99.66%`), `41` completely clean files, `0` import/export failures, `2` Excel-rejected files, `2` 3D-chart structure diffs

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core`, `src/application`, `src/charts/layout/projection-3d.ts`, and `src/calculation/error-checking.ts` must stay DOM/React-free.
2. **3D SVG painter's-algorithm depth sorting & renderer contract**: Complex overlapping 3D bars/area bands must sort back-to-front cleanly without Z-fighting; keep `ChartCanvasProps` renderer-agnostic so Option B (lazy-loaded Three.js/WebGL) remains a drop-in upgrade.
3. **Error-checking performance on large sheets**: Scanning 10k–200k cells synchronously on every edit would violate the 50 ms main-thread budget; evaluation MUST stay viewport-scoped and derived.
4. **Excel COM oracle tolerances & M365 `GROUPBY` baseline**: Distribution/regression/ETS/Bessel/iterative yield tolerances match [Known-Issues.md](Known-Issues.md); Excel `16.0.17932` returns `#NAME?` for `GROUPBY`/`PIVOTBY`/`PERCENTOF`/`TRIMRANGE`/`REGEX*`.
5. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL (`c:/...` vs `C:/...`). Run the identical suite via `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run`.
