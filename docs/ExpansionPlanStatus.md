# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Completed Data Validation (`F39`), Conditional Formatting (`F37`), Sparklines (`F38`), and OOXML Dynamic Array records are documented in [Features.md](Features.md).

## Sprint Matrix

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **2.1** | Extended Math, Trigonometry, Matrix & 365 Grouping | Done | `npm run check` exit 0 (`78/78` files, `1968` passed, `2` skipped, `0` failed) | 2026-12-03 |
| **2.2** | Engineering Functions | Done | `npm run check` exit 0 (`79/79` files, `2107` passed, `2` skipped, `0` failed) | 2026-12-03 |
| **2.3** | Statistical Distributions, Hypothesis Tests, Regression & ETS Forecasting | Done | `vitest run` exit 0 (`80/80` files, `2302` passed, `2` skipped, `0` failed); typecheck and production build exit 0 | 2026-12-03 |
| **2.4** | Extended Financial Functions | Done | `vitest run` exit 0 (`81/81` files, `2473` passed, `2` skipped, `0` failed); typecheck and production build exit 0 | 2026-12-03 |
| **2.5** | Database, Regex, Extended Text/Info, Compatibility Aliases & Phase 2 gate | Done | `vitest run` exit 0 (`82/82` files, `2676` passed, `2` skipped, `0` failed); typecheck & build exit 0; `test:performance` (`8/8`); `test:worksheet` (`12/12`); Chromium E2E (`133/133`); Firefox+WebKit `formulas`+`ribbon-parity` (`17` passed, `1` flaky) | 2026-12-04 |

## Latest Verification Ledger

- **Date**: 2026-12-04 (Sprint 2.5 — database, regex, extended text/info, compatibility aliases, Sprint 2.1–2.4 code-review fixes & Phase 2 completion gate)
- **Commands Run**:
  - `npx tsc --noEmit -p tsconfig.model.json && npx tsc --noEmit` -> exit 0.
  - `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run` -> exit 0 (`82/82` files: `2676` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed). On this Windows machine `npm test` fails to start due to npm's lower-case drive-letter shim URL; invoking `vitest.mjs` with the canonical `C:` path runs the identical suite.
  - `npm run build` -> exit 0 (`73` files, `45.44 MiB` uncompressed / `33.97 MiB` gzip).
  - `node C:/Temp/ExcelLightWeb/node_modules/vitest/vitest.mjs run --config vitest.performance.config.ts` -> exit 0 (`8/8` passed in `tests/performance/workbook-stress.test.ts`).
  - `PLAYWRIGHT_TEST_PORT=4179 npx playwright test --config playwright.worksheet.config.ts` -> exit 0 (`12/12` passed across `chromium`, `firefox`, and `webkit`; `4173` was occupied by another local listener). (`vite build --config vite.worksheet.config.ts` had already built cleanly prior to switching ports.)
  - `PLAYWRIGHT_TEST_PORT=4179 npm run test:e2e -- --project=chromium` -> exit 0 (`133/133` passed).
  - `PLAYWRIGHT_TEST_PORT=4179 npm run test:e2e -- tests/e2e/formulas.spec.ts tests/e2e/ribbon-parity.spec.ts --project=firefox --project=webkit` -> exit 0 (`17` passed, `1` flaky in `[webkit] formulas.spec.ts:22` passing on retry #1). Remaining non-formula/non-ribbon Firefox & WebKit specs were not re-run locally in this session.
  - Pre-review Excel COM oracle fixtures captured for Sprint 2.5 specs (`database.spec.json`, `extended-text.spec.json`, `workbook-info.spec.json`, `compatibility.spec.json` on Excel `16.0` build `17932`) are wired into `tests/parity/native-formulas.test.ts` (`1754` passed, `2` skipped, `0` failed).
- **Sprint notes**:
  - Native function count is `504` (`435` plus `69`: 12 database `D*`, 3 `REGEX*`, 13 extended text/`ENCODEURL`/`BAHTTEXT`/`*B`, 4 workbook info `CELL`/`INFO`/`SHEET`/`SHEETS`, and 37 Excel 2007 compatibility aliases). `DATABASE` / `REGEX*` / extended text / `INFO`/`CELL`/`SHEET`/`SHEETS` / `COMPATIBILITY` live in `src/calculation/functions/database.ts`, `regex.ts`, `text-extended.ts`, `workbook-info.ts`, and `compatibility.ts`.
  - `.tmp-s25/` scratch files were removed.
  - Code-review hardening applied across Sprints 2.1–2.4 with new regression tests in `formula-sprint-21.test.ts` through `formula-sprint-24.test.ts`: O(1) `PERMUTATIONA`, `COTH(1000)` / `ACOTH`, small-matrix `solveSquare`, `CEILING.PRECISE`/`FLOOR.PRECISE` float snap, negative/concise `ARABIC`, `PIVOTBY` + `VSTACK`, `GROUPBY` header-aware `filter_array` and flat multi-col `sort_order`, bare `_xlfn.PERCENTOF` stripping, the 8 missing Excel-2013 `_xlfn.` complex trig prefixes (`IMCOSH`–`IMTAN`), locale-aware `COMPLEX`/`IM*` parsing, `IMARGUMENT(0)` -> `#DIV/0!`, Smith `IMDIV` + suffix check, `DEC2*`/`BIN2*`/`OCT2*`/`HEX2*` negative `places` & blank-cell coercion, asymptotic/recurrence `BESSELJ`/`BESSELY`/`BESSELK`, distribution endpoint/tail fixes (`BETA.DIST`, `NEGBINOM.DIST`, `POISSON.DIST`, `normSCdf`, `studentInv`/`invBeta`, `.RT(1)`), unsorted `FREQUENCY`, `PERCENTRANK` duplicates & 1-element arrays, `PROB` sum, `FISHERINV`, `*A` `""` handling, `collectNumbers` in `GEOMEAN`–`MODE.MULT`, `LINEST`/`TREND`/`GROWTH` scaling/text/`new_xs` shapes, `FORECAST.ETS*` bounds/perf/`etsWanders`, pre-1900 `serialOfYmd`, financial date truncation/bounds, `ACCRINT` `calc=FALSE` & period denom, `solveDecreasing` check, `YIELD` `early`, `MIRR`, `VDB`, `CUMIPMT`/`CUMPRINC`, `ODDF*` `issue=settlement`, and `RRI`.

## Sprint 2.4 Verification Ledger

- **Date**: 2026-12-03 (Sprint 2.4 — extended financial functions)
- **Commands Run**:
  - `npx tsc --noEmit -p tsconfig.model.json && npx tsc --noEmit` -> exit 0.
  - `vitest` -> exit 0 (`81/81` files: `2473` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed). On this Windows machine `npm test` cannot start the runner because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL, which Node treats as a second module instance; invoking `node "<repo>/node_modules/vitest/vitest.mjs" run` with the canonical `C:` path runs the identical suite.
  - `npm run build` -> exit 0 (`73` files, `45.38 MiB` uncompressed / `33.96 MiB` gzip).
  - `scripts/generate-excel-oracle.ps1` for `tests/fixtures/formulas/specs/financial-extended.spec.json` -> `167` cases (Excel `16.0` build `17932`).
- **Sprint notes**:
  - Native function count is `435` (`394` plus `41`). The extended financial functions are in `src/calculation/functions/financial.ts`; day-count, coupon-schedule, and year-fraction helpers are shared from `src/calculation/functions/financial-dates.ts`.
  - The oracle covers all five day-count bases (`0`–`4`), all three frequencies, odd first/last coupon schedules, French amortization bases, cumulative payment ranges, and Treasury-bill maturities on both sides of 182 days and one year. `YIELD`, `ODDFYIELD`, and `ODDLYIELD` use the decreasing-root solver and are compared at 9 decimal places; the other functions use 11.
  - `tests/fixtures/formulas/financial-extended.json` is wired into `tests/parity/native-formulas.test.ts`, and its error cases cover every one of the 41 functions. `tests/unit/formula-sprint-24.test.ts` is `4` passed and covers depreciation, rates, cumulative payments, coupons/prices/yields, invalid arguments, and the full `_xlfn.` prefix split and round-trip.
  - A saved sheet from Excel `16.0.17932` prefixes only `PDURATION` and `RRI` with `_xlfn.` among the 41 names; the other 39 (`SYD`, `VDB`, `AMORDEGRC`, `AMORLINC`, `MIRR`, `FVSCHEDULE`, `ISPMT`, `CUMIPMT`, `CUMPRINC`, `EFFECT`, `NOMINAL`, `DOLLARDE`, `DOLLARFR`, `ACCRINT`, `ACCRINTM`, `DISC`, `DURATION`, `MDURATION`, `INTRATE`, `PRICE`, `PRICEDISC`, `PRICEMAT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `RECEIVED`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `YIELD`, `YIELDDISC`, `YIELDMAT`, `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`) stay bare. None uses `_xlfn._xlws.`.
  - `npm run test:e2e`, `npm run test:performance`, and `npm run test:worksheet` were not run. The formulas e2e catalog count was updated to `435`; Playwright was not executed. Those suites are the sprint `2.5` gate.

## Sprint 2.3 Verification Ledger

- **Date**: 2026-12-03 (Sprint 2.3 — statistical distributions, hypothesis tests, regression and ETS forecasting)
- **Result**: `80/80` files, `2302` passed, `2` skipped, `0` failed; typecheck and production build exit 0. The `162` distribution and `28` ETS oracle cases were captured from Excel `16.0` build `17932`; `FORECAST.ETS` follows Excel's measured AAA candidate parameters and `tests/unit/formula-sprint-23.test.ts` is `5` passed. Excel prefixed `50` of the `77` names with `_xlfn.` and left `27` bare.

## Sprint 2.2 Verification Ledger

- **Date**: 2026-12-03 (Sprint 2.2 — engineering functions)
- **Commands Run**:
  - `npm run check` -> exit 0 (`79/79` Vitest files: `2107` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `tsc --noEmit -p tsconfig.model.json && tsc --noEmit` exit 0; `vite build` `73` files, `45.24 MiB` uncompressed / `33.92 MiB` gzip).
  - `scripts/generate-excel-oracle.ps1` for `tests/fixtures/formulas/specs/engineering.spec.json` -> `137` cases captured (Excel `16.0` build `17932`). The engineering suite runs with locale `cs-CZ` because that COM machine stores complex-number text with a decimal comma. Numeric JSON values stay invariant-culture. `BESSELI`/`BESSELJ`/`BESSELK`/`BESSELY` compare at 6 decimal places; other numeric cases stay at 11. `IMSEC(PI()/2)` is omitted for the same `cos(PI/2)` gap as `SEC(PI()/2)`.
- **Sprint notes**:
  - Native function count is `317` (`263` plus `54`). Base conversion, bitwise arithmetic, complex numbers, Bessel, `ERF`/`ERFC`, `DELTA`, `GESTEP`, and `CONVERT` are in `src/calculation/functions/engineering.ts`.
  - `tests/fixtures/formulas/engineering.json` is wired into `tests/parity/native-formulas.test.ts`. `tests/unit/formula-sprint-22.test.ts` is `2` passed and covers `_xlfn.` prefix strings and XLSX round-trip.
  - Saved sheet XML from Excel `16.0.17932` prefixes `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT`, `ERF.PRECISE`, and `ERFC.PRECISE` with `_xlfn.`. ATP-era names (`BIN2DEC`, `COMPLEX`, `BESSELJ`, `CONVERT`, `DELTA`, `ERF`, `GESTEP`, `DEC2HEX`, `IMSUM`, and the rest of that set) stay bare. No `_xlfn._xlws.` and no new dynamic-array names.
  - `npm run test:e2e`, `npm run test:performance`, and `npm run test:worksheet` were not run. The formulas e2e catalog count was updated to `317`; Playwright was not executed. Those suites are the sprint `2.5` gate.

## Sprint 2.1 Verification Ledger

- **Date**: 2026-12-03 (Sprint 2.1 — extended math, trigonometry, matrix, and Microsoft 365 grouping)
- **Commands Run**:
  - `npm run check` -> exit 0 (`78/78` Vitest files: `1968` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `tsc --noEmit -p tsconfig.model.json && tsc --noEmit` exit 0; `vite build` `73` files, `45.20 MiB` uncompressed / `33.91 MiB` gzip).
  - `scripts/generate-excel-oracle.ps1` for `tests/fixtures/formulas/specs/math-extended.spec.json` -> `93` cases captured (Excel `16.0` build `17932`). `=SEC(PI()/2)` is omitted; JavaScript `1/cos(PI/2)` and this Excel build differ by about `6.7e12`.
- **Sprint notes**:
  - Native function count is `263` (`226` plus `37`). Math, reciprocal/hyperbolic trig, and matrix functions are in `src/calculation/functions/math.ts`. `GROUPBY`, `PIVOTBY`, `PERCENTOF`, and `TRIMRANGE` are in `src/calculation/functions/grouping.ts`. Eta-lambda shorthand resolves only inside `GROUPBY` and `PIVOTBY`.
  - `tests/fixtures/formulas/math-extended.json` is wired into `tests/parity/native-formulas.test.ts`. `tests/unit/formula-sprint-21.test.ts` is `16` passed and covers grouping layout, filter, table relationship, `PERCENTOF`, `TRIMRANGE`, the eta boundary, and `_xlfn.` round-trip.
  - `tests/fixtures/formulas/grouping.json` is `32` COM cases and every result is `#NAME?` on Excel `16.0.17932`. It is evidence of that build, not an oracle suite.
  - `npm run test:e2e`, `npm run test:performance`, and `npm run test:worksheet` were not run. The formulas e2e catalog count was updated to `263`; Playwright was not executed. Those suites are the sprint `2.5` gate.

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free for Phase 2 calculation waves.
2. **Excel COM oracle tolerances & OOXML prefixes**: Statistical distributions and inverses use an 11-decimal oracle tolerance, `FORECAST.ETS*` uses 4 decimal places, Bessel results use 6 decimal places, and iterative financial yields (`YIELD`, `ODDFYIELD`, `ODDLYIELD`) use 9; see [Known Issues](Known-Issues.md). On Excel `16.0.17932`, `REGEX*` returns `#NAME?` and East Asian `*B`/`ASC`/`DBCS`/`JIS` functions treat Japanese text as single-byte due to no East Asian language pack, so those contracts are locked by `tests/unit/formula-sprint-25.test.ts` rather than a live COM oracle. OOXML `_xlfn.` prefixes across Sprints 2.1–2.5 (including the 8 Excel-2013 `IM*` trig functions added during review) are covered by unit & XLSX round-trip tests.
3. **XLSX theme color fidelity for Sparklines**: `<x14:sparklineGroups>` `theme` + `tint` attributes resolve against the standard Office theme palette; custom workbook `theme1.xml` overrides are not parsed for sparklines (see [Known Issues](Known-Issues.md)).
4. **Microsoft 365 grouping has no live oracle on Excel 16.0.17932**: `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, and eta shorthand return `#NAME?` on this build. Layout is locked by `tests/unit/formula-sprint-21.test.ts` against the published Microsoft 365 contract. Trim-reference operators (`A1.:.E10`) are not parsed.
5. **ETS season detection and timeline shapes**: `FORECAST.ETS` reproduces Excel's measured candidate parameters, start values, statistics, forecasts, and confidence intervals for the oracle's numeric timelines, but automatic season detection uses this project's autocorrelation heuristic rather than Excel's own detector, and calendar timelines (month/quarter/year dates whose step lengths vary) are handled through the same constant-step path as numeric timelines. Add a parity fixture before claiming those cases.
6. **Vitest CLI path casing on Windows**: `npm test` fails to start on this machine because npm's `vitest` shim loads the CLI from a lower-case drive-letter URL, so Node runs a second copy of the suite state. Start the same suite with `node "<repo>/node_modules/vitest/vitest.mjs" run` using the canonical drive case. This is an environment issue, not a calculation defect.
