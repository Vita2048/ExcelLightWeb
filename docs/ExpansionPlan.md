# Expansion Plan

Lean roadmap for `ExcelLightWeb`. Only the active phase is expanded into sprints; prior completed work (Conditional Formatting F37, Sparklines F38, Data Validation F39, and OOXML Dynamic Array interchange) is documented in [Features.md](Features.md) and [Architecture.md](Architecture.md). Live verification counts and risks live in [ExpansionPlanStatus.md](ExpansionPlanStatus.md).

## 1. Phase Overview

1. **Phase 2 — Remaining Long-Tail Excel Functions** *(Active; Section 4)*: ~279 remaining Excel functions organized into 5 sprints (`2.1`–`2.5`), registered in `src/calculation/functions/registry.ts`, wired for OOXML `_xlfn.`/`_xlfn._xlws.` import/export in `src/persistence/xlsx/xlsx-formulas.ts`, and verified against the Windows Excel COM oracle (`scripts/generate-excel-oracle.ps1`, Excel `16.0.17932`) via checked-in `tests/fixtures/formulas/*.json` fixtures.

### Permanent Formula Exclusions
`WEBSERVICE`, `STOCKHISTORY`, `RTD`, `CUBE*` (×7), `FIELDVALUE`, `PY` *(Python engine)*, `COPILOT`, `TRANSLATE`, `DETECTLANGUAGE`, `CALL`, `REGISTER.ID`, `IMPORTCSV`, `IMPORTTEXT`, `IMAGE`.

## 2. Cross-Phase Invariants

1. **Pure Model Boundary (`src/core`, `src/application`)**: Zero React/DOM imports (`tsconfig.model.json`). Only session commands mutate authored workbook state.
2. **Derived Visuals & Precedence**: Evaluated conditional formatting, Data Bars, Icon Sets, Sparklines, and invalid-data validation circles are derived visuals that never advance `authoredRevision` or add undo history. Cell painting layers cleanly in `src/grid/draw-worksheet.ts`: authored/table fill → CF fill/Color Scale → Data Bar → gridlines → Sparkline/Icon/text → borders → validation circles.
3. **Additive `.exlt` v1 & Reviewed XLSX**: New sheet/workbook fields stay optional on `.exlt` v1. Supported OOXML parts round-trip; unsupported extensions/rules report explicitly in the reviewed XLSX loss report.
4. **Excel COM Oracle (`scripts/generate-excel-oracle.ps1`)**: Formula waves (and optional validation/CF spot checks) validate against checked-in `tests/fixtures/formulas/*.json` fixtures in Vitest without requiring Excel in CI.

## 3. Execution & Doc Protocol

- Implement **only** the requested sprint, keeping `main` releasable after every sprint.
- Update [ExpansionPlanStatus.md](ExpansionPlanStatus.md) every sprint with exact pass/fail/skipped counts.
- Update [Features.md](Features.md) on user-visible behavior changes; [Architecture.md](Architecture.md) only on contract/schema changes; [Development.md](Development.md) only on command/workflow changes; [Known-Issues.md](Known-Issues.md) when limitations change; [Deployment.md](Deployment.md)/[dependencies.md](dependencies.md) only on build/dependency changes.

## 4. Phase 2 Detailed Sprints: Remaining Long-Tail Excel Functions

### Sprint 2.1 — Extended Math, Trigonometry, Matrix & 365 Grouping
- **Modules (`src/calculation/functions/math.ts`, `src/calculation/functions/shaping.ts`, `src/calculation/functions/registry.ts`, `src/persistence/xlsx/xlsx-formulas.ts`)**:
  - Hyperbolic & reciprocal trig: `SINH`, `COSH`, `TANH`, `ASINH`, `ACOSH`, `ATANH`, `CSC`, `CSCH`, `SEC`, `SECH`, `COT`, `COTH`, `ACOT`, `ACOTH`.
  - Extended math & combinatorics: `SQRTPI`, `FACTDOUBLE`, `MULTINOMIAL`, `COMBINA`, `PERMUTATIONA`, `BASE`, `DECIMAL`, `ARABIC`, `ROMAN`, `SERIESSUM`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `CEILING.PRECISE`, `FLOOR.PRECISE`, `ISO.CEILING`.
  - Matrix operations: `MUNIT`, `MDETERM`, `MINVERSE`.
  - Microsoft 365 grouping & range trimming: `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, plus eta-lambda shorthand support where required by `GROUPBY`/`PIVOTBY`.
- **Verification**: Excel COM oracle fixtures (`tests/fixtures/formulas/math-extended.json`, `tests/fixtures/formulas/grouping.json`), unit & XLSX `_xlfn.` round-trip tests, and `npm run check`.

### Sprint 2.2 — Engineering Functions
- **Modules (`src/calculation/functions/engineering.ts`, `src/calculation/functions/registry.ts`, `src/persistence/xlsx/xlsx-formulas.ts`)**:
  - Base conversions: `BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`.
  - Bitwise operations: `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT`.
  - Complex arithmetic & trigonometry: `COMPLEX`, `IMABS`, `IMAGINARY`, `IMREAL`, `IMARGUMENT`, `IMCONJUGATE`, `IMSUM`, `IMSUB`, `IMPRODUCT`, `IMDIV`, `IMPOWER`, `IMSQRT`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMSIN`, `IMSINH`, `IMCOS`, `IMCOSH`, `IMTAN`, `IMCSC`, `IMCSCH`, `IMSEC`, `IMSECH`, `IMCOT`.
  - Bessel, error, comparison & unit conversion: `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `DELTA`, `GESTEP`, `CONVERT`.
- **Verification**: Excel COM oracle fixture (`tests/fixtures/formulas/engineering.json`), unit & XLSX `_xlfn.` round-trip tests, and `npm run check`.

### Sprint 2.3 — Statistical Distributions, Hypothesis Tests, Regression & ETS Forecasting
- **Modules (`src/calculation/functions/statistical.ts`, `src/calculation/functions/distributions.ts`, `src/calculation/functions/registry.ts`, `src/persistence/xlsx/xlsx-formulas.ts`)**: Split distribution/numerical helpers cleanly into `distributions.ts` as needed for maintainability.
  - Distributions & inverses: `NORM.DIST`, `NORM.INV`, `NORM.S.DIST`, `NORM.S.INV`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `CHISQ.DIST`, `CHISQ.DIST.RT`, `CHISQ.INV`, `CHISQ.INV.RT`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`, `BETA.DIST`, `BETA.INV`, `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMALN`, `GAMMALN.PRECISE`, `GAUSS`, `PHI`, `EXPON.DIST`, `WEIBULL.DIST`, `LOGNORM.DIST`, `LOGNORM.INV`, `BINOM.DIST`, `BINOM.DIST.RANGE`, `BINOM.INV`, `NEGBINOM.DIST`, `HYPGEOM.DIST`, `POISSON.DIST`.
  - Hypothesis tests, confidence intervals & descriptive stats: `Z.TEST`, `T.TEST`, `CHISQ.TEST`, `F.TEST`, `CONFIDENCE.NORM`, `CONFIDENCE.T`, `AVEDEV`, `DEVSQ`, `GEOMEAN`, `HARMEAN`, `TRIMMEAN`, `KURT`, `SKEW`, `SKEW.P`, `FISHER`, `FISHERINV`, `STANDARDIZE`, `PROB`, `FREQUENCY`, `MODE.MULT`, `PERCENTRANK.INC`, `PERCENTRANK.EXC`, `COVARIANCE.P`, `PEARSON`, `RSQ`, `STEYX`, `AVERAGEA`, `MAXA`, `MINA`, `STDEVA`, `STDEVPA`, `VARA`, `VARPA`.
  - Regression & exponential smoothing: `LINEST`, `LOGEST`, `TREND`, `GROWTH`, `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, `FORECAST.ETS.STAT`.
- **Verification**: Excel COM oracle fixtures (`tests/fixtures/formulas/stats-distributions.json`, `tests/fixtures/formulas/stats-ets.json`) with documented numeric tolerances, unit & XLSX `_xlfn.` round-trip tests, and `npm run check`.

### Sprint 2.4 — Extended Financial Functions
- **Modules (`src/calculation/functions/financial.ts`, `src/calculation/functions/registry.ts`, `src/persistence/xlsx/xlsx-formulas.ts`)**:
  - Depreciation & cash-flow: `SYD`, `VDB`, `AMORDEGRC`, `AMORLINC`, `MIRR`, `FVSCHEDULE`, `PDURATION`, `RRI`, `ISPMT`, `CUMIPMT`, `CUMPRINC`, `EFFECT`, `NOMINAL`, `DOLLARDE`, `DOLLARFR`.
  - Securities, bonds, treasury bills & coupon schedules (across Excel day-count bases `0`–`4`): `ACCRINT`, `ACCRINTM`, `DISC`, `DURATION`, `MDURATION`, `INTRATE`, `PRICE`, `PRICEDISC`, `PRICEMAT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `RECEIVED`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `YIELD`, `YIELDDISC`, `YIELDMAT`, `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`.
- **Verification**: Excel COM oracle fixture (`tests/fixtures/formulas/financial-extended.json`), unit & XLSX `_xlfn.` round-trip tests, and `npm run check`.

### Sprint 2.5 — Database, Regex, Extended Text/Info, Legacy Compatibility Aliases & Phase 2 Completion Gate
- **Modules (`src/calculation/functions/database.ts`, `src/calculation/functions/text.ts`, `src/calculation/functions/info.ts`, `src/calculation/functions/compatibility.ts`, `src/calculation/functions/registry.ts`, `src/persistence/xlsx/xlsx-formulas.ts`)**:
  - Database: `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`.
  - Regex & extended text: `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE`, `ENCODEURL`, `BAHTTEXT`, `ASC`, `DBCS`, `JIS`, `PHONETIC`, `FINDB`, `SEARCHB`, `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `REPLACEB`.
  - Workbook/sheet info: `CELL`, `INFO`, `SHEET`, `SHEETS`.
  - Legacy Excel 2007 compatibility aliases: `BETADIST`, `BETAINV`, `BINOMDIST`, `CHIDIST`, `CHIINV`, `CHITEST`, `CONFIDENCE`, `COVAR`, `CRITBINOM`, `EXPONDIST`, `FDIST`, `FINV`, `FORECAST`, `FTEST`, `GAMMADIST`, `GAMMAINV`, `HYPGEOMDIST`, `LOGINV`, `LOGNORMDIST`, `NEGBINOMDIST`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`, `PERCENTILE`, `PERCENTRANK`, `POISSON`, `QUARTILE`, `STDEV`, `STDEVP`, `TDIST`, `TINV`, `TTEST`, `VAR`, `VARP`, `WEIBULL`, `ZTEST`.
- **Phase 2 Completion Gate**: Full Excel COM oracle parity fixtures (`tests/fixtures/formulas/*.json`), OOXML `_xlfn.`/`_xlfn._xlws.` import/export coverage, `npm run check`, `npm run test:performance`, `npm run test:e2e`, `npm run test:worksheet`, and full doc sync ([Features.md](Features.md), [Architecture.md](Architecture.md), [Known-Issues.md](Known-Issues.md), [ExpansionPlanStatus.md](ExpansionPlanStatus.md)).
