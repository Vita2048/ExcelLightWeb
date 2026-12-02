# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks. Completed Data Validation (`F39`), Conditional Formatting (`F37`), and Sparklines (`F38`) records are documented in [Features.md](Features.md).

## Sprint Matrix

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Data Validation core model, evaluator, edit enforcement, rewrites & `.exlt` v1 | Done | `npm run check` (`74/74`, `1832` passed, `2` skipped, `0` failed) | 2026-12-02 |
| **1.2** | Data Validation grid dropdown, input tooltip, error alerts, invalid circles & ribbon/dialog | Done | `npm run check` (`75/75`, `1834` passed, `2` skipped, `0` failed); targeted Playwright Chromium (`13` passed, `0` failed across `data-validation`, `editing`) | 2026-12-02 |
| **1.3** | OOXML XLSX `<dataValidations>` / `<x14:dataValidations>` interchange & Phase 1 gate | Done | `npm run check` (`76/76`, `1837` passed, `2` skipped, `0` failed); `npm run test:performance` (`8/8`); Chromium E2E (`19/19`); WebKit DV E2E (`3/3`); `npm run test:worksheet` (`12/12`) | 2026-12-02 |
| **Phase 2** | Remaining Long-Tail Excel Functions *(detail sprints after Phase 1)* | Planned | — | — |

## Latest Verification Ledger

- **Date**: 2026-12-02 (Sprint 1.3 — OOXML XLSX `<dataValidations>` / `<x14:dataValidations>` interchange & Phase 1 completion gate)
- **Commands Run**:
  - `npm run check` -> exit 0 (`76/76` Vitest files: `1837` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `tsc --noEmit -p tsconfig.model.json && tsc --noEmit` exit 0; `vite build` `72` files, `44.99 MiB` uncompressed / `33.77 MiB` gzip).
  - `npx playwright test tests/e2e/data-sort-filter.spec.ts tests/e2e/number-formats.spec.ts tests/e2e/data-validation.spec.ts --project=chromium` -> exit 0 (`10` passed, `0` failed: `data-sort-filter.spec.ts` `4` passed, `number-formats.spec.ts` `3` passed, `data-validation.spec.ts` `3` passed).
  - *Pre-edit Sprint 1.3 gate runs (prior to the `=A1` reference auto-format removal)*: `npm run test:performance` (`8/8`), `editing.spec.ts` (`10/10`) & `ribbon-parity.spec.ts` (`6/6`) in Chromium, `data-validation.spec.ts` (`3/3`) in WebKit, and `npm run test:worksheet` (`12/12` across `chromium`/`firefox`/`webkit`). Other `tests/e2e/` specs not re-run after this edit.

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free for Phase 2 calculation waves.
2. **XLSX theme color fidelity for Sparklines**: `<x14:sparklineGroups>` `theme` + `tint` attributes resolve against the standard Office theme palette; custom workbook `theme1.xml` overrides are not parsed for sparklines (see [Known Issues](Known-Issues.md)).
