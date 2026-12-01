# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks.

## Sprint Matrix

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Conditional Formatting core model, evaluator, structural rewrites & `.exlt` v1 | Done | `npm run check` (`64/64`, `1793` passed, `2` skipped, `0` failed) | 2026-12-01 |
| **1.2** | Conditional Formatting grid rendering & `Home → Conditional Formatting` ribbon | Done | `npm run check` (`65/65`, `1797` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `conditional-formatting` (`9/9` Chromium) | 2026-12-01 |
| **1.3** | `Manage Rules` & `New/Edit Formatting Rule` dialogs | Done | `npm run check` (`65/65`, `1798` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `conditional-formatting` (`10/10` Chromium) | 2026-12-01 |
| **1.4** | OOXML XLSX `<conditionalFormatting>`/`<dxfs>`/`<x14>` interchange & Phase 1 gate | Planned | — | — |
| **Phase 2** | Sparklines *(detail sprints after Phase 1)* | Planned | — | — |
| **Phase 3** | Remaining Long-Tail Excel Functions *(detail sprints after Phase 2)* | Planned | — | — |

## Latest Verification Ledger

- **Date**: 2026-12-01 (Sprint 1.3 — `Manage Rules` & `New/Edit Formatting Rule` Dialogs)
- **Commands Run**:
  - `npm run check` -> exit 0 (`65/65` Vitest files: `1798` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `tsc --noEmit -p tsconfig.model.json && tsc --noEmit` exit 0; `vite build` `72` files, `44.83 MiB` uncompressed / `33.73 MiB` gzip).
  - `npx playwright test tests/e2e/ribbon-parity.spec.ts tests/e2e/conditional-formatting.spec.ts --project=chromium` -> exit 0 (`10/10` passed: `6/6` `ribbon-parity.spec.ts`, `4/4` `conditional-formatting.spec.ts`).

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free when adding CF rules and evaluators.
2. **Grid paint performance**: CF evaluation must memoize per-generation/sheet so `draw-worksheet.ts` keeps 10k-cell interaction p95 under 100 ms.
3. **XLSX `<extLst>` parity**: Modern Data Bars and Icon Sets live in `<x14:conditionalFormattings>`; preserve unsupported extension attributes with explicit loss reporting rather than silent drops.
