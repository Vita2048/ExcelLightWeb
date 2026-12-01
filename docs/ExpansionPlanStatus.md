# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks.

## Sprint Matrix

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Conditional Formatting core model, evaluator, structural rewrites & `.exlt` v1 | Planned | — | — |
| **1.2** | Conditional Formatting grid rendering & `Home → Conditional Formatting` ribbon | Planned | — | — |
| **1.3** | `Manage Rules` & `New/Edit Formatting Rule` dialogs | Planned | — | — |
| **1.4** | OOXML XLSX `<conditionalFormatting>`/`<dxfs>`/`<x14>` interchange & Phase 1 gate | Planned | — | — |
| **Phase 2** | Sparklines *(detail sprints after Phase 1)* | Planned | — | — |
| **Phase 3** | Remaining Long-Tail Excel Functions *(detail sprints after Phase 2)* | Planned | — | — |

## Latest Verification Ledger

- **Date**: 2026-12-01 (Baseline before Phase 1 — Conditional Formatting)
- **Commands Run**:
  - `npm run check` -> exit 0 (`61/61` Vitest files: `1776` passed, `2` pre-existing skipped, `0` failed; `vite build` `72` files, `44.70 MiB` uncompressed / `33.70 MiB` gzip).
  - `npx playwright test tests/e2e/charts.spec.ts --project=chromium` -> exit 0 (`4/4` passed).

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free when adding CF rules and evaluators.
2. **Grid paint performance**: CF evaluation must memoize per-generation/sheet so `draw-worksheet.ts` keeps 10k-cell interaction p95 under 100 ms.
3. **XLSX `<extLst>` parity**: Modern Data Bars and Icon Sets live in `<x14:conditionalFormattings>`; preserve unsupported extension attributes with explicit loss reporting rather than silent drops.
