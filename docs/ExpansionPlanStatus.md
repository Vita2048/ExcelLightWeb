# Expansion Plan Status

Live status tracker for [ExpansionPlan.md](ExpansionPlan.md). Update after every sprint with exact verification counts and active risks.

## Sprint Matrix

| Sprint | Scope | Status | Verification | Date |
| --- | --- | --- | --- | --- |
| **1.1** | Conditional Formatting core model, evaluator, structural rewrites & `.exlt` v1 | Done | `npm run check` (`64/64`, `1793` passed, `2` skipped, `0` failed) | 2026-12-01 |
| **1.2** | Conditional Formatting grid rendering & `Home → Conditional Formatting` ribbon | Done | `npm run check` (`65/65`, `1797` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `conditional-formatting` (`9/9` Chromium) | 2026-12-01 |
| **1.3** | `Manage Rules` & `New/Edit Formatting Rule` dialogs | Done | `npm run check` (`65/65`, `1798` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `conditional-formatting` (`10/10` Chromium) | 2026-12-01 |
| **1.4** | OOXML XLSX `<conditionalFormatting>`/`<dxfs>`/`<x14>` interchange & Phase 1 gate | Done | `npm run check` (`66/66`, `1800` passed, `2` skipped, `0` failed) + `test:performance` (`7/7`) + Chromium E2E (`118/118`) + `test:worksheet` (`12/12`) + WebKit CF (`4/4`) | 2026-12-01 |
| **2.1** | Sparklines core model, data evaluator, structural rewrites & `.exlt` v1 | Done | `npm run check` (`69/69`, `1812` passed, `2` skipped, `0` failed) | 2026-12-02 |
| **2.2** | Sparklines grid rendering, `Insert → Sparklines` & Create Sparklines dialog | Done | `npm run check` (`70/70`, `1814` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `sparklines` (`8/8` Chromium) | 2026-12-02 |
| **2.3** | Contextual `Sparkline` ribbon tab, Edit/Axis/Hidden-Empty dialogs & context menu | Done | `npm run check` (`70/70`, `1814` passed, `2` skipped, `0` failed) + Playwright `ribbon-parity` & `sparklines` (`10/10` Chromium) | 2026-12-02 |
| **2.4** | OOXML XLSX `<x14:sparklineGroups>` interchange & Phase 2 gate | Done | `npm run check` (`71/71`, `1819` passed, `2` skipped, `0` failed) + `test:performance` (`8/8`) + `test:worksheet` (`12/12`) + Chromium E2E (`115/122` pre-fix + `29/29` on affected + sparkline specs post-fix) + WebKit Sparklines (`4/4`) | 2026-12-02 |
| **Phase 3** | Remaining Long-Tail Excel Functions *(detail sprints after Phase 2)* | Planned | — | — |

## Latest Verification Ledger

- **Date**: 2026-12-02 (Sprint 2.4 & Win/Loss High/Low point fix)
- **Commands Run**:
  - `npm run check` -> exit 0 (`71/71` Vitest files: `1819` passed, `2` pre-existing skipped in `tests/parity/native-formulas.test.ts`, `0` failed; `tsc --noEmit -p tsconfig.model.json && tsc --noEmit` exit 0; `vite build` `72` files, `44.93 MiB` uncompressed / `33.75 MiB` gzip).
  - `npm run test:performance` -> exit 0 (`8/8` passed, including 10k-cell grouped + date-axis sparkline evaluation within 100 ms p95).
  - `npm run test:worksheet` -> exit 0 (`12/12` passed across Chromium, Firefox, and WebKit).
  - `npx playwright test --project=chromium` -> ran before restoring `StructureMenu` `role="group"`/`button` ARIA roles (`115/122` passed; `7` failed in `alignment`, `number-formats`, `search-view`, `structure`, `worksheet` due to `StructureMenu` role change).
  - `npx playwright test tests/e2e/alignment.spec.ts tests/e2e/number-formats.spec.ts tests/e2e/search-view.spec.ts tests/e2e/structure.spec.ts tests/e2e/worksheet.spec.ts tests/e2e/sparklines.spec.ts --project=chromium` -> exit 0 after final edit (`29/29` passed, verifying all previously failed specs + updated `sparklines.spec.ts` including single-icon `Edit Data` menu item and `StructureMenu` `Sparklines` submenu).
  - `npx playwright test tests/e2e/sparklines.spec.ts --project=webkit` -> exit 0 (`4/4` passed).

## Open Risks

1. **Pure-ECMAScript model boundary (`tsconfig.model.json`)**: `src/core` and `src/application` must stay DOM/React-free for Phase 3 calculation waves.
2. **XLSX theme color fidelity for Sparklines**: `<x14:sparklineGroups>` `theme` + `tint` attributes resolve against the standard Office theme palette; custom workbook `theme1.xml` overrides are not parsed for sparklines (see [Known Issues](Known-Issues.md)).
3. **Full Chromium E2E post-final-edit delta**: Only the 6 affected/sparkline Chromium specs (`29/29`) were re-run after restoring `StructureMenu` `role="group"` in `StructureControls.tsx`; the other 115 Chromium specs passed immediately prior to that targeted one-element ARIA fix.
