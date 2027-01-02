import { readdirSync, readFileSync } from 'node:fs';
import { relative, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import * as dialogPrimitives from '../../src/features/dialogs';

const root = resolve(import.meta.dirname, '../..');

describe('Dialog design system consistency', () => {
  it('defines semantic dialog surface and tab tokens in tokens.css and forced-colors overrides in app.css', () => {
    const tokens = readFileSync(resolve(root, 'src/styles/tokens.css'), 'utf8');
    for (const token of [
      '--dialog-bg:',
      '--dialog-footer-bg:',
      '--dialog-divider:',
      '--dialog-tab-bg:',
      '--dialog-tab-surface:',
    ]) {
      expect(tokens).toContain(token);
    }

    const css = readFileSync(resolve(root, 'src/styles/app.css'), 'utf8');
    expect(css).toContain('--dialog-bg: Canvas;');
    expect(css).toContain('--dialog-footer-bg: Canvas;');
    expect(css).toContain('--dialog-divider: CanvasText;');
    expect(css).toContain('--dialog-tab-surface: Canvas;');
  });

  it('uses transparent group boxes and consolidated full-bleed footers in app.css', () => {
    const css = readFileSync(resolve(root, 'src/styles/app.css'), 'utf8');
    const pivotGroupMatch = css.match(/\.pivot-dialog-group\s*\{[^}]*\}/u);
    expect(pivotGroupMatch?.[0]).toBeTruthy();
    expect(pivotGroupMatch![0]).toContain('background: transparent;');
    expect(pivotGroupMatch![0]).not.toMatch(/background:\s*var\(--(?:sheet|top-field)\)/u);

    expect(css).toContain('background: var(--dialog-footer-bg);');
    expect(css).toContain('background: var(--dialog-tab-surface);');
    expect(css).not.toMatch(/\.options-dialog\s*>\s*form\s*>\s*\.dialog-actions\s*\{/u);
    expect(css).not.toMatch(/\.name-manager-dialog\s+\.dialog-actions\s*\{/u);
  });

  it('exports ModalDialog, DialogTitleBar, DialogActions, and DialogTabs from src/features/dialogs', () => {
    expect(typeof dialogPrimitives.ModalDialog).toBe('function');
    expect(typeof dialogPrimitives.DialogTitleBar).toBe('function');
    expect(typeof dialogPrimitives.DialogActions).toBe('function');
    expect(typeof dialogPrimitives.DialogTabs).toBe('function');
  });

  it('uses ModalDialog without raw <dialog> tags across all modal dialogs in src/features', () => {
    const allowedRawDialogFiles = new Set([
      'src/features/dialogs/ModalDialog.tsx',
      // Floating non-modal toolbar popover, intentionally not converted to ModalDialog.
      'src/features/formatting/AppearanceTabs.tsx',
    ]);

    const collectTsxFiles = (dir: string): string[] => {
      const results: string[] = [];
      for (const entry of readdirSync(dir, { withFileTypes: true })) {
        const fullPath = resolve(dir, entry.name);
        if (entry.isDirectory()) {
          results.push(...collectTsxFiles(fullPath));
        } else if (entry.isFile() && entry.name.endsWith('.tsx')) {
          results.push(fullPath);
        }
      }
      return results;
    };

    const featureFiles = collectTsxFiles(resolve(root, 'src/features'));
    const rawDialogViolations: string[] = [];
    const legacyClassViolations: string[] = [];
    for (const absPath of featureFiles) {
      const relPath = relative(root, absPath).replace(/\\/gu, '/');
      const source = readFileSync(absPath, 'utf8');
      if (/\bpaste-dialog\b/u.test(source)) {
        legacyClassViolations.push(relPath);
      }
      if (allowedRawDialogFiles.has(relPath)) continue;
      if (/<dialog\b/u.test(source)) {
        rawDialogViolations.push(relPath);
      }
    }
    expect(rawDialogViolations).toEqual([]);
    expect(legacyClassViolations).toEqual([]);

    const modalDialogFiles = [
      // Wave A
      'src/features/formatting/FormatCellsDialog.tsx',
      'src/features/formatting/NewCellStyleDialog.tsx',
      'src/features/search/FindReplaceDialog.tsx',
      'src/features/search/GoToDialog.tsx',
      'src/features/editing/FormulaCorrectionDialog.tsx',
      'src/features/search/GoToSpecialDialog.tsx',
      'src/features/pivot/FieldSettingsDialog.tsx',
      'src/features/pivot/NewPivotStyleDialog.tsx',
      'src/features/validation/DataValidationDialog.tsx',
      'src/features/charts/InsertChartDialog.tsx',
      'src/features/charts/ChartDialogs.tsx',
      // Wave B
      'src/features/tables/TableDialogs.tsx',
      'src/features/tables/NewTableStyleDialog.tsx',
      'src/features/tables/DefinedNameDialogs.tsx',
      'src/features/formatting/QuickConditionalFormatDialog.tsx',
      'src/features/formatting/ManageRulesDialog.tsx',
      'src/features/formatting/EditRuleDialog.tsx',
      // Wave C
      'src/features/view/ZoomDialog.tsx',
      'src/features/validation/ValidationErrorDialog.tsx',
      'src/features/structure/StructureControls.tsx',
      'src/features/formatting/MergeConfirmation.tsx',
      'src/features/editing/PasteTextDialog.tsx',
      'src/features/python/PythonTrustDialog.tsx',
      'src/features/files/FileDialogs.tsx',
      'src/features/formulas/InsertFunctionDialog.tsx',
      'src/features/formulas/FunctionArgumentsDialog.tsx',
      'src/features/sparklines/CreateSparklinesDialog.tsx',
      'src/features/sparklines/SparklineDialogs.tsx',
      'src/features/pivot/CreatePivotTableDialog.tsx',
      'src/features/pivot/PivotDialogs.tsx',
      'src/features/pivot/SlicerDialogs.tsx',
      'src/features/pivot/NewSlicerStyleDialog.tsx',
      'src/features/pivot/TimelineDialogs.tsx',
      'src/features/pivot/NewTimelineStyleDialog.tsx',
      'src/features/data/CustomListsDialog.tsx',
      'src/features/data/SortDialog.tsx',
      'src/features/data/RemoveDuplicatesDialog.tsx',
      'src/features/data/TextToColumnsDialog.tsx',
      'src/features/data/DataTableDialog.tsx',
      'src/features/data/GoalSeekDialog.tsx',
      'src/features/data/GoalSeekStatusDialog.tsx',
      'src/features/data/ScenarioManagerDialog.tsx',
      'src/features/data/ScenarioEditDialogs.tsx',
      'src/features/data/ScenarioSummaryDialog.tsx',
      'src/features/data/ForecastSheetDialog.tsx',
      'src/features/data/FilterDropdown.tsx',
      // Sprint 1.2–1.4
      'src/features/formatting/ColorControl.tsx',
      'src/features/formatting/RibbonWeightSubmenu.tsx',
      'src/features/editing/FillSeriesDialog.tsx',
      'src/features/editing/HyperlinkDialog.tsx',
      'src/features/editing/PasteSpecialDialog.tsx',
      'src/features/formulas/EvaluateFormulaDialog.tsx',
      'src/features/formulas/ErrorCheckingDialog.tsx',
      'src/features/formulas/FormulaAuditingDialogs.tsx',
      // Sprint 4.1
      'src/features/page-layout/PageSetupDialog.tsx',
      // Sprint 4.4
      'src/features/protection/ProtectSheetDialog.tsx',
      'src/features/protection/ProtectWorkbookDialog.tsx',
      // Sprint 5.1
      'src/features/protection/AllowEditRangesDialog.tsx',
      'src/features/protection/UnlockRangePasswordDialog.tsx',
      // Sprint 5.5
      'src/features/files/CsvImportDialog.tsx',
      'src/features/files/CsvExportDialog.tsx',
    ];
    for (const relPath of modalDialogFiles) {
      const source = readFileSync(resolve(root, relPath), 'utf8');
      expect(source, `${relPath} must use ModalDialog`).toContain('<ModalDialog');
    }

    const tabPaneViolations: string[] = [];
    const rangePickLabelViolations: string[] = [];
    for (const absPath of featureFiles) {
      const relPath = relative(root, absPath).replace(/\\/gu, '/');
      const source = readFileSync(absPath, 'utf8');
      const dialogTabsMatches = [...source.matchAll(/<DialogTabs(?:\s*<[^>]*>)?([\s\S]*?)\/>/gu)];
      if (dialogTabsMatches.length > 0) {
        const isValid = dialogTabsMatches.every(match => {
          const attrs = match[1] ?? '';
          const isInline = /\binline\b/u.test(attrs);
          if (isInline) {
            return source.includes('el-dialog-tabpane-inline');
          }
          return /\brawBody\b/u.test(source) && /\bsubHeader\s*=/u.test(source) && source.includes('el-dialog-tabpane');
        });
        if (!isValid) {
          tabPaneViolations.push(relPath);
        }
      }
      const rangePickMatches = source.matchAll(/<button\b(?:=>|[^>=]|=(?!>))*?className=["'][^"']*\brange-pick-trigger\b[^"']*["'](?:=>|[^>=]|=(?!>))*?>([\s\S]*?)<\/button>/gu);
      for (const match of rangePickMatches) {
        const label = match[1]?.trim() ?? '';
        if (label !== '...') {
          rangePickLabelViolations.push(`${relPath} (${JSON.stringify(label)})`);
        }
      }
    }
    expect(tabPaneViolations).toEqual([]);
    expect(rangePickLabelViolations).toEqual([]);

    const modalDialogSource = readFileSync(resolve(root, 'src/features/dialogs/ModalDialog.tsx'), 'utf8');
    expect(modalDialogSource).toMatch(/createPortal\([^,]+,\s*document\.body\)/u);

    const css = readFileSync(resolve(root, 'src/styles/app.css'), 'utf8');
    expect(css).toContain('.el-dialog .el-dialog-tabs button');
    expect(css).toContain('.el-dialog-tabpane');
    expect(css).not.toMatch(/\.(?:paste-dialog|field-settings-footer|dv-dialog-footer|select-data-bottom)\b/u);
    expect(css).not.toMatch(/\.shift-dialog\s+\.shift-options\s+input\s*\{[^}]*(?:appearance:\s*none|20px)/u);
  });
});
