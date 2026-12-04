import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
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

  it('renders NameManagerDialog footer outside .name-manager-body so it stays full-bleed', () => {
    const tableDialogs = readFileSync(resolve(root, 'src/features/tables/TableDialogs.tsx'), 'utf8');
    const bodyStart = tableDialogs.indexOf('<div className="name-manager-body">');
    const bodyEnd = tableDialogs.indexOf('<div className="dialog-actions">', bodyStart);
    expect(bodyStart).toBeGreaterThan(-1);
    expect(bodyEnd).toBeGreaterThan(bodyStart);

    // Count nested <div> openings/closings inside name-manager-body before .dialog-actions;
    // the body wrapper must be closed (balance === 0) before the footer begins.
    const segment = tableDialogs.slice(bodyStart, bodyEnd);
    const opens = (segment.match(/<div\b/gu) ?? []).length;
    const closes = (segment.match(/<\/div>/gu) ?? []).length;
    expect(opens).toBe(closes);
  });

  it('exports ModalDialog, DialogTitleBar, and DialogActions from src/features/dialogs', () => {
    expect(typeof dialogPrimitives.ModalDialog).toBe('function');
    expect(typeof dialogPrimitives.DialogTitleBar).toBe('function');
    expect(typeof dialogPrimitives.DialogActions).toBe('function');
  });
});
