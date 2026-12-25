import {
  resolveWorkbookTheme,
  rethemeWorkbookDocument,
  type ThemeEffectPreset,
  type WorkbookTheme,
  type WorkbookThemeColors,
  type WorkbookThemeFonts,
} from '../core/theme';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

export function setWorkbookTheme(
  basis: WorkbookSnapshot,
  theme: WorkbookTheme,
): StructureCommand {
  return {
    kind: 'structure',
    label: `Apply Theme (${theme.name})`,
    document: rethemeWorkbookDocument(basis.document, theme),
  };
}

export function setWorkbookThemeColors(
  basis: WorkbookSnapshot,
  colors: WorkbookThemeColors,
): StructureCommand {
  const current = resolveWorkbookTheme(basis.document.theme);
  const next: WorkbookTheme = {
    ...current,
    colors,
  };
  return {
    kind: 'structure',
    label: `Theme Colors (${colors.name})`,
    document: rethemeWorkbookDocument(basis.document, next),
  };
}

export function setWorkbookThemeFonts(
  basis: WorkbookSnapshot,
  fonts: WorkbookThemeFonts,
): StructureCommand {
  const current = resolveWorkbookTheme(basis.document.theme);
  const next: WorkbookTheme = {
    ...current,
    fonts,
  };
  return {
    kind: 'structure',
    label: `Theme Fonts (${fonts.name})`,
    document: rethemeWorkbookDocument(basis.document, next),
  };
}

export function setWorkbookThemeEffects(
  basis: WorkbookSnapshot,
  effects: ThemeEffectPreset,
  effectsName?: string,
): StructureCommand {
  const current = resolveWorkbookTheme(basis.document.theme);
  const next: WorkbookTheme = {
    ...current,
    effects,
    ...(effectsName ? { effectsName } : {}),
  };
  return {
    kind: 'structure',
    label: `Theme Effects (${effectsName ?? effects})`,
    document: rethemeWorkbookDocument(basis.document, next),
  };
}
