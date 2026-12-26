import { measurementUnitForLocale, type PageMeasurementUnit, type RulerUnitsPreference } from '../../core/page-setup';

/**
 * Detects the active measurement unit (`'cm'` or `'in'`) using the explicit locale,
 * browser timezone, and preferred languages so metric machines with English browser UI
 * display centimeters automatically.
 */
export function detectMeasurementUnit(locale?: string): PageMeasurementUnit {
  let timeZone: string | undefined;
  try {
    timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  } catch {
    timeZone = undefined;
  }
  const languages = typeof navigator !== 'undefined' && Array.isArray(navigator.languages)
    ? navigator.languages
    : undefined;
  return measurementUnitForLocale(locale, { timeZone, languages });
}

/**
 * Resolves the effective measurement unit honoring an explicit Advanced Options preference
 * (`'in' | 'cm' | 'mm'`) or falling back to locale/timezone detection when `'default'`.
 */
export function resolveMeasurementUnit(
  rulerUnits?: RulerUnitsPreference,
  locale?: string,
): PageMeasurementUnit {
  if (rulerUnits === 'in' || rulerUnits === 'cm' || rulerUnits === 'mm') return rulerUnits;
  return detectMeasurementUnit(locale);
}
