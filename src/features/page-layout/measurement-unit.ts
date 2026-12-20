import { measurementUnitForLocale, type PageMeasurementUnit } from '../../core/page-setup';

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
