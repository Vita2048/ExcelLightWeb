import { describe, expect, it } from 'vitest';
import { createPivotTable, deleteCustomPivotStyle, saveCustomPivotStyle, setDefaultPivotStyle } from '../../src/application/pivot-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { clonePivotStyleToCustom, isValidPivotStyle, pivotStyleElementKeys, resolvePivotStylePalette, type CustomPivotStyle } from '../../src/core/pivot-style';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { readProbeParts } from '../../src/persistence/bounded-zip';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function buildSalesDoc(makeId: () => string): WorkbookDocument {
  const base = newWorkbook(makeId);
  return {
    ...base,
    sheets: [{
      ...base.sheets[0]!,
      name: 'Sales',
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Region' } },
        { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Amount' } },
        { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'North' } },
        { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 100 } },
        { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'South' } },
        { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 200 } },
      ],
    }],
  };
}

describe('Custom PivotTable Styles (Option B)', () => {
  it('defines 24 PivotTable style elements, resolves custom palettes, and clones built-in styles', () => {
    expect(pivotStyleElementKeys.length).toBe(24);
    const custom: CustomPivotStyle = {
      id: 'CustomPivotStyle_test1',
      name: 'Corporate Slate',
      elements: {
        wholeTable: { fillRgb: 'F4F5F7', textRgb: '172B4D', borderRgb: 'C1C7D0', borderInner: true },
        headerRow: { fillRgb: '1D4ED8', textRgb: 'FFFFFF', bold: true },
        totalRow: { fillRgb: '0F172A', textRgb: 'FFFFFF', bold: true },
        firstRowStripe: { fillRgb: 'E2E8F0', stripeSize: 2 },
        firstSubtotalRow: { fillRgb: 'CBD5E1', textRgb: '0F172A', bold: true },
        pageFieldLabels: { fillRgb: 'DBEAFE', textRgb: '1E3A8A', bold: true },
        pageFieldValues: { fillRgb: 'EFF6FF', textRgb: '1E3A8A' },
      },
    };
    expect(isValidPivotStyle(custom.id, undefined, [custom])).toBe(true);
    expect(isValidPivotStyle(custom.id)).toBe(false);

    const palette = resolvePivotStylePalette(custom.id, undefined, undefined, [custom]);
    expect(palette.headerFill).toBe('1D4ED8');
    expect(palette.totalFill).toBe('0F172A');
    expect(palette.subtotalFill).toBe('CBD5E1');
    expect(palette.bandFill).toBe('E2E8F0');
    expect(palette.filterFill).toBe('EFF6FF');
    expect(palette.hasInnerGrid).toBe(true);

    const cloned = clonePivotStyleToCustom('PivotStyleMedium16', 'CustomPivotStyle_dup1', 'Cloned Medium 16');
    expect(cloned.id).toBe('CustomPivotStyle_dup1');
    expect(cloned.elements.headerRow).toBeDefined();
  });

  it('saves, applies, sets default, deletes custom PivotTable styles, and round-trips .exlt and .xlsx', async () => {
    const makeId = makeGuidFactory();
    const doc = buildSalesDoc(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 } },
      target: { sheetId, row: 1, column: 4 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    const custom: CustomPivotStyle = {
      id: 'CustomPivotStyle_exec1',
      name: 'Exec Pivot',
      elements: {
        headerRow: { fillRgb: '2563EB', textRgb: 'FFFFFF', bold: true },
        totalRow: { fillRgb: '1E293B', textRgb: 'FFFFFF', bold: true },
        grandTotalColumn: { fillRgb: '0F172A', textRgb: 'FFFFFF', bold: true },
        firstRowStripe: { fillRgb: 'DBEAFE', stripeSize: 2 },
      },
    };
    session.execute(saveCustomPivotStyle(session.capture(), custom, makeId, {
      applyToPivotId: pivotId,
      setAsDefault: true,
    }));
    expect(session.active.customPivotStyles).toEqual([custom]);
    expect(session.active.defaultPivotStyle).toBe(custom.id);
    expect(session.active.pivots![0]!.style).toBe(custom.id);

    // .exlt v1 round-trip
    const savedExlt = await saveNativePackage(session.active);
    const loadedExlt = await loadNativePackage(savedExlt);
    expect(loadedExlt.customPivotStyles).toEqual([custom]);
    expect(loadedExlt.defaultPivotStyle).toBe(custom.id);

    // .xlsx round-trip
    const { blob } = await writeXlsx(session.active);
    const parts = await readProbeParts(blob);
    const stylesXml = new TextDecoder().decode(parts.get('xl/styles.xml')!);
    expect(stylesXml).toContain('pivot="1" table="0"');
    expect(stylesXml).toContain('defaultPivotStyle="Exec Pivot"');
    expect(stylesXml).toContain('name="Exec Pivot"');
    expect(stylesXml).toContain('type="lastColumn"');
    expect(stylesXml).not.toContain('type="grandTotalColumn"');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.document.customPivotStyles?.length).toBe(1);
    expect(reimported.document.customPivotStyles![0]!.name).toBe('Exec Pivot');
    expect(reimported.document.customPivotStyles![0]!.elements.grandTotalColumn).toEqual({
      fillRgb: '0F172A',
      textRgb: 'FFFFFF',
      bold: true,
    });
    expect(reimported.document.defaultPivotStyle).toBe(reimported.document.customPivotStyles![0]!.id);
    expect(reimported.document.pivots![0]!.style).toBe(reimported.document.customPivotStyles![0]!.id);

    // Reset default & delete custom style restores fallback
    session.execute(setDefaultPivotStyle(session.capture(), 'PivotStyleMedium16'));
    session.execute(deleteCustomPivotStyle(session.capture(), custom.id, makeId));
    expect(session.active.customPivotStyles).toBeUndefined();
    expect(session.active.pivots![0]!.style).toBe('PivotStyleMedium16');
  });

  it('matches Excel built-in PivotTable style templates across Light, Medium, and Dark', () => {
    const light16 = resolvePivotStylePalette('PivotStyleLight16');
    expect(light16.plainFill).toBe('FFFFFF');
    expect(light16.hasInnerGrid).toBeUndefined();
    expect(light16.shadeSingleLevelRowHeaders).toBeUndefined();

    const light14 = resolvePivotStylePalette('PivotStyleLight14');
    expect(light14.headerFill).toBe('FFFFFF');
    expect(light14.rowHeaderFill).toBe('FFFFFF');
    expect(light14.subtotalFill).toBe('FFFFFF');
    expect(light14.totalFill).toBe('FFFFFF');
    expect(light14.plainFill).toBe('FFFFFF');
    expect(light14.bodyText).toBe('548235');

    const med12 = resolvePivotStylePalette('PivotStyleMedium12');
    expect(med12.headerText).toBe('FFFFFF');
    expect(med12.shadeSingleLevelRowHeaders).toBeUndefined();

    const light23 = resolvePivotStylePalette('PivotStyleLight23');
    expect(light23.headerFill).toBe('FFFFFF');
    expect(light23.totalFill).toBe('FFFFFF');
    expect(light23.hasInnerGrid).toBe(true);

    const med16 = resolvePivotStylePalette('PivotStyleMedium16');
    expect(med16.headerFill).toBe('000000');
    expect(med16.headerText).toBe('FFFFFF');
    expect(med16.totalFill).toBe('000000');
    expect(med16.totalText).toBe('FFFFFF');
    expect(med16.plainFill).toBe('DAE3F3');
    expect(med16.hasInnerGrid).toBe(true);
    expect(med16.shadeSingleLevelRowHeaders).toBe(true);

    const dark16 = resolvePivotStylePalette('PivotStyleDark16');
    expect(dark16.bodyText).toBe('FFFFFF');
    expect(dark16.hasHorizontalLines).toBe(true);
    expect(dark16.hasInnerGrid).toBeUndefined();

    const dark23 = resolvePivotStylePalette('PivotStyleDark23');
    expect(dark23.bodyText).toBe('FFFFFF');
    expect(dark23.hasInnerGrid).toBe(true);
  });

  it('preserves SalesDashboard.exlt blue PivotTable look via CustomPivotStyle_SalesBlue', async () => {
    const { readFileSync } = await import('node:fs');
    const { resolve } = await import('node:path');
    const raw = readFileSync(resolve('docs/showcase/SalesDashboard.exlt'));
    const loaded = await loadNativePackage(new Blob([raw], { type: 'application/zip' }));
    const pivot = loaded.pivots![0]!;
    expect(pivot.style).toBe('CustomPivotStyle_SalesBlue');
    expect(loaded.customPivotStyles?.some(s => s.id === 'CustomPivotStyle_SalesBlue')).toBe(true);
    const palette = resolvePivotStylePalette(pivot.style, loaded.theme, loaded.customTableStyles, loaded.customPivotStyles);
    expect(palette.headerFill).toBe('4472C4');
    expect(palette.headerText).toBe('FFFFFF');
    expect(palette.totalFill).toBe('4472C4');
  });

  it('exports only valid ECMA-376 ST_TableStyleType values for SalesDashboard.exlt', async () => {
    const validTableStyleTypes = new Set([
      'wholeTable',
      'headerRow',
      'totalRow',
      'firstColumn',
      'lastColumn',
      'firstRowStripe',
      'secondRowStripe',
      'firstColumnStripe',
      'secondColumnStripe',
      'firstHeaderCell',
      'lastHeaderCell',
      'firstTotalCell',
      'lastTotalCell',
      'firstSubtotalColumn',
      'secondSubtotalColumn',
      'thirdSubtotalColumn',
      'firstSubtotalRow',
      'secondSubtotalRow',
      'thirdSubtotalRow',
      'blankRow',
      'firstColumnSubheading',
      'secondColumnSubheading',
      'thirdColumnSubheading',
      'firstRowSubheading',
      'secondRowSubheading',
      'thirdRowSubheading',
      'pageFieldLabels',
      'pageFieldValues',
    ]);
    const { readFileSync } = await import('node:fs');
    const { resolve } = await import('node:path');
    const raw = readFileSync(resolve('docs/showcase/SalesDashboard.exlt'));
    const loaded = await loadNativePackage(new Blob([raw], { type: 'application/zip' }));
    const { blob } = await writeXlsx(loaded);
    const parts = await readProbeParts(blob);
    const stylesXml = new TextDecoder().decode(parts.get('xl/styles.xml')!);
    const matches = [...stylesXml.matchAll(/<tableStyleElement\b[^>]*\btype="([^"]+)"/g)];
    expect(matches.length).toBeGreaterThan(0);
    const types = matches.map(m => m[1]!);
    for (const type of types) {
      expect(validTableStyleTypes.has(type), `Unexpected ST_TableStyleType "${type}"`).toBe(true);
    }
    expect(types).toContain('lastColumn');
    expect(types).not.toContain('grandTotalColumn');
  });
});
