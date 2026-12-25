import { describe, expect, it } from 'vitest';
import {
  builtInStyleToCustomElements,
  effectiveCellStyle,
  excelTableStyles,
  isValidTableStyle,
  normalizeOoxmlTableStyle,
  resolveTableStylePalette,
  tableStyleElementKeys,
  type CustomTableStyle,
} from '../../src/core/table-style';
import { builtInThemes } from '../../src/core/theme';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { WorkbookSession } from '../../src/application/workbook-session';
import {
  applyTableStyleAndClearFormatting,
  createCustomTableStyle,
  deleteCustomTableStyle,
  setDefaultTableStyle,
} from '../../src/application/table-commands';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { buildWorkbookTablesExport } from '../../src/persistence/xlsx/xlsx-tables';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('Excel Table Styles parity', () => {
  it('exposes all 60 built-in Light, Medium, and Dark Excel table styles', () => {
    expect(excelTableStyles).toHaveLength(60);
    expect(excelTableStyles.filter(s => s.category === 'Light')).toHaveLength(21);
    expect(excelTableStyles.filter(s => s.category === 'Medium')).toHaveLength(28);
    expect(excelTableStyles.filter(s => s.category === 'Dark')).toHaveLength(11);

    for (const spec of excelTableStyles) {
      expect(isValidTableStyle(spec.id)).toBe(true);
      expect(normalizeOoxmlTableStyle(spec.id.toLowerCase())).toBe(spec.id);
    }
    expect(isValidTableStyle('None')).toBe(true);
    expect(isValidTableStyle('Blue')).toBe(true);
    expect(isValidTableStyle('Neutral')).toBe(true);
    expect(isValidTableStyle('TableStyleMedium99')).toBe(false);
    expect(normalizeOoxmlTableStyle('none')).toBe('None');
  });

  it('derives Light, Medium, Dark, and None styles live from active theme', () => {
    const berlin = builtInThemes.find(t => t.name === 'Berlin')!;

    const makeTable = (style: typeof excelTableStyles[number]['id'] | 'None') => ({
      id: 'tbl-1',
      name: 'Orders',
      isTable: true,
      area: { sheetId: 'sheet-1', row: 1, column: 1, rows: 4, columns: 2 },
      design: {
        style,
        headerRow: true,
        totalRow: false,
        bandedRows: true,
        bandedColumns: false,
        firstColumn: false,
        lastColumn: false,
        filterButton: true,
      },
    });

    // Medium 2 (Excel default) header uses theme accent1 (Berlin F09415)
    const m2 = makeTable('TableStyleMedium2');
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, [m2], berlin)?.fillRgb).toBe('F09415');
    expect(resolveTableStylePalette('TableStyleMedium2', berlin).headerFill).toBe('F09415');

    // Light 1 has white header with dk1 text
    const l1 = makeTable('TableStyleLight1');
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, [l1], berlin)?.fillRgb).toBe('FFFFFF');

    // Dark 2 has dk1 (000000) header and accent1 band
    const d2 = makeTable('TableStyleDark2');
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, [d2], berlin)?.fillRgb).toBe('000000');
    expect(resolveTableStylePalette('TableStyleDark2', berlin).bandFill).toBe('F09415');

    // None applies no override
    const noneTable = makeTable('None');
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, [noneTable], berlin)).toBeUndefined();
    expect(effectiveCellStyle({ fillRgb: '123456' }, { row: 1, column: 1 }, [noneTable], berlin)).toEqual({
      fillRgb: '123456',
    });
  });

  it('validates and exports exact OOXML TableStyle* names', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const doc: WorkbookDocument = {
      ...base,
      names: [
        {
          id: makeId(),
          name: 'Orders',
          isTable: true,
          area: { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 2 },
          design: {
            style: 'TableStyleDark4',
            headerRow: true,
            totalRow: false,
            bandedRows: true,
            bandedColumns: false,
            firstColumn: false,
            lastColumn: false,
            filterButton: true,
          },
        },
      ],
    };
    expect(() => validateWorkbook(doc)).not.toThrow();
    const exported = buildWorkbookTablesExport(doc, () => 0);
    expect(exported.allTables[0]?.xml).toContain('name="TableStyleDark4"');
  });

  it('creates, applies, validates, undoes, and round-trips custom table styles in .exlt', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const tableId = makeId();
    const initial: WorkbookDocument = {
      ...base,
      names: [
        {
          id: tableId,
          name: 'Orders',
          isTable: true,
          area: { sheetId: sheet.id, row: 1, column: 1, rows: 4, columns: 2 },
          design: {
            style: 'TableStyleMedium2',
            headerRow: true,
            totalRow: true,
            bandedRows: true,
            bandedColumns: false,
            firstColumn: false,
            lastColumn: false,
            filterButton: true,
          },
        },
      ],
    };

    const custom: CustomTableStyle = {
      id: 'CustomTableStyle_brand1',
      name: 'Brand Style',
      elements: {
        wholeTable: { fillRgb: 'F4F4F4', textRgb: '222222' },
        firstRowStripe: { fillRgb: 'DCE6F1' },
        headerRow: { fillRgb: '1F4E79', textRgb: 'FFFFFF', bold: true },
        totalRow: { fillRgb: 'D9E1F2', bold: true },
      },
    };

    const session = new WorkbookSession(initial, { makeId });
    session.execute(createCustomTableStyle(session.capture(), custom, { applyToTableId: tableId, setAsDefault: true }));
    expect(session.active.customTableStyles).toHaveLength(1);
    expect(session.active.defaultTableStyle).toBe('CustomTableStyle_brand1');
    expect(session.active.names[0]?.design?.style).toBe('CustomTableStyle_brand1');
    expect(() => validateWorkbook(session.active)).not.toThrow();

    // Check element precedence
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, session.active.names, undefined, session.active.customTableStyles)).toEqual({
      fillRgb: '1F4E79',
      textRgb: 'FFFFFF',
      bold: true,
    });
    expect(effectiveCellStyle(undefined, { row: 2, column: 1 }, session.active.names, undefined, session.active.customTableStyles)).toEqual({
      fillRgb: 'DCE6F1',
      textRgb: '222222',
    });

    // Exported XLSX writes the exact custom style name
    const exported = buildWorkbookTablesExport(session.active, () => 0);
    expect(exported.allTables[0]?.xml).toContain('name="Brand Style"');

    // Full XLSX export -> re-import preserves custom style definition and element colors
    const xlsx = await writeXlsx(session.active);
    const reimported = await importXlsx(xlsx.blob);
    expect(reimported.document.customTableStyles).toHaveLength(1);
    const impStyle = reimported.document.customTableStyles![0]!;
    expect(impStyle.name).toBe('Brand Style');
    expect(impStyle.elements.headerRow?.fillRgb).toBe('1F4E79');
    expect(impStyle.elements.firstRowStripe?.fillRgb).toBe('DCE6F1');
    expect(reimported.document.names[0]?.design?.style).toBe(impStyle.id);

    // .exlt package round-trips customTableStyles & defaultTableStyle
    const pkg = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(pkg);
    expect(loaded.customTableStyles).toEqual([custom]);
    expect(loaded.defaultTableStyle).toBe('CustomTableStyle_brand1');

    // Undo restores prior state
    session.undo();
    expect(session.active.customTableStyles).toBeUndefined();
    expect(session.active.names[0]?.design?.style).toBe('TableStyleMedium2');
  });

  it('validates and cycles stripeSize (1-9) for custom table row stripes', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const tableId = makeId();
    const custom: CustomTableStyle = {
      id: 'CustomTableStyle_stripe2',
      name: 'Two Row Stripe',
      elements: {
        firstRowStripe: { fillRgb: '112233', stripeSize: 2 },
        secondRowStripe: { fillRgb: 'AABBCC', stripeSize: 1 },
      },
    };
    const doc: WorkbookDocument = {
      ...base,
      customTableStyles: [custom],
      names: [
        {
          id: tableId,
          name: 'Striped',
          isTable: true,
          area: { sheetId: sheet.id, row: 1, column: 1, rows: 6, columns: 2 },
          design: {
            style: custom.id,
            headerRow: true,
            totalRow: false,
            bandedRows: true,
            bandedColumns: false,
            firstColumn: false,
            lastColumn: false,
            filterButton: true,
          },
        },
      ],
    };
    expect(() => validateWorkbook(doc)).not.toThrow();
    expect(effectiveCellStyle(undefined, { row: 2, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('112233');
    expect(effectiveCellStyle(undefined, { row: 3, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('112233');
    expect(effectiveCellStyle(undefined, { row: 4, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('AABBCC');
    expect(effectiveCellStyle(undefined, { row: 5, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('112233');
  });

  it('supports apply-and-clear, duplicate, set-default, and delete table style commands', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const tableId = makeId();
    const cellId = makeId();
    const custom: CustomTableStyle = {
      id: 'CustomTableStyle_ctx1',
      name: 'Ctx Style',
      elements: {
        headerRow: { fillRgb: '224466', textRgb: 'FFFFFF', bold: true },
      },
    };
    const initial: WorkbookDocument = {
      ...base,
      customTableStyles: [custom],
      sheets: [{
        ...sheet,
        cells: [
          {
            id: cellId,
            row: 1,
            column: 1,
            content: { kind: 'text', value: 'Header' },
            style: { fillRgb: 'FF0000', bold: true, numberFormat: '@' },
          },
        ],
      }],
      names: [{
        id: tableId,
        name: 'Sales',
        isTable: true,
        area: { sheetId: sheet.id, row: 1, column: 1, rows: 3, columns: 2 },
        design: {
          style: custom.id,
          headerRow: true,
          totalRow: false,
          bandedRows: true,
          bandedColumns: false,
          firstColumn: false,
          lastColumn: false,
          filterButton: true,
        },
      }],
    };

    const session = new WorkbookSession(initial, { makeId });

    // Apply and clear formatting removes fill/bold override while preserving numberFormat
    session.execute(applyTableStyleAndClearFormatting(session.capture(), tableId, 'TableStyleMedium3'));
    expect(session.active.names[0]?.design?.style).toBe('TableStyleMedium3');
    expect(session.active.sheets[0]?.cells[0]?.style).toEqual({ numberFormat: '@' });

    // Set as default
    session.execute(setDefaultTableStyle(session.capture(), custom.id));
    expect(session.active.defaultTableStyle).toBe(custom.id);

    // Delete custom style clears default and resets referencing tables
    session.execute(deleteCustomTableStyle(session.capture(), custom.id));
    expect(session.active.customTableStyles).toBeUndefined();
    expect(session.active.defaultTableStyle).toBeUndefined();

    // Duplicate built-in converts palette into editable elements
    const dupElements = builtInStyleToCustomElements('TableStyleMedium2', builtInThemes.find(t => t.name === 'Berlin'));
    expect(dupElements.headerRow?.fillRgb).toBe('F09415');
    expect(dupElements.firstRowStripe?.fillRgb).toBeDefined();
  });

  it('supports pattern fillDetails on custom table style elements with .exlt round-trip', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const tableId = makeId();
    const custom: CustomTableStyle = {
      id: 'CustomTableStyle_pat1',
      name: 'Pattern Style',
      elements: {
        firstRowStripe: {
          fillRgb: 'E2EFDA',
          fillDetails: { pattern: 'lightDown', patternRgb: '385723' },
        },
        headerRow: { fillRgb: '385723', textRgb: 'FFFFFF', bold: true },
      },
    };
    const doc: WorkbookDocument = {
      ...base,
      customTableStyles: [custom],
      names: [{
        id: tableId,
        name: 'Patterned',
        isTable: true,
        area: { sheetId: sheet.id, row: 1, column: 1, rows: 4, columns: 2 },
        design: {
          style: custom.id,
          headerRow: true,
          totalRow: false,
          bandedRows: true,
          bandedColumns: false,
          firstColumn: false,
          lastColumn: false,
          filterButton: true,
        },
      }],
    };

    expect(() => validateWorkbook(doc)).not.toThrow();
    const bodyStyle = effectiveCellStyle(undefined, { row: 2, column: 1 }, doc.names, undefined, doc.customTableStyles);
    expect(bodyStyle?.fillRgb).toBe('E2EFDA');
    expect(bodyStyle?.fillDetails).toEqual({ pattern: 'lightDown', patternRgb: '385723' });

    // Solid header overrides pattern cleanly
    const headerStyle = effectiveCellStyle(undefined, { row: 1, column: 1 }, doc.names, undefined, doc.customTableStyles);
    expect(headerStyle?.fillRgb).toBe('385723');
    expect(headerStyle?.fillDetails).toBeUndefined();

    const pkg = await saveNativePackage(doc);
    const loaded = await loadNativePackage(pkg);
    expect(loaded.customTableStyles).toEqual([custom]);
  });

  it('supports all 13 Excel table elements including corner cells', () => {
    expect(tableStyleElementKeys).toEqual([
      'wholeTable',
      'firstColumnStripe',
      'secondColumnStripe',
      'firstRowStripe',
      'secondRowStripe',
      'lastColumn',
      'firstColumn',
      'headerRow',
      'totalRow',
      'firstHeaderCell',
      'lastHeaderCell',
      'firstTotalCell',
      'lastTotalCell',
    ]);

    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const custom: CustomTableStyle = {
      id: 'CustomTableStyle_corners1',
      name: 'Corners',
      elements: {
        headerRow: { fillRgb: '111111', textRgb: 'FFFFFF' },
        totalRow: { fillRgb: '222222', textRgb: 'FFFFFF' },
        firstHeaderCell: { fillRgb: 'AA0000', textRgb: 'FFFFFF' },
        lastHeaderCell: { fillRgb: '00AA00', textRgb: 'FFFFFF' },
        firstTotalCell: { fillRgb: '0000AA', textRgb: 'FFFFFF' },
        lastTotalCell: { fillRgb: 'AAAA00', textRgb: '000000' },
      },
    };
    const doc: WorkbookDocument = {
      ...base,
      customTableStyles: [custom],
      names: [{
        id: makeId(),
        name: 'CornerTbl',
        isTable: true,
        area: { sheetId: sheet.id, row: 1, column: 1, rows: 4, columns: 3 },
        design: {
          style: custom.id,
          headerRow: true,
          totalRow: true,
          bandedRows: true,
          bandedColumns: false,
          firstColumn: false,
          lastColumn: false,
          filterButton: true,
        },
      }],
    };
    expect(() => validateWorkbook(doc)).not.toThrow();
    expect(effectiveCellStyle(undefined, { row: 1, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('AA0000');
    expect(effectiveCellStyle(undefined, { row: 1, column: 2 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('111111');
    expect(effectiveCellStyle(undefined, { row: 1, column: 3 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('00AA00');
    expect(effectiveCellStyle(undefined, { row: 4, column: 1 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('0000AA');
    expect(effectiveCellStyle(undefined, { row: 4, column: 2 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('222222');
    expect(effectiveCellStyle(undefined, { row: 4, column: 3 }, doc.names, undefined, doc.customTableStyles)?.fillRgb).toBe('AAAA00');
  });
});
