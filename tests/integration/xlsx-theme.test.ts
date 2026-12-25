import { describe, expect, it } from 'vitest';
import { BlobReader, TextWriter, ZipReader } from '@zip.js/zip.js';
import { builtInThemes } from '../../src/core/theme';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function readZipTextMap(blob: Blob): Promise<Map<string, string>> {
  const reader = new ZipReader(new BlobReader(blob), { useWebWorkers: false });
  const map = new Map<string, string>();
  try {
    for (const entry of await reader.getEntries()) {
      if (entry.directory || !entry.getData) continue;
      map.set(entry.filename, await entry.getData(new TextWriter()));
    }
  } finally {
    await reader.close();
  }
  return map;
}

describe('Workbook theme persistence (.exlt v1 & OOXML xl/theme/theme1.xml)', () => {
  it('round-trips WorkbookTheme and semantic cell theme refs through .exlt v1', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const officeTheme = builtInThemes.find(t => t.name === 'Office')!;
    const doc: WorkbookDocument = {
      ...base,
      theme: officeTheme,
      sheets: [{
        ...base.sheets[0]!,
        cells: [{
          id: makeId(),
          row: 1,
          column: 1,
          content: { kind: 'text', value: 'Hello' },
          style: {
            fillRgb: officeTheme.colors.accent1,
            fillTheme: { slot: 'accent1', tint: 0.4 },
            textRgb: officeTheme.colors.dk1,
            textTheme: { slot: 'dk1' },
            fontFamily: officeTheme.fonts.minor,
            fontScheme: 'minor',
          },
        }],
      }],
    };

    const blob = await saveNativePackage(doc);
    const loaded = await loadNativePackage(blob);
    expect(loaded.theme).toEqual(officeTheme);
    const style = loaded.sheets[0]!.cells[0]!.style!;
    expect(style.fillTheme).toEqual({ slot: 'accent1', tint: 0.4 });
    expect(style.textTheme).toEqual({ slot: 'dk1' });
    expect(style.fontScheme).toBe('minor');
  });

  it('writes xl/theme/theme1.xml and preserves Aptos Narrow font[0] and theme/tint attrs across XLSX round-trip', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const officeTheme = builtInThemes.find(t => t.name === 'Office')!;
    const doc: WorkbookDocument = {
      ...base,
      theme: officeTheme,
      sheets: [{
        ...base.sheets[0]!,
        cells: [{
          id: makeId(),
          row: 1,
          column: 1,
          content: { kind: 'text', value: 'Themed Header' },
          style: {
            fillRgb: officeTheme.colors.accent1,
            fillTheme: { slot: 'accent1' },
            fontFamily: officeTheme.fonts.minor,
            fontScheme: 'minor',
          },
        }],
      }],
    };

    const { blob } = await writeXlsx(doc);
    const parts = await readZipTextMap(blob);

    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/theme/theme1.xml"');
    expect(parts.get('xl/_rels/workbook.xml.rels')).toContain('Target="theme/theme1.xml"');
    const themeXml = parts.get('xl/theme/theme1.xml')!;
    expect(themeXml.indexOf('<a:dk1>')).toBeLessThan(themeXml.indexOf('<a:lt1>'));
    expect(themeXml.indexOf('<a:dk2>')).toBeLessThan(themeXml.indexOf('<a:lt2>'));
    expect(themeXml).toContain('<a:objectDefaults/><a:extraClrSchemeLst/>');
    expect(themeXml).toContain('typeface="Aptos Display"');
    expect(themeXml).toContain('typeface="Aptos Narrow"');
    expect(themeXml).toContain(`val="${officeTheme.colors.accent1}"`);

    const stylesXml = parts.get('xl/styles.xml')!;
    expect(stylesXml).toContain('<font><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font>');
    expect(stylesXml).toContain('<fgColor theme="4"/>');

    const { document: reimported } = await importXlsx(blob, { makeId });
    expect(reimported.theme?.fonts.major).toBe('Aptos Display');
    expect(reimported.theme?.fonts.minor).toBe('Aptos Narrow');
    expect(reimported.theme?.colors.accent1).toBe(officeTheme.colors.accent1);
    const cellStyle = reimported.sheets[0]!.cells[0]!.style!;
    expect(cellStyle.fillTheme).toEqual({ slot: 'accent1' });
    expect(cellStyle.fontScheme).toBe('minor');
  });
});
