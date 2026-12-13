import { describe, expect, it } from 'vitest';
import { groupAxis, setOutlineSettings, toggleOutlineGroup } from '../../src/application/outline-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { computeOutlineGroups } from '../../src/core/outline';
import { documentLimits, newWorkbook } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('XLSX outline OOXML import and export', () => {
  it('round-trips <sheetPr><outlinePr>, <sheetFormatPr outlineLevelRow/Col>, and row/col outlineLevel & collapsed', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const session = new WorkbookSession(doc, { makeId });
    const sheetId = doc.sheets[0]!.id;

    session.execute(setOutlineSettings(session.capture(), sheetId, { summaryBelow: false, summaryRight: false })!);
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 2, end: 4 }])!);
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 3, end: 4 }])!);
    session.execute(groupAxis(session.capture(), sheetId, 'column', [{ start: 2, end: 4 }])!);

    const rowGroups = computeOutlineGroups(session.active.sheets[0]!.rows, false, documentLimits.rows);
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', rowGroups[1]!, false)!);

    const exported = await writeXlsx(session.active);
    const parts = await readProbeParts(exported.blob);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);

    expect(sheetXml).toContain('<sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>');
    expect(sheetXml).toContain('outlineLevelRow="2"');
    expect(sheetXml).toContain('outlineLevelCol="1"');
    expect(sheetXml).toContain('outlineLevel="2"');
    expect(sheetXml).toContain('collapsed="1"');
    expect(sheetXml).toContain('<col min="2" max="4" outlineLevel="1"/>');

    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory() });
    expect(imported.report.issues).toEqual([]);
    const importedSheet = imported.document.sheets[0]!;
    expect(importedSheet.outline).toEqual({ summaryBelow: false, summaryRight: false });
    expect(importedSheet.rows.find(r => r.index === 2)?.collapsed).toBe(true);
    expect(importedSheet.rows.filter(r => r.outlineLevel).map(r => [r.index, r.outlineLevel, !!r.hidden])).toEqual([
      [2, 1, false],
      [3, 2, true],
      [4, 2, true],
    ]);
    expect(importedSheet.columns.filter(c => c.outlineLevel).map(c => [c.index, c.outlineLevel])).toEqual([
      [2, 1], [3, 1], [4, 1],
    ]);
  });
});
