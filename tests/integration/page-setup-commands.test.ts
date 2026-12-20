import { describe, expect, it } from 'vitest';
import {
  clearPrintArea,
  formatPrintAreaAddress,
  formatRepeatColumns,
  formatRepeatRows,
  insertPageBreak,
  parsePrintAreaAddress,
  parseRepeatColumns,
  parseRepeatRows,
  removePageBreak,
  resetAllPageBreaks,
  setPageHeaderFooter,
  setPageMargins,
  setPageOrientation,
  setPageScaleMode,
  setPageSheetOptions,
  setPaperSize,
  setPrintArea,
  setPrintTitles,
} from '../../src/application/page-setup-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { marginPresets } from '../../src/core/page-setup';
import { newWorkbook } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';

function makeSession() {
  let seq = 0;
  const makeId = () => `10000000-0000-4000-8000-${String(++seq).padStart(12, '0')}`;
  const wb = newWorkbook(makeId);
  const sheetId = wb.sheets[0]!.id;
  const session = new WorkbookSession(wb, { makeId });
  return { session, sheetId };
}

describe('page-setup commands and .exlt v1 round-trip', () => {
  it('supports atomic Undo/Redo across page setup commands', () => {
    const { session, sheetId } = makeSession();

    session.execute(setPageOrientation(session.capture(), sheetId, 'landscape'));
    expect(session.active.sheets[0]!.pageSetup?.orientation).toBe('landscape');

    session.execute(setPaperSize(session.capture(), sheetId, 'a4'));
    session.execute(setPageMargins(session.capture(), sheetId, marginPresets[2]!.margins));
    session.execute(setPageScaleMode(session.capture(), sheetId, { kind: 'fitTo', width: 1, height: 2 }));
    session.execute(setPrintArea(session.capture(), sheetId, { row: 1, column: 1, rows: 10, columns: 4 }));
    session.execute(setPrintTitles(session.capture(), sheetId, {
      repeatRows: { start: 1, end: 2 },
      repeatColumns: { start: 1, end: 1 },
    }));
    session.execute(setPageHeaderFooter(session.capture(), sheetId, {
      oddHeader: { center: '&[Tab]' },
      oddFooter: { right: 'Page &[Page] of &[Pages]' },
    }));
    session.execute(setPageSheetOptions(session.capture(), sheetId, {
      printGridlines: true,
      printHeadings: true,
      centerHorizontally: true,
      pageOrder: 'overThenDown',
      blackAndWhite: true,
    }));
    session.execute(insertPageBreak(session.capture(), sheetId, { row: 6, column: 3 }));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([6]);
    expect(session.active.sheets[0]!.pageSetup?.colBreaks).toEqual([3]);

    session.execute(removePageBreak(session.capture(), sheetId, { row: 6, column: 3 }));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toBeUndefined();
    expect(session.active.sheets[0]!.pageSetup?.colBreaks).toBeUndefined();

    session.undo();
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([6]);

    session.execute(resetAllPageBreaks(session.capture(), sheetId));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toBeUndefined();

    session.execute(clearPrintArea(session.capture(), sheetId));
    expect(session.active.sheets[0]!.pageSetup?.printArea).toBeUndefined();
  });

  it('round-trips complete pageSetup losslessly through .exlt v1', async () => {
    const { session, sheetId } = makeSession();

    session.execute(setPageOrientation(session.capture(), sheetId, 'landscape'));
    session.execute(setPaperSize(session.capture(), sheetId, 'a3'));
    session.execute(setPageMargins(session.capture(), sheetId, marginPresets[1]!.margins));
    session.execute(setPageScaleMode(session.capture(), sheetId, { kind: 'fitTo', width: 2, height: 0 }));
    session.execute(setPrintArea(session.capture(), sheetId, { row: 2, column: 1, rows: 15, columns: 6 }));
    session.execute(setPrintTitles(session.capture(), sheetId, {
      repeatRows: { start: 1, end: 1 },
      repeatColumns: { start: 1, end: 2 },
    }));
    session.execute(insertPageBreak(session.capture(), sheetId, { row: 8, column: 4 }));
    session.execute(setPageHeaderFooter(session.capture(), sheetId, {
      differentOddEven: true,
      oddHeader: { left: '&[Date]', center: '&[Tab]' },
      evenFooter: { right: 'Page &[Page]' },
    }));
    session.execute(setPageSheetOptions(session.capture(), sheetId, {
      printGridlines: true,
      centerVertically: true,
      pageOrder: 'overThenDown',
    }));

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    expect(loaded.sheets[0]!.pageSetup).toEqual(session.active.sheets[0]!.pageSetup);
  });

  it('parses and formats print area and print title addresses', () => {
    expect(parsePrintAreaAddress('$A$1:$D$20')).toEqual({ row: 1, column: 1, rows: 20, columns: 4 });
    expect(parsePrintAreaAddress('Sheet1!B2:C5')).toEqual({ row: 2, column: 2, rows: 4, columns: 2 });
    expect(parsePrintAreaAddress('')).toBeUndefined();
    expect(parsePrintAreaAddress('not-a-range')).toBe('invalid');
    expect(formatPrintAreaAddress({ row: 1, column: 1, rows: 20, columns: 4 })).toBe('$A$1:$D$20');

    expect(parseRepeatRows('$1:$2')).toEqual({ start: 1, end: 2 });
    expect(formatRepeatRows({ start: 1, end: 2 })).toBe('$1:$2');
    expect(parseRepeatRows('bad')).toBe('invalid');

    expect(parseRepeatColumns('$A:$C')).toEqual({ start: 1, end: 3 });
    expect(formatRepeatColumns({ start: 1, end: 3 })).toBe('$A:$C');
    expect(parseRepeatColumns('123')).toBe('invalid');
  });
});
