import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { BlobReader, TextWriter, ZipReader } from '@zip.js/zip.js';
import { createGoalSeekSession, runGoalSeek } from '../../src/calculation/goal-seek';
import { calculateNative } from '../../src/calculation/native-calculator';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';
import { emptySheet, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

const oraclePath = resolve(import.meta.dirname, '../fixtures/formulas/what-if-excel.json');
const oracle = JSON.parse(readFileSync(oraclePath, 'utf8')) as {
  excelVersion: string;
  excelBuild: string;
  capturedAt: string;
  dataTables: Array<{
    id: string;
    tableRange: string;
    resultRange: string;
    rowInput: string | null;
    colInput: string | null;
    formulaXml: string;
    results: Array<Array<{ kind: 'number' | 'error' | 'boolean' | 'text' | 'blank'; value: unknown }>>;
  }>;
  goalSeek: Array<{
    id: string;
    setCell: string;
    goal: number;
    changingCell: string;
    found: boolean;
    solvedX: { kind: string; value: number };
    resultValue: { kind: string; value: number };
  }>;
};

function makeIdFactory() {
  let n = 0;
  return () => `o-${++n}`;
}

function num(id: string, row: number, column: number, value: number): CellDocument {
  return { id, row, column, content: { kind: 'number', value } };
}

function formula(id: string, row: number, column: number, source: string, extent?: { rows: number; columns: number }): CellDocument {
  return {
    id, row, column,
    content: extent ? { kind: 'formula', source, arrayExtent: extent } : { kind: 'formula', source },
    ...(extent && extent.rows * extent.columns > 1 ? { spillExtent: extent } : {}),
  };
}

function docOf(cells: CellDocument[]): WorkbookDocument {
  return {
    id: 'wb-oracle',
    formatVersion: 1,
    dateSystem: '1900',
    names: [],
    sheets: [{ ...emptySheet('s1', 'Sheet1'), cells }],
  };
}

async function readSheet1Xml(blob: Blob): Promise<string> {
  const reader = new ZipReader(new BlobReader(blob));
  const entries = await reader.getEntries();
  const entry = entries.find(e => e.filename === 'xl/worksheets/sheet1.xml');
  const xml = entry && !entry.directory ? await entry.getData!(new TextWriter()) : '';
  await reader.close();
  return xml;
}

describe(`Excel ${oracle.excelVersion} build ${oracle.excelBuild} COM oracle: What-If Data Tables & Goal Seek`, () => {
  const dtBuilders: Record<string, () => WorkbookDocument> = {
    'two-var-transitive': () => docOf([
      num('d1', 1, 4, 1), num('e1', 1, 5, 1),
      formula('a2', 2, 1, '=D1*10'), formula('a3', 3, 1, '=A2+E1'),
      num('b3', 3, 2, 1), num('c3', 3, 3, 2), num('d3', 3, 4, 3),
      num('a4', 4, 1, 4), num('a5', 5, 1, 5),
      formula('tbl', 4, 2, '=TABLE(D1,E1)', { rows: 2, columns: 3 }),
    ]),
    'one-var-row-multi': () => docOf([
      num('a1', 1, 1, 10),
      num('b3', 3, 2, 2), num('c3', 3, 3, 3), num('d3', 3, 4, 4),
      formula('a4', 4, 1, '=A1*2'), formula('a5', 5, 1, '=A1^2'),
      formula('tbl', 4, 2, '=TABLE(A1,)', { rows: 2, columns: 3 }),
    ]),
    'one-var-col-multi': () => docOf([
      num('a1', 1, 1, 5),
      formula('b3', 3, 2, '=A1+10'), formula('c3', 3, 3, '=A1*3'),
      num('a4', 4, 1, 1), num('a5', 5, 1, 2), num('a6', 6, 1, 3),
      formula('tbl', 4, 2, '=TABLE(,A1)', { rows: 3, columns: 2 }),
    ]),
    'one-var-col-error-axis': () => docOf([
      num('a1', 1, 1, 1),
      formula('b3', 3, 2, '=A1+1'),
      formula('a4', 4, 1, '=1/0'), num('a5', 5, 1, 5),
      formula('tbl', 4, 2, '=TABLE(,A1)', { rows: 2, columns: 1 }),
    ]),
  };

  for (const tc of oracle.dataTables) {
    it(`Data Table "${tc.id}" matches Excel cached values and <f t="dataTable"> round-trips`, async () => {
      const doc = dtBuilders[tc.id]!();
      const updated = applyFormulaSpillUpdates(doc, calculateNative(doc).updates, makeIdFactory());
      for (let r = 0; r < tc.results.length; r++) {
        for (let c = 0; c < tc.results[r]!.length; c++) {
          const expected = tc.results[r]![c]!;
          const cell = updated.sheets[0]!.cells.find(item => item.row === 4 + r && item.column === 2 + c);
          const actual = cell?.cache ?? cell?.content;
          expect(actual).toEqual(expected);
        }
      }
      // Verify OOXML export emits exact Excel <f t="dataTable" .../> and re-imports cleanly
      const exported = await writeXlsx(updated);
      const xml = await readSheet1Xml(exported.blob);
      expect(xml).toContain(`t="dataTable" ref="${tc.resultRange}"`);
      const reimported = await importXlsx(exported.blob);
      expect(reimported.report.issues).toEqual([]);
    });
  }

  const gsBuilders: Record<string, () => { doc: WorkbookDocument; setCell: { sheetId: string; row: number; column: number }; changingCell: { sheetId: string; row: number; column: number } }> = {
    'linear': () => ({ doc: docOf([num('a1', 1, 1, 0), formula('b1', 1, 2, '=2*A1+3')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'quadratic': () => ({ doc: docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=A1^2')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'cubic': () => ({ doc: docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=A1^3-2*A1-5')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'pmt': () => ({ doc: docOf([num('a1', 1, 1, 10000), formula('b1', 1, 2, '=PMT(0.05/12,60,-A1)')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'no-solution': () => ({ doc: docOf([num('a1', 1, 1, 2), formula('b1', 1, 2, '=A1^2+10')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'independent': () => ({ doc: docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=5+5')]), setCell: { sheetId: 's1', row: 1, column: 2 }, changingCell: { sheetId: 's1', row: 1, column: 1 } }),
    'data-table-dependent': () => ({
      doc: docOf([
        num('d1', 1, 4, 1), num('e1', 1, 5, 1), num('a2', 2, 1, 1),
        formula('a3', 3, 1, '=D1*E1*A2'), num('b3', 3, 2, 3), num('a4', 4, 1, 4),
        formula('tbl', 4, 2, '=TABLE(D1,E1)', { rows: 1, columns: 1 }),
        formula('b5', 5, 2, '=B4+1'),
      ]),
      setCell: { sheetId: 's1', row: 5, column: 2 },
      changingCell: { sheetId: 's1', row: 2, column: 1 },
    }),
  };

  for (const tc of oracle.goalSeek) {
    it(`Goal Seek "${tc.id}" matches Excel outcome`, () => {
      const { doc, setCell, changingCell } = gsBuilders[tc.id]!();
      const res = runGoalSeek(createGoalSeekSession(doc, {
        setCell,
        targetValue: tc.goal,
        changingCell,
      }));
      expect(res.state.status === 'found').toBe(tc.found);
      if (tc.found) {
        expect(Math.abs(res.state.currentX - tc.solvedX.value)).toBeLessThanOrEqual(0.01 * (1 + Math.abs(tc.solvedX.value)));
        expect(Math.abs(res.state.currentValue! - tc.resultValue.value)).toBeLessThanOrEqual(0.002);
      }
    });
  }
});
