import { describe, expect, it } from 'vitest';
import {
  canStepIn,
  canStepOut,
  createEvaluationSession,
  directDependents,
  directPrecedents,
  evaluateNextStep,
  findCircularReferences,
  findFormulaErrors,
  parseNumberStoredAsText,
  removeArrows,
  renderEvaluationSegments,
  restartEvaluation,
  stepInEvaluation,
  stepOutEvaluation,
  traceCircularReferenceArrows,
  traceDependentsStep,
  traceErrorArrows,
  tracePrecedentsStep,
} from '../../src/calculation/formula-auditing';
import { calculateNative } from '../../src/calculation/native-calculator';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function applyCalculation(doc: WorkbookDocument): WorkbookDocument {
  const result = calculateNative(doc);
  const bySheet = new Map<string, Map<string, CellDocument>>();
  for (const sheet of doc.sheets) {
    bySheet.set(sheet.id, new Map(sheet.cells.map(c => [c.id, c])));
  }
  for (const update of result.updates) {
    const map = bySheet.get(update.target.sheetId);
    if (!map) continue;
    const sheet = doc.sheets.find(s => s.id === update.target.sheetId)!;
    const existing = sheet.cells.find(c => c.row === update.target.row && c.column === update.target.column);
    if (!existing) continue;
    map.set(existing.id, {
      ...existing,
      ...(update.cache ? { cache: update.cache } : {}),
      ...(update.spill ? { spillExtent: { rows: update.spill.rows, columns: update.spill.columns } } : {}),
    });
  }
  return {
    ...doc,
    sheets: doc.sheets.map(s => ({
      ...s,
      cells: [...(bySheet.get(s.id)?.values() ?? s.cells)],
    })),
  };
}

function buildSampleWorkbook(): WorkbookDocument {
  let seq = 0;
  const base = newWorkbook(() => `id-${++seq}`);
  const sheet1 = base.sheets[0]!;
  const sheet2 = { ...sheet1, id: 'sheet-2', name: 'Rates', cells: [] as CellDocument[] };

  const s1Cells: CellDocument[] = [
    { id: 'c-a1', row: 1, column: 1, content: { kind: 'number', value: 10 } },
    { id: 'c-a2', row: 2, column: 1, content: { kind: 'number', value: 20 } },
    { id: 'c-a3', row: 3, column: 1, content: { kind: 'number', value: 30 } },
    { id: 'c-b1', row: 1, column: 2, content: { kind: 'formula', source: '=SUM(A1:A3)' } },
    { id: 'c-b2', row: 2, column: 2, content: { kind: 'formula', source: '=B1*Rates!A1' } },
    { id: 'c-c1', row: 1, column: 3, content: { kind: 'formula', source: '=B2+TaxRate' } },
    { id: 'c-d1', row: 1, column: 4, content: { kind: 'formula', source: '=1/0' } },
    { id: 'c-d2', row: 2, column: 4, content: { kind: 'formula', source: '=D1+5' } },
    // Table cells: E1:F3
    { id: 'c-e1', row: 1, column: 5, content: { kind: 'text', value: 'Units' } },
    { id: 'c-f1', row: 1, column: 6, content: { kind: 'text', value: 'Price' } },
    { id: 'c-e2', row: 2, column: 5, content: { kind: 'number', value: 4 } },
    { id: 'c-f2', row: 2, column: 6, content: { kind: 'number', value: 25 } },
    { id: 'c-g2', row: 2, column: 7, content: { kind: 'formula', source: '=Orders[@Units]*Orders[@Price]' } },
    // Spill anchor at A5 and dependent A6 formula
    { id: 'c-a5', row: 5, column: 1, content: { kind: 'formula', source: '=SEQUENCE(3)' } },
    { id: 'c-b5', row: 5, column: 2, content: { kind: 'formula', source: '=SUM(A5#)' } },
  ];
  const s2Cells: CellDocument[] = [
    { id: 'c-r-a1', row: 1, column: 1, content: { kind: 'number', value: 2 } },
    { id: 'c-r-b1', row: 1, column: 2, content: { kind: 'number', value: 5 } },
  ];

  const raw: WorkbookDocument = {
    ...base,
    sheets: [
      { ...sheet1, cells: s1Cells },
      { ...sheet2, cells: s2Cells },
    ],
    names: [
      { id: 'nm-tax', name: 'TaxRate', area: { sheetId: 'sheet-2', row: 1, column: 2, rows: 1, columns: 1 } },
      {
        id: 'tb-orders',
        name: 'Orders',
        isTable: true,
        area: { sheetId: sheet1.id, row: 1, column: 5, rows: 2, columns: 2 },
        design: { headerRow: true, totalRow: false, style: 'TableStyleMedium2' },
      },
    ],
  };
  return applyCalculation(raw);
}

describe('Formula Auditing engine', () => {
  it('resolves direct precedents across ranges, cross-sheet, names, structured refs, and spill refs', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;

    expect(directPrecedents(doc, { sheetId: s1, row: 1, column: 2 })).toEqual([
      { sheetId: s1, top: 1, left: 1, bottom: 3, right: 1 },
    ]);
    expect(directPrecedents(doc, { sheetId: s1, row: 2, column: 2 })).toEqual([
      { sheetId: s1, top: 1, left: 2, bottom: 1, right: 2 },
      { sheetId: 'sheet-2', top: 1, left: 1, bottom: 1, right: 1 },
    ]);
    expect(directPrecedents(doc, { sheetId: s1, row: 1, column: 3 })).toEqual([
      { sheetId: s1, top: 2, left: 2, bottom: 2, right: 2 },
      { sheetId: 'sheet-2', top: 1, left: 2, bottom: 1, right: 2 },
    ]);
    expect(directPrecedents(doc, { sheetId: s1, row: 2, column: 7 })).toEqual([
      { sheetId: s1, top: 2, left: 5, bottom: 2, right: 5 },
      { sheetId: s1, top: 2, left: 6, bottom: 2, right: 6 },
    ]);
    expect(directPrecedents(doc, { sheetId: s1, row: 5, column: 2 })).toEqual([
      { sheetId: s1, top: 5, left: 1, bottom: 7, right: 1 },
    ]);
  });

  it('resolves direct dependents across sheets and ranges', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;

    expect(directDependents(doc, { sheetId: s1, row: 2, column: 1 })).toEqual([
      { sheetId: s1, row: 1, column: 2 },
    ]);
    expect(directDependents(doc, { sheetId: 'sheet-2', row: 1, column: 1 })).toEqual([
      { sheetId: s1, row: 2, column: 2 },
    ]);
  });

  it('traces multi-step precedents and dependents and peels back levels with removeArrows', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;

    // Step 1 on C1 (=B2+TaxRate)
    let arrows = tracePrecedentsStep(doc, { sheetId: s1, row: 1, column: 3 }, []);
    expect(arrows.filter(a => a.level === 1)).toHaveLength(2);
    expect(arrows.some(a => a.crossSheet && a.from.sheetId === 'sheet-2')).toBe(true);

    // Step 2 expands B2 (=B1*Rates!A1)
    arrows = tracePrecedentsStep(doc, { sheetId: s1, row: 1, column: 3 }, arrows);
    expect(arrows.filter(a => a.level === 2)).toHaveLength(2);

    // Step 3 expands B1 (=SUM(A1:A3))
    arrows = tracePrecedentsStep(doc, { sheetId: s1, row: 1, column: 3 }, arrows);
    expect(arrows.filter(a => a.level === 3)).toHaveLength(1);

    // Dependent trace on A1 -> B1 (level 1) -> B2 (level 2)
    arrows = traceDependentsStep(doc, { sheetId: s1, row: 1, column: 1 }, arrows);
    expect(arrows.filter(a => a.kind === 'dependent' && a.level === 1)).toHaveLength(1);
    arrows = traceDependentsStep(doc, { sheetId: s1, row: 1, column: 1 }, arrows);
    expect(arrows.filter(a => a.kind === 'dependent' && a.level === 2)).toHaveLength(1);

    // Peel highest precedent level (level 3)
    arrows = removeArrows(arrows, 'precedents');
    expect(arrows.some(a => a.kind === 'precedent' && a.level === 3)).toBe(false);
    expect(arrows.some(a => a.kind === 'precedent' && a.level === 2)).toBe(true);
    expect(arrows.some(a => a.kind === 'dependent' && a.level === 2)).toBe(true);

    // Peel highest dependent level (level 2)
    arrows = removeArrows(arrows, 'dependents');
    expect(arrows.some(a => a.kind === 'dependent' && a.level === 2)).toBe(false);
    expect(arrows.some(a => a.kind === 'dependent' && a.level === 1)).toBe(true);

    // Remove all
    expect(removeArrows(arrows, 'all')).toEqual([]);
  });

  it('finds formula errors, traces upstream error arrows, and detects circular references safely', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;

    const errors = findFormulaErrors(doc, s1);
    expect(errors.map(e => `${e.address}:${e.errorCode}`)).toEqual(['$D$1:#DIV/0!', '$D$2:#DIV/0!']);

    const errorArrows = traceErrorArrows(doc, { sheetId: s1, row: 2, column: 4 });
    expect(errorArrows).toHaveLength(1);
    expect(errorArrows[0]).toMatchObject({
      kind: 'error',
      isError: true,
      from: { sheetId: s1, top: 1, left: 4, bottom: 1, right: 4 },
      to: { sheetId: s1, row: 2, column: 4 },
    });

    // Circular reference workbook
    const circDoc: WorkbookDocument = {
      ...doc,
      sheets: [
        {
          ...doc.sheets[0]!,
          cells: [
            { id: 'x1', row: 1, column: 1, content: { kind: 'formula', source: '=B1+1' } },
            { id: 'x2', row: 1, column: 2, content: { kind: 'formula', source: '=A1+1' } },
          ],
        },
      ],
    };
    const circ = findCircularReferences(circDoc);
    expect(circ.map(c => c.address)).toEqual(['Sheet1!A1', 'Sheet1!B1']);

    // Multi-step trace must terminate cleanly on cycles
    let stepArrows = tracePrecedentsStep(circDoc, { sheetId: s1, row: 1, column: 1 }, []);
    stepArrows = tracePrecedentsStep(circDoc, { sheetId: s1, row: 1, column: 1 }, stepArrows);
    stepArrows = tracePrecedentsStep(circDoc, { sheetId: s1, row: 1, column: 1 }, stepArrows);
    expect(stepArrows).toHaveLength(2);
  });

  it('steps through Evaluate Formula expressions with Step In, Step Out, IF short-circuiting, and Restart', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;

    // C1 is =B2+TaxRate, B2 is =B1*Rates!A1, B1 is =SUM(A1:A3)
    let session = createEvaluationSession(doc, { sheetId: s1, row: 1, column: 3 }, ',');
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: 'B2', underline: true },
      { text: '+TaxRate' },
    ]);
    expect(canStepIn(doc, session)).toBe(true);
    expect(canStepOut(session)).toBe(false);

    // Step Into B2
    session = stepInEvaluation(doc, session);
    expect(session.frames).toHaveLength(2);
    expect(session.frames.at(-1)?.referenceLabel).toBe('Sheet1!$B$2');
    expect(canStepOut(session)).toBe(true);
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: 'B1', underline: true },
      { text: '*Rates!A1' },
    ]);

    // Step Out of B2 -> substitutes 120 into B2 in parent frame
    session = stepOutEvaluation(doc, session);
    expect(session.frames).toHaveLength(1);
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: '120', italic: true },
      { text: '+' },
      { text: 'TaxRate', underline: true },
    ]);

    // Evaluate TaxRate -> 5
    session = evaluateNextStep(doc, session);
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: '120+' },
      { text: '5', italic: true },
    ].flatMap(x => x).length ? [
      { text: '120+', underline: true },
      { text: '5', underline: true, italic: true },
    ] : []);

    // Final evaluate -> 125, done = true
    session = evaluateNextStep(doc, session);
    expect(session.frames.at(-1)?.done).toBe(true);
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: '125', italic: true },
    ]);

    // Restart resets back to root
    session = restartEvaluation(doc, session);
    expect(session.frames.at(-1)?.done).toBe(false);
    expect(renderEvaluationSegments(doc, session)).toEqual([
      { text: 'B2', underline: true },
      { text: '+TaxRate' },
    ]);
  });

  it('short-circuits IF branches and preserves multi-cell ranges inside SUM during Evaluate Formula', () => {
    let seq = 0;
    const base = newWorkbook(() => `if-${++seq}`);
    const s1 = base.sheets[0]!;
    const doc = applyCalculation({
      ...base,
      sheets: [
        {
          ...s1,
          cells: [
            { id: 'a1', row: 1, column: 1, content: { kind: 'number', value: 5 } },
            { id: 'a2', row: 2, column: 1, content: { kind: 'number', value: 15 } },
            { id: 'b1', row: 1, column: 2, content: { kind: 'formula', source: '=IF(A1>10, A1+1, SUM(A1:A2))' } },
          ],
        },
      ],
    });

    const underlinedText = () =>
      renderEvaluationSegments(doc, session)
        .filter(seg => seg.underline)
        .map(seg => seg.text)
        .join('');

    let session = createEvaluationSession(doc, { sheetId: s1.id, row: 1, column: 2 }, ',');
    // Step 1: A1 underlined
    expect(underlinedText()).toBe('A1');
    session = evaluateNextStep(doc, session); // 5>10 underlined
    expect(underlinedText()).toBe('5>10');
    session = evaluateNextStep(doc, session); // FALSE -> skips A1+1 and underlines SUM(A1:A2)
    expect(underlinedText()).toBe('SUM(A1:A2)');
    session = evaluateNextStep(doc, session); // SUM(A1:A2) -> 20, underlines whole IF(...)
    expect(underlinedText()).toBe('IF(FALSE,A1+1,20)');
    session = evaluateNextStep(doc, session); // 20
    expect(session.frames.at(-1)?.done).toBe(true);
    expect(renderEvaluationSegments(doc, session)).toEqual([{ text: '20', italic: true }]);
  });

  it('detects numbers stored as text according to active separators', () => {
    expect(parseNumberStoredAsText('007')).toBe(7);
    expect(parseNumberStoredAsText('1,234')).toBe(1234);
    expect(parseNumberStoredAsText('-42.5')).toBe(-42.5);
    expect(parseNumberStoredAsText('1e3')).toBe(1000);
    expect(parseNumberStoredAsText('')).toBeUndefined();
    expect(parseNumberStoredAsText('   ')).toBeUndefined();
    expect(parseNumberStoredAsText('abc')).toBeUndefined();
    expect(parseNumberStoredAsText("'x")).toBeUndefined();
    expect(parseNumberStoredAsText('1,5', { decimal: '.', group: ',' })).toBeUndefined();
    expect(parseNumberStoredAsText('1,5', { decimal: ',', group: ' ' })).toBe(1.5);
  });

  it('builds blue tracer arrows for circular reference cycles and self-references', () => {
    const doc = buildSampleWorkbook();
    const s1 = doc.sheets[0]!.id;
    expect(traceCircularReferenceArrows(doc)).toEqual([]);

    const pairDoc: WorkbookDocument = {
      ...doc,
      sheets: [{
        ...doc.sheets[0]!,
        cells: [
          { id: 'c1', row: 1, column: 7, content: { kind: 'formula', source: '=G2+1' } },
          { id: 'c2', row: 2, column: 7, content: { kind: 'formula', source: '=G1+1' } },
        ],
      }],
    };
    const pairArrows = traceCircularReferenceArrows(pairDoc);
    expect(pairArrows).toHaveLength(2);
    expect(pairArrows.every(a => a.kind === 'precedent' && !a.isError && !a.crossSheet)).toBe(true);
    expect(pairArrows.map(a => `${a.from.top}->${a.to.row}`).sort()).toEqual(['1->2', '2->1']);

    const selfDoc: WorkbookDocument = {
      ...doc,
      sheets: [{
        ...doc.sheets[0]!,
        cells: [
          { id: 's1', row: 3, column: 7, content: { kind: 'formula', source: '=G3+1' } },
        ],
      }],
    };
    const selfArrows = traceCircularReferenceArrows(selfDoc);
    expect(selfArrows).toHaveLength(1);
    expect(selfArrows[0]).toMatchObject({
      kind: 'precedent',
      isError: false,
      crossSheet: false,
      from: { sheetId: s1, top: 3, left: 7, bottom: 3, right: 7 },
      to: { sheetId: s1, row: 3, column: 7 },
    });
  });
});
