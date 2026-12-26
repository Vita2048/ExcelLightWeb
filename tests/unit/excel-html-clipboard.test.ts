import { describe, expect, it } from 'vitest';
import { pasteBlock } from '../../src/application/editing-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { emptySheet, findCell, type WorkbookDocument } from '../../src/core/workbook';
import { isExcelHtmlTable, parseExcelHtmlClipboard } from '../../src/persistence/clipboard';

const sampleExcelHtml = `
<html>
<head>
<style>
td {
  color: black;
  font-size: 11pt;
  font-family: Calibri, sans-serif;
  text-align: general;
  vertical-align: bottom;
  border: none;
  white-space: nowrap;
}
.xl65 {
  font-weight: 700;
  font-style: italic;
  text-decoration: underline line-through;
  color: #FFFFFF;
  background: #1F4E79;
  border: 0.5pt solid #000000;
  text-align: center;
  vertical-align: middle;
  white-space: normal;
}
.xl66 {
  mso-number-format: "#,##0.00";
  border-top: 1.5pt solid #FF0000;
  border-bottom: 1pt double #00FF00;
  text-align: right;
}
.xl67 {
  mso-number-format: "\\@";
  background-color: rgb(255, 235, 156);
  color: rgb(156, 87, 0);
}
</style>
</head>
<body>
<!--StartFragment-->
<table border="0" cellpadding="0" cellspacing="0">
  <col width="120" span="2">
  <col style="width: 150pt">
  <tr height="20">
    <td class="xl65" colspan="2">Header<br>Row</td>
    <td class="xl66" x:num="1234.5">1,234.50</td>
  </tr>
  <tr height="20">
    <td x:num="10">10</td>
    <td x:num="20">20</td>
    <td class="xl66" x:fmla="=SUM(A2:B2)" x:num="30">30.00</td>
  </tr>
  <tr height="20">
    <td class="xl67" x:str="007">007</td>
    <td x:bool="TRUE">TRUE</td>
    <td><a href="https://example.com" title="Example">Link</a></td>
  </tr>
  <tr height="20">
    <td><a href="javascript:alert(1)">Unsafe</a></td>
    <td>Plain &amp; &lt;text&gt;</td>
    <td></td>
  </tr>
</table>
<!--EndFragment-->
</body>
</html>
`;

function createSession() {
  let n = 0;
  const makeId = () => 'id-' + ++n;
  const sheet = emptySheet('sheet-1', 'Sheet1');
  const doc: WorkbookDocument = {
    id: 'book-1',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [sheet],
    names: [],
  };
  return { session: new WorkbookSession(doc, { makeId }), makeId, sheetId: sheet.id };
}

describe('Excel HTML clipboard parser', () => {
  it('detects HTML table payloads safely and ignores plain strings', () => {
    expect(isExcelHtmlTable('<table><tr><td>1</td></tr></table>')).toBe(true);
    expect(isExcelHtmlTable(sampleExcelHtml)).toBe(true);
    expect(isExcelHtmlTable('1\t2\t3')).toBe(false);
    expect(isExcelHtmlTable('')).toBe(false);
  });

  it('parses Excel formulas, values, styles, borders, merges, column widths, entities, and safe hyperlinks', () => {
    const { session, makeId } = createSession();
    const block = parseExcelHtmlClipboard(sampleExcelHtml, {
      sessionId: session.sessionId,
      authoredRevision: session.capture().authoredRevision,
      sheetId: 'sheet-1',
      locale: 'en-US',
      makeId,
    });
    expect(block).not.toBeNull();
    expect(block!.external).toBe(true);
    expect(block!.cut).toBe(false);
    expect(block!.range.rows).toBe(4);
    expect(block!.range.columns).toBe(3);
    expect(block!.columnWidths).toEqual([120, 120, 200]);
    expect(block!.merges).toEqual([{ row: 1, column: 1, rows: 1, columns: 2 }]);
    expect(block!.hyperlinks).toEqual([
      { row: 3, column: 3, target: 'https://example.com', tooltip: 'Example' },
    ]);

    const r1c1 = block!.cells[0]!;
    expect(r1c1.content).toEqual({ kind: 'text', value: 'Header\nRow' });
    expect(r1c1.style).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      textRgb: 'FFFFFF',
      fillRgb: '1F4E79',
      alignment: 'center',
      verticalAlignment: 'center',
      wrap: true,
      borderDetails: {
        top: { style: 'thin' },
        right: { style: 'thin' },
        bottom: { style: 'thin' },
        left: { style: 'thin' },
      },
    });

    const r1c3 = block!.cells[2]!;
    expect(r1c3.content).toEqual({ kind: 'number', value: 1234.5 });
    expect(r1c3.style?.numberFormat).toBe('#,##0.00');
    expect(r1c3.style?.alignment).toBe('right');
    expect(r1c3.style?.borderDetails?.top).toEqual({ style: 'medium', rgb: 'FF0000' });
    expect(r1c3.style?.borderDetails?.bottom).toEqual({ style: 'double', rgb: '00FF00' });

    const r2c3 = block!.cells[5]!;
    expect(r2c3.content).toEqual({ kind: 'formula', source: '=SUM(A2:B2)' });
    expect(r2c3.cache).toEqual({ kind: 'number', value: 30 });

    const r3c1 = block!.cells[6]!;
    expect(r3c1.content).toEqual({ kind: 'text', value: '007' });
    expect(r3c1.style?.fillRgb).toBe('FFEB9C');
    expect(r3c1.style?.textRgb).toBe('9C5700');

    const r3c2 = block!.cells[7]!;
    expect(r3c2.content).toEqual({ kind: 'boolean', value: true });
    // Default black text from base `td` rule must be omitted so cells remain readable in dark mode.
    expect(r3c2.style?.textRgb).toBeUndefined();

    const r4c2 = block!.cells[10]!;
    expect(r4c2.content).toEqual({ kind: 'text', value: 'Plain & <text>' });
  });

  it('supports pasteBlock across Paste Special modes and guards internal-only modes', () => {
    const { session, makeId, sheetId } = createSession();
    const basis = session.capture();
    const block = parseExcelHtmlClipboard(sampleExcelHtml, {
      sessionId: session.sessionId,
      authoredRevision: basis.authoredRevision,
      sheetId,
      locale: 'en-US',
      makeId,
    })!;

    // Internal-only modes reject cleanly
    expect(() => pasteBlock(basis, { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, block, 'link', makeId))
      .toThrow(/Paste Link/u);
    expect(() => pasteBlock(basis, { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, block, 'comments', makeId))
      .toThrow(/Comments/u);
    expect(() => pasteBlock(basis, { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, block, 'validation', makeId))
      .toThrow(/Data Validation/u);

    // Paste All preserves formula verbatim, styles, merges, and hyperlinks
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, block, 'all', makeId));
    expect(session.active.sheets[0]!.merges).toEqual([{ row: 1, column: 1, rows: 1, columns: 2 }]);
    expect(session.active.sheets[0]!.hyperlinks).toEqual([
      { row: 3, column: 3, target: 'https://example.com', tooltip: 'Example' },
    ]);
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 3 })?.content).toEqual({
      kind: 'formula',
      source: '=SUM(A2:B2)',
    });

    // Paste Values writes cached scalar 30
    session.execute(pasteBlock(session.capture(), { sheetId, row: 6, column: 1, rows: 1, columns: 1 }, block, 'values', makeId));
    expect(findCell(session.active.sheets[0]!, { row: 7, column: 3 })?.content).toEqual({ kind: 'number', value: 30 });

    // Paste Column Widths updates column dimensions
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 5, rows: 1, columns: 1 }, block, 'columnWidths', makeId));
    expect(session.active.sheets[0]!.columns.find(c => c.index === 7)?.size).toBe(200);

    // Paste Transpose flips rows & columns
    session.execute(pasteBlock(session.capture(), { sheetId, row: 12, column: 1, rows: 1, columns: 1 }, block, { mode: 'values', transpose: true }, makeId));
    expect(findCell(session.active.sheets[0]!, { row: 14, column: 2 })?.content).toEqual({ kind: 'number', value: 30 });
  });

  it('parses currency and percent values when desktop Excel omits x:num or uses bare x:num, and infers number formats', () => {
    const { session, makeId, sheetId } = createSession();
    const html = `<html><body><!--StartFragment--><table>
      <tr><td>Order ID</td><td>Unit Price</td><td>Discount</td><td>Revenue</td></tr>
      <tr><td>SO-1001</td><td x:num>$64,00</td><td>0%</td><td>$64,00</td></tr>
      <tr><td>SO-1013</td><td>$1\u00a0036,00</td><td>15%</td><td>$1 036,00</td></tr>
      <tr><td>SO-1099</td><td>1 250,50 Kč</td><td>12,5%</td><td>$1,250.50</td></tr>
    </table><!--EndFragment--></body></html>`;

    const block = parseExcelHtmlClipboard(html, {
      sessionId: session.sessionId,
      authoredRevision: session.capture().authoredRevision,
      sheetId,
      locale: 'en-US',
      makeId,
    })!;

    expect(block.cells[5]?.content).toEqual({ kind: 'number', value: 64 });
    expect(block.cells[5]?.style?.numberFormat).toBe('$#,##0.00');
    expect(block.cells[6]?.content).toEqual({ kind: 'number', value: 0 });
    expect(block.cells[6]?.style?.numberFormat).toBe('0%');
    expect(block.cells[9]?.content).toEqual({ kind: 'number', value: 1036 });
    expect(block.cells[9]?.style?.numberFormat).toBe('$#,##0.00');
    expect(block.cells[10]?.content).toEqual({ kind: 'number', value: 0.15 });
    expect(block.cells[10]?.style?.numberFormat).toBe('0%');
    expect(block.cells[13]?.content).toEqual({ kind: 'number', value: 1250.5 });
    expect(block.cells[13]?.style?.numberFormat).toBe('#,##0.00 "Kč"');
    expect(block.cells[14]?.content).toEqual({ kind: 'number', value: 0.125 });
    expect(block.cells[14]?.style?.numberFormat).toBe('0.00%');
    expect(block.cells[15]?.content).toEqual({ kind: 'number', value: 1250.5 });
    expect(block.cells[15]?.style?.numberFormat).toBe('$#,##0.00');
  });

  it('unescapes CSS-escaped Excel mso-number-format and parses Roman-numeral dates as date serials', async () => {
    const { formatNumber } = await import('../../src/core/formats/cell-format');
    const { session, makeId, sheetId } = createSession();
    const html = `<html><head><style>
      .curr { mso-number-format: "\\$#\\,##0\\.00"; }
      .curr2 { mso-number-format: "\\0022$\\0022\\#\\,\\#\\#0\\.00"; }
      .dt { mso-number-format: "Short Date"; }
    </style></head><body><!--StartFragment--><table>
      <tr><td class="dt">08.IX.25</td><td class="curr" x:num="64">$64,00</td><td class="curr2" x:num="1036">$1 036,00</td></tr>
      <tr><td>01.V.25</td><td class="curr" x:num="489">$489,00</td><td class="curr" x:num="1631.7">$1 631,70</td></tr>
    </table><!--EndFragment--></body></html>`;

    const block = parseExcelHtmlClipboard(html, {
      sessionId: session.sessionId,
      authoredRevision: session.capture().authoredRevision,
      sheetId,
      locale: 'en-US',
      makeId,
    })!;

    // Roman-numeral dates parse to real Excel date serials and reformat cleanly
    expect(block.cells[0]?.content).toEqual({ kind: 'number', value: 45908 });
    expect(formatNumber(45908, 'yyyy-mm-dd').text).toBe('2025-09-08');
    expect(block.cells[3]?.content).toEqual({ kind: 'number', value: 45778 });
    expect(block.cells[3]?.style?.numberFormat).toBe('d-mmm-yy');
    expect(formatNumber(45778, 'yyyy-mm-dd').text).toBe('2025-05-01');

    // Escaped mso-number-format produces clean currency format codes (never literal "$#,##0.64")
    expect(block.cells[1]?.style?.numberFormat).toBe('$#,##0.00');
    expect(formatNumber(64, block.cells[1]!.style!.numberFormat).text).toBe('$64.00');
    expect(block.cells[2]?.style?.numberFormat).toBe('"$"#,##0.00');
    expect(formatNumber(1036, block.cells[2]!.style!.numberFormat).text).toBe('$1,036.00');
  });

  it('collapses pretty-printed HTML source newlines inside cells while preserving explicit <br> breaks', () => {
    const { session, makeId, sheetId } = createSession();
    const html = `<html><body><!--StartFragment--><table>
      <tr>
        <td>Morgan\r\n  D.</td>
        <td>Task\n    chair</td>
        <td>Line 1<br>Line 2</td>
      </tr>
    </table><!--EndFragment--></body></html>`;

    const block = parseExcelHtmlClipboard(html, {
      sessionId: session.sessionId,
      authoredRevision: session.capture().authoredRevision,
      sheetId,
      locale: 'en-US',
      makeId,
    })!;

    expect(block.cells[0]?.content).toEqual({ kind: 'text', value: 'Morgan D.' });
    expect(block.cells[1]?.content).toEqual({ kind: 'text', value: 'Task chair' });
    expect(block.cells[2]?.content).toEqual({ kind: 'text', value: 'Line 1\nLine 2' });
  });
});
