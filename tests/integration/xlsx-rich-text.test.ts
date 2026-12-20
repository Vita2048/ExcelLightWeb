import { describe, expect, it } from 'vitest';
import { applyOoxmlTint } from '../../src/persistence/xlsx/xlsx-colors';
import { findCell, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';

const contentTypes = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '</Types>';

const relationships = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
  '</Relationships>';

const styles = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
  '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs>' +
  '</styleSheet>';

function workbookXml(): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';
}

function worksheet(body: string): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<sheetData>${body}</sheetData></worksheet>`;
}

async function packageOf(shared: string, sheetBody: string): Promise<Blob> {
  return writeProbeParts(new Map(Object.entries({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml(),
    'xl/_rels/workbook.xml.rels': relationships,
    'xl/styles.xml': styles,
    'xl/sharedStrings.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${shared}</sst>`,
    'xl/worksheets/sheet1.xml': worksheet(sheetBody),
  }).map(([name, text]) => [name, new TextEncoder().encode(text)])));
}

describe('OOXML cell rich text', () => {
  it('imports shared-string and inline runs and reports loss only for phonetic text', async () => {
    const tinted = applyOoxmlTint('4472C4', 0.4);
    const shared =
      '<si><t>Plain</t></si>' +
      '<si><r><rPr><rFont val="Segoe UI"/><family val="2"/><scheme val="minor"/>' +
      '<sz val="20"/><b/><i/><u val="double"/><strike/><vertAlign val="superscript"/>' +
      '<color rgb="FF00B050"/></rPr><t xml:space="preserve">  Go</t></r>' +
      '<r><rPr><color theme="4" tint="0.4"/></rPr><t>od</t></r>' +
      '<r><rPr><color indexed="2"/><u/></rPr><t>!</t></r></si>' +
      '<si><r><t>  trimmed</t></r><r><rPr><b/></rPr><t xml:space="preserve"> tail</t></r></si>' +
      '<si><r><t>東京</t></r><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si>' +
      '<si><r><rPr><b val="0"/></rPr><t>off</t></r><r><t xml:space="preserve"> on</t></r></si>';
    const sheet =
      '<row r="1">' +
      '<c r="A1" t="s"><v>0</v></c>' +
      '<c r="B1" t="s"><v>1</v></c>' +
      '<c r="C1" t="s"><v>2</v></c>' +
      '<c r="D1" t="s"><v>3</v></c>' +
      '<c r="E1" t="inlineStr"><is><r><rPr><i/><color auto="1"/></rPr><t>in</t></r><r><t>line</t></r></is></c>' +
      '<c r="F1" s="1" t="s"><v>4</v></c>' +
      '</row>';
    const { document, report } = await importXlsx(await packageOf(shared, sheet));
    const cells = document.sheets[0]!;
    expect(findCell(cells, { row: 1, column: 1 })?.content).toEqual({ kind: 'text', value: 'Plain' });
    expect(findCell(cells, { row: 1, column: 1 })?.richText).toBeUndefined();
    expect(findCell(cells, { row: 1, column: 2 })).toMatchObject({
      content: { kind: 'text', value: '  Good!' },
      richText: [
        {
          text: '  Go',
          style: {
            fontFamily: 'Segoe UI', fontSize: 20, bold: true, italic: true,
            underline: true, doubleUnderline: true, strikethrough: true,
            script: 'superscript', textRgb: '00B050',
          },
        },
        { text: 'od', style: { textRgb: tinted } },
        { text: '!', style: { textRgb: 'FF0000', underline: true } },
      ],
    });
    expect(findCell(cells, { row: 1, column: 3 })).toMatchObject({
      content: { kind: 'text', value: 'trimmed tail' },
      richText: [{ text: 'trimmed' }, { text: ' tail', style: { bold: true } }],
    });
    expect(findCell(cells, { row: 1, column: 4 })).toMatchObject({
      content: { kind: 'text', value: '東京' },
    });
    expect(findCell(cells, { row: 1, column: 4 })?.richText).toBeUndefined();
    expect(findCell(cells, { row: 1, column: 5 })).toMatchObject({
      content: { kind: 'text', value: 'inline' },
      richText: [{ text: 'in', style: { italic: true } }, { text: 'line' }],
    });
    expect(findCell(cells, { row: 1, column: 6 })).toMatchObject({
      content: { kind: 'text', value: 'off on' },
      style: { bold: true },
      richText: [{ text: 'off', style: { bold: false } }, { text: ' on' }],
    });
    expect(report.has(exchangeCodes.richText)).toBe(true);
    expect(report.issues.find(issue => issue.code === exchangeCodes.richText)?.detail).toContain('Phonetic');
    expect(report.has(exchangeCodes.themeFont)).toBe(false);
  });

  it('merges runs past the 256 limit and keeps the concatenated text', async () => {
    const runs = Array.from({ length: 257 }, (_, index) =>
      `<r><rPr>${index % 2 === 0 ? '<b/>' : '<i/>'}</rPr><t>${index}</t></r>`).join('');
    const { document, report } = await importXlsx(await packageOf(
      `<si>${runs}</si>`,
      '<row r="1"><c r="A1" t="s"><v>0</v></c></row>',
    ));
    const cell = findCell(document.sheets[0]!, { row: 1, column: 1 })!;
    expect(cell.content).toEqual({
      kind: 'text',
      value: Array.from({ length: 257 }, (_, index) => String(index)).join(''),
    });
    expect(cell.richText).toHaveLength(256);
    expect(cell.richText![255]!.text.endsWith('256')).toBe(true);
    expect(report.has(exchangeCodes.richText)).toBe(true);
  });

  it('exports rich text as distinct shared strings and round-trips run styles', async () => {
    let n = 0;
    const makeId = () => 'rich-xlsx-' + (++n);
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const helloRuns = [
      { text: 'Hel', style: { bold: true } },
      { text: 'lo' },
    ];
    const document: WorkbookDocument = {
      ...base,
      sheets: [{
        ...sheet,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Hello' }, richText: helloRuns },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Hello' } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Hello' }, richText: helloRuns },
          {
            id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'Hello' },
            richText: [{ text: 'Hello', style: { italic: true, script: 'subscript', underlineKind: 'singleAccounting', underline: true } }],
          },
        ],
      }],
    };
    const written = await writeXlsx(document);
    const parts = await readProbeParts(written.blob);
    const sst = new TextDecoder().decode(parts.get('xl/sharedStrings.xml')!);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
    expect(sst.match(/<si>/g)).toHaveLength(3);
    expect(sst).toContain('<r><rPr><b/></rPr><t>Hel</t></r><r><t>lo</t></r>');
    expect(sst).toContain('<si><t>Hello</t></si>');
    expect(sst).toContain('<u val="singleAccounting"/>');
    expect(sst).toContain('<vertAlign val="subscript"/>');
    expect(sheetXml).toContain('<c r="A1" t="s"><v>0</v></c>');
    expect(sheetXml).toContain('<c r="A3" t="s"><v>0</v></c>');
    expect(sheetXml).not.toContain('<c r="A2" t="s"><v>0</v></c>');
    expect(written.report.has(exchangeCodes.richText)).toBe(false);

    const imported = await importXlsx(written.blob);
    const cells = imported.document.sheets[0]!;
    expect(findCell(cells, { row: 1, column: 1 })?.richText).toEqual(helloRuns);
    expect(findCell(cells, { row: 2, column: 1 })?.richText).toBeUndefined();
    expect(findCell(cells, { row: 3, column: 1 })?.richText).toEqual(helloRuns);
    expect(findCell(cells, { row: 4, column: 1 })?.richText).toEqual([
      { text: 'Hello', style: { italic: true, underline: true, underlineKind: 'singleAccounting', script: 'subscript' } },
    ]);
    expect(imported.report.has(exchangeCodes.richText)).toBe(false);
  });

  it('emits <rPr> child elements in ECMA-376 CT_RPrElt sequence order', async () => {
    let n = 0;
    const makeId = () => 'rpr-order-' + (++n);
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const document: WorkbookDocument = {
      ...base,
      sheets: [{
        ...sheet,
        cells: [{
          id: makeId(),
          row: 1,
          column: 1,
          content: { kind: 'text', value: 'Styled' },
          richText: [{
            text: 'Styled',
            style: {
              fontFamily: 'Segoe UI',
              bold: true,
              italic: true,
              strikethrough: true,
              textRgb: 'FF0000',
              fontSize: 16,
              underline: true,
              script: 'superscript',
            },
          }],
        }],
      }],
    };
    const written = await writeXlsx(document);
    const parts = await readProbeParts(written.blob);
    const sst = new TextDecoder().decode(parts.get('xl/sharedStrings.xml')!);
    expect(sst).toContain(
      '<rPr><rFont val="Segoe UI"/><b/><i/><strike/><color rgb="FFFF0000"/><sz val="16"/><u/><vertAlign val="superscript"/></rPr>',
    );
  });
});
