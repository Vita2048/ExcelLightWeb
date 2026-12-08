import { BlobWriter, TextReader, ZipWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import { setCellComment } from '../../src/application/comment-commands';
import { setHyperlink } from '../../src/application/hyperlink-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { findHyperlinkAt } from '../../src/core/hyperlink';
import { newWorkbook } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function zipOf(entries: Record<string, string>): Promise<Blob> {
  const writer = new ZipWriter(new BlobWriter('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'), {
    useWebWorkers: false,
  });
  for (const [name, content] of Object.entries(entries)) {
    await writer.add(name, new TextReader(content));
  }
  return writer.close();
}

describe('XLSX hyperlinks OOXML import and export', () => {
  it('round-trips external https, mailto, internal location, tooltip, and coexisting comment relationships without warnings', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const session = new WorkbookSession(doc, { makeId });
    const sheetId = doc.sheets[0]!.id;

    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 1 }, {
      target: 'https://example.com/docs?q=1&b=2',
      tooltip: 'Read Docs',
      displayText: 'Docs',
    }));
    session.execute(setHyperlink(session.capture(), sheetId, { row: 2, column: 1 }, {
      target: 'mailto:support@example.com?subject=Help',
      tooltip: 'Email Support',
      displayText: 'Support',
    }));
    session.execute(setHyperlink(session.capture(), sheetId, { row: 3, column: 1 }, {
      location: 'Sheet1!D12',
      tooltip: 'Jump to D12',
      displayText: 'Section D',
    }));
    session.execute(setCellComment(session.capture(), sheetId, { row: 1, column: 2 }, {
      author: 'Tester',
      text: 'Coexisting comment',
    }));

    const exported = await writeXlsx(session.active);
    const parts = await readProbeParts(exported.blob);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
    const relsXml = new TextDecoder().decode(parts.get('xl/worksheets/_rels/sheet1.xml.rels')!);

    expect(sheetXml).toContain('<hyperlinks>');
    expect(sheetXml).toContain('r:id="rId3"');
    expect(sheetXml).toContain('r:id="rId4"');
    expect(sheetXml).toContain('location="Sheet1!D12"');
    expect(relsXml).toContain('vmlDrawing1.vml');
    expect(relsXml).toContain('comments1.xml');
    expect(relsXml).toContain('Target="https://example.com/docs?q=1&amp;b=2" TargetMode="External"');
    expect(relsXml).toContain('Target="mailto:support@example.com?subject=Help" TargetMode="External"');

    const imported = await importXlsx(exported.blob);
    expect(imported.report.has(exchangeCodes.hyperlinks)).toBe(false);

    const sheet = imported.document.sheets[0]!;
    expect(findHyperlinkAt(sheet, { row: 1, column: 1 })).toEqual({
      row: 1,
      column: 1,
      target: 'https://example.com/docs?q=1&b=2',
      tooltip: 'Read Docs',
    });
    expect(findHyperlinkAt(sheet, { row: 2, column: 1 })).toEqual({
      row: 2,
      column: 1,
      target: 'mailto:support@example.com?subject=Help',
      tooltip: 'Email Support',
    });
    expect(findHyperlinkAt(sheet, { row: 3, column: 1 })).toEqual({
      row: 3,
      column: 1,
      location: 'Sheet1!D12',
      tooltip: 'Jump to D12',
    });
    expect(sheet.comments).toHaveLength(1);
  });

  it('skips unsafe or unresolved hyperlinks and reports an explicit hyperlinks loss warning', async () => {
    const blob = await zipOf({
      '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/></Types>',
      '_rels/.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
      'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
      'xl/worksheets/sheet1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Good</t></is></c></row>' +
        '<row r="2"><c r="A2" t="inlineStr"><is><t>BadJS</t></is></c></row>' +
        '<row r="3"><c r="A3" t="inlineStr"><is><t>BadFile</t></is></c></row></sheetData>' +
        '<hyperlinks>' +
        '<hyperlink ref="A1" r:id="rId1"/>' +
        '<hyperlink ref="A2" r:id="rId2"/>' +
        '<hyperlink ref="A3" r:id="rId3"/>' +
        '</hyperlinks></worksheet>',
      'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://safe.example.com" TargetMode="External"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="javascript:alert(1)" TargetMode="External"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/secret.txt" TargetMode="External"/>' +
        '</Relationships>',
    });

    const imported = await importXlsx(blob);
    expect(imported.report.has(exchangeCodes.hyperlinks)).toBe(true);
    expect(findHyperlinkAt(imported.document.sheets[0]!, { row: 1, column: 1 })?.target).toBe('https://safe.example.com');
    expect(findHyperlinkAt(imported.document.sheets[0]!, { row: 2, column: 1 })).toBeUndefined();
    expect(findHyperlinkAt(imported.document.sheets[0]!, { row: 3, column: 1 })).toBeUndefined();
  });
});
