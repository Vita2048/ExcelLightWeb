import { expect, test, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';
import { readFile } from 'node:fs/promises';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';

const appPath = '/ExcelLightWeb/';
const xlsxFixture = fileURLToPath(new URL('../fixtures/sales/showcase_data.xlsx', import.meta.url));
const xlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

test.beforeEach(async ({ page }) => {
  page.on('dialog', dialog => { void dialog.accept(); });
});

test.afterEach(async ({ page }) => {
  if (!page.isClosed()) await page.close({ runBeforeUnload: false });
});

async function disableFileSystemPickers(page: Page) {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
}

async function chooseFile(page: Page, payload: string | { name: string; mimeType: string; buffer: Buffer }) {
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser).setFiles(payload);
}

const encodeXml = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));

async function protectedXlsxBuffer(): Promise<Buffer> {
  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Protected" sheetId="1" r:id="rId1"/></sheets></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetFormatPr defaultRowHeight="14.5"/>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Guarded</t></is></c></row></sheetData>' +
      '<protectedRanges><protectedRange name="Editable" sqref="A1" securityDescriptor="O:BAG:BAD:"/></protectedRanges>' +
      '<sheetProtection sheet="1"/></worksheet>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  return Buffer.from(await blob.arrayBuffer());
}

test('imports an XLSX workbook through File → Open cleanly and reviews loss reports when present', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await page.getByRole('tab', { name: 'File' }).click();

  const protectedPayload = { name: 'protected.xlsx', mimeType: xlsxMime, buffer: await protectedXlsxBuffer() };
  await chooseFile(page, protectedPayload);
  const importReport = page.getByRole('dialog', { name: 'XLSX import report' });
  await expect(importReport).toBeVisible();
  await expect(importReport).toContainText('protection');
  await expect(importReport).not.toContainText('default-dimensions');
  await expect(importReport).not.toContainText('theme-font');
  await importReport.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');

  await chooseFile(page, protectedPayload);
  await page.getByRole('dialog', { name: 'XLSX import report' }).getByRole('button', { name: 'Continue' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('protected');
  await expect(page.getByRole('gridcell', { name: 'A1, Guarded' })).toHaveAttribute('aria-label', 'A1, Guarded');

  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, xlsxFixture);
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data');
  await expect(page.getByRole('gridcell', { name: 'A1, Customer Data' })).toHaveAttribute('aria-label', 'A1, Customer Data');
  await expect(page.getByRole('gridcell', { name: 'B3, Customer Name' })).toHaveAttribute('aria-label', 'B3, Customer Name');
  await expect(page.getByRole('gridcell', { name: 'B4, Acme Corporation' })).toHaveAttribute('aria-label', 'B4, Acme Corporation');
  const worksheets = page.getByRole('navigation', { name: 'Worksheets' });
  await expect(worksheets.getByRole('button', { name: 'Customers' })).toBeVisible();
  await expect(worksheets.getByRole('button', { name: 'Sales' })).toBeVisible();
});

test('exports an imported XLSX with a reviewed report without clearing its unsaved edits', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, xlsxFixture);
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data');

  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('A1');
  await nameBox.press('Enter');
  await page.keyboard.type('Edited title');
  await page.keyboard.press('Enter');
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data *');

  await page.getByRole('tab', { name: 'File' }).click();
  const download = page.waitForEvent('download');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await expect(exportReport).toContainText('cache-freshness');
  await exportReport.getByRole('button', { name: 'Continue' }).click();
  expect((await download).suggestedFilename()).toMatch(/showcase_data\.xlsx$/i);
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data *');
  await expect(page.locator('.status-bar .edit-status')).toContainText('XLSX export download started');
});

test('prompts for a workbook name on the first Save after opening an XLSX file', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, xlsxFixture);
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data');

  await page.getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(saveDialog).toBeVisible();
  const nameInput = saveDialog.getByRole('textbox', { name: 'Workbook name' });
  await expect(nameInput).toHaveValue('showcase_data');
  await nameInput.fill('My Saved Sales');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(saveDialog).toBeHidden();
  await expect(page.locator('.workbook-title')).toHaveText('My Saved Sales');
});

async function pageSetupXlsxBuffer(): Promise<Buffer> {
  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Report" sheetId="1" r:id="rId1"/></sheets>' +
      '<definedNames>' +
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Report!$A$1:$D$20</definedName>' +
      '<definedName name="_xlnm.Print_Titles" localSheetId="0">Report!$1:$1</definedName>' +
      '</definedNames></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Header</t></is></c></row></sheetData>' +
      '<printOptions gridLines="1"/>' +
      '<pageMargins left="0.5" right="0.5" top="0.8" bottom="0.8" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>' +
      '<headerFooter><oddHeader>&amp;CQuarterly &amp;A</oddHeader></headerFooter>' +
      '<rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks>' +
      '</worksheet>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  return Buffer.from(await blob.arrayBuffer());
}

test('imports and exports OOXML page setup, breaks, and print titles without a loss warning', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await page.getByRole('tab', { name: 'File' }).click();

  await chooseFile(page, { name: 'print-setup.xlsx', mimeType: xlsxMime, buffer: await pageSetupXlsxBuffer() });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('print-setup');

  // Verify Page Setup dialog reflects imported settings
  await page.getByRole('tab', { name: 'Page Layout' }).click();
  await page.getByRole('button', { name: 'Page Setup' }).click();
  const dialog = page.getByRole('dialog', { name: 'Page Setup' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('radio', { name: 'Landscape' })).toBeChecked();
  await expect(dialog.getByRole('radio', { name: 'Fit to:' })).toBeChecked();
  await dialog.getByRole('tab', { name: 'Sheet' }).click();
  await expect(dialog.getByRole('checkbox', { name: 'Gridlines' })).toBeChecked();
  await dialog.getByRole('button', { name: 'Cancel' }).click();

  // Export and inspect downloaded XLSX XML for round-tripped page setup & print defined names
  await page.getByRole('tab', { name: 'File' }).click();
  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await exportReport.getByRole('button', { name: 'Continue' }).click();

  const download = await downloadPromise;
  const downloadPath = await download.path();
  expect(downloadPath).toBeTruthy();
  const bytes = await readFile(downloadPath!);
  const parts = await readProbeParts(new Blob([bytes]));
  const wbXml = new TextDecoder().decode(parts.get('xl/workbook.xml')!);
  const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);

  expect(wbXml).toContain('name="_xlnm.Print_Area" localSheetId="0"');
  expect(wbXml).toContain('name="_xlnm.Print_Titles" localSheetId="0"');
  expect(sheetXml).toContain('orientation="landscape"');
  expect(sheetXml).toContain('paperSize="9"');
  expect(sheetXml).toContain('fitToPage="1"');
  expect(sheetXml).toContain('<printOptions gridLines="1"/>');
  expect(sheetXml).toContain('<brk id="9" max="16383" man="1"/>');
  expect(sheetXml).toContain('&amp;CQuarterly &amp;A');
});

test('opens an XLSX sheet with view="pageLayout" directly in Page Layout view and restores Normal view on normal sheet', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' +
      '<sheet name="Pivot" sheetId="1" r:id="rId1"/>' +
      '<sheet name="NormalTab" sheetId="2" r:id="rId2"/>' +
      '</sheets></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView view="pageLayout" workbookViewId="0"/></sheetViews>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Pivot Title</t></is></c></row></sheetData>' +
      '</worksheet>',
    )],
    ['xl/worksheets/sheet2.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Normal Cell</t></is></c></row></sheetData>' +
      '</worksheet>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  const buffer = Buffer.from(await blob.arrayBuffer());

  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, { name: 'page-layout-open.xlsx', mimeType: xlsxMime, buffer });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);

  await expect(page.locator('.page-layout-view')).toBeVisible();
  await expect(page.getByRole('button', { name: 'Page Layout' })).toHaveAttribute('aria-pressed', 'true');

  // Switching to NormalTab restores Normal view
  await page.getByRole('navigation', { name: 'Worksheets' }).getByRole('button', { name: 'NormalTab' }).click();
  await expect(page.locator('.page-layout-view')).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Normal', exact: true })).toHaveAttribute('aria-pressed', 'true');
});

test('round-trips XLSX sheet, workbook, and cell protection without loss report warnings', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
    )],
    ['xl/styles.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellXfs count="3">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection hidden="1"/></xf>' +
      '</cellXfs></styleSheet>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<workbookPr date1904="0"/>' +
      '<workbookProtection lockStructure="1"/>' +
      '<sheets><sheet name="Protected" sheetId="1" r:id="rId1"/></sheets></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetData>' +
      '<row r="1">' +
      '<c r="A1" t="inlineStr"><is><t>Locked</t></is></c>' +
      '<c r="B1" s="1" t="inlineStr"><is><t>Editable</t></is></c>' +
      '<c r="C1" s="2"><f>1+2</f><v>3</v></c>' +
      '</row>' +
      '</sheetData>' +
      '<sheetProtection sheet="1" objects="1" scenarios="1"/>' +
      '</worksheet>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  const buffer = Buffer.from(await blob.arrayBuffer());

  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, { name: 'protected-roundtrip.xlsx', mimeType: xlsxMime, buffer });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('protected-roundtrip');

  // Review tab shows Unprotect Sheet and Unprotect Workbook active
  await page.getByRole('tab', { name: 'Review' }).click();
  await expect(page.getByRole('button', { name: 'Unprotect Sheet' })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Unprotect Workbook' })).toBeVisible();

  // Hidden formula cell C1 masks its formula in the formula bar
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('C1');
  await nameBox.press('Enter');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('');

  // Locked cell A1 blocks editing
  await nameBox.fill('A1');
  await nameBox.press('Enter');
  await page.keyboard.type('Nope');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'A1, Locked' })).toHaveAttribute('aria-label', 'A1, Locked');

  // Unlocked cell B1 allows editing
  await nameBox.fill('B1');
  await nameBox.press('Enter');
  await page.keyboard.type('Updated');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B1, Updated' })).toHaveAttribute('aria-label', 'B1, Updated');

  // Export back to XLSX and confirm protection XML is retained
  await page.getByRole('tab', { name: 'File' }).click();
  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  await page.getByRole('dialog', { name: 'XLSX export report' }).getByRole('button', { name: 'Continue' }).click();
  const download = await downloadPromise;
  const savedPath = await download.path();
  expect(savedPath).toBeTruthy();
  const savedBytes = await readFile(savedPath!);
  const exportedParts = await readProbeParts(new Blob([savedBytes]));
  const decoder = new TextDecoder();
  expect(decoder.decode(exportedParts.get('xl/workbook.xml'))).toContain('<workbookProtection lockStructure="1"/>');
  expect(decoder.decode(exportedParts.get('xl/worksheets/sheet1.xml'))).toContain('<sheetProtection sheet="1" objects="1" scenarios="1"/>');
  expect(decoder.decode(exportedParts.get('xl/styles.xml'))).toContain('<protection locked="0"/>');
  expect(decoder.decode(exportedParts.get('xl/styles.xml'))).toContain('<protection hidden="1"/>');
});

test('exports and re-imports Excel Tables, defined names, and live 2D charts without omission warnings', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sales" sheetId="1" r:id="rId1"/></sheets>' +
      '<definedNames><definedName name="SalesAmount">Sales!$B$2:$B$3</definedName></definedNames>' +
      '</workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetData>' +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>East</t></is></c><c r="B2"><v>120</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>West</t></is></c><c r="B3"><v>80</v></c></row>' +
      '</sheetData>' +
      '<drawing r:id="rId1"/>' +
      '<tableParts count="1"><tablePart r:id="rId2"/></tableParts>' +
      '</worksheet>',
    )],
    ['xl/worksheets/_rels/sheet1.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/tables/table1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="SalesTbl" displayName="SalesTbl" ref="A1:B3">' +
      '<autoFilter ref="A1:B3"/>' +
      '<tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/></tableColumns>' +
      '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
      '</table>',
    )],
    ['xl/drawings/drawing1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor editAs="twoCell">' +
      '<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
    )],
    ['xl/drawings/_rels/drawing1.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/charts/chart1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>' +
      '<c:ser><c:idx val="0"/><c:order val="0"/>' +
      '<c:cat><c:strRef><c:f>Sales!$A$2:$A$3</c:f></c:strRef></c:cat>' +
      '<c:val><c:numRef><c:f>Sales!$B$2:$B$3</c:f></c:numRef></c:val></c:ser>' +
      '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
      '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/><c:crosses val="autoZero"/></c:catAx>' +
      '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/><c:crosses val="autoZero"/></c:valAx>' +
      '</c:plotArea></c:chart></c:chartSpace>',
    )],
  ]);

  const buffer = Buffer.from(await (await writeProbeParts(parts)).arrayBuffer());
  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, { name: 'objects-roundtrip.xlsx', mimeType: xlsxMime, buffer });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('objects-roundtrip');
  await expect(page.locator('.chart-overlay, .chart-container, [data-chart-id]').first()).toBeVisible();

  // Export and verify no tables/defined-names/charts omission warnings
  await page.getByRole('tab', { name: 'File' }).click();
  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await expect(exportReport).not.toContainText('tables:');
  await expect(exportReport).not.toContainText('defined-names:');
  await expect(exportReport).not.toContainText('charts:');
  await exportReport.getByRole('button', { name: 'Continue' }).click();

  const savedPath = await (await downloadPromise).path();
  const savedBytes = await readFile(savedPath!);
  const exportedParts = await readProbeParts(new Blob([savedBytes]));
  const decoder = new TextDecoder();
  expect(exportedParts.has('xl/tables/table1.xml')).toBe(true);
  expect(exportedParts.has('xl/charts/chart1.xml')).toBe(true);
  expect(decoder.decode(exportedParts.get('xl/workbook.xml'))).toContain('name="SalesAmount"');

  // Re-open the exported file and confirm zero import loss warnings
  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, { name: 'reimported.xlsx', mimeType: xlsxMime, buffer: Buffer.from(savedBytes) });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('reimported');
  await expect(page.locator('.chart-overlay, .chart-container, [data-chart-id]').first()).toBeVisible();
});

test('exports a blank newly authored workbook directly to XLSX via File → Export page', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('A1');
  await nameBox.press('Enter');
  await page.keyboard.type('Hello Excel');
  await page.keyboard.press('Enter');

  await page.getByRole('tab', { name: 'File' }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await expect(page.getByRole('heading', { name: 'Export' })).toBeVisible();
  await expect(page.getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ })).toBeVisible();
  await expect(page.getByRole('button', { name: /ExcelLight Package \(\.exlt\)/ })).toBeVisible();

  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await exportReport.getByRole('button', { name: 'Continue' }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toMatch(/\.xlsx$/i);

  const savedBytes = await readFile((await download.path())!);
  await page.getByRole('tab', { name: 'File' }).click();
  await chooseFile(page, { name: 'from-blank.xlsx', mimeType: xlsxMime, buffer: Buffer.from(savedBytes) });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A1, Hello Excel' })).toHaveAttribute('aria-label', 'A1, Hello Excel');
});
