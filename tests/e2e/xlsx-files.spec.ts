import { expect, test, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';
import { writeProbeParts } from '../../src/persistence/bounded-zip';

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
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await expect(exportReport).toContainText('cache-freshness');
  await exportReport.getByRole('button', { name: 'Continue' }).click();
  expect((await download).suggestedFilename()).toMatch(/showcase_data\.xlsx$/i);
  await expect(page.locator('.workbook-title')).toHaveText('showcase_data *');
  await expect(page.locator('.status-bar .edit-status')).toContainText('XLSX export download started');
});
