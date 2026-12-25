import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';

const appPath = '/ExcelLightWeb/';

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

async function openCsvViaBackstage(page: Page, name: string, content: string) {
  await page.getByRole('tab', { name: 'File' }).click();
  await expect(page.getByRole('dialog', { name: 'File Home' })).toBeVisible();
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser).setFiles({
    name,
    mimeType: name.endsWith('.tsv') ? 'text/tab-separated-values' : 'text/csv',
    buffer: Buffer.from(content, 'utf-8'),
  });
}

test('imports a semicolon-delimited CSV with preview, cancel, formula-text safeguard, and grid focus', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  const euroCsv = 'Item;Price;Note\nWidget;1 234,50;=SUM(A1:A2)\nGadget;9,99;OK\n';
  await openCsvViaBackstage(page, 'sales_eu.csv', euroCsv);

  const dialog = page.getByRole('dialog', { name: /Import CSV \/ TSV — sales_eu\.csv/ });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByLabel('Delimiter')).toHaveValue('semicolon');
  await expect(dialog.getByLabel('Decimal separator')).toHaveValue(',');
  await expect(dialog.getByRole('region', { name: 'CSV import preview' })).toContainText('1 234,50');

  // Cancel keeps Book1 untouched.
  await dialog.getByRole('button', { name: 'Cancel' }).click();
  await expect(dialog).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('Book1');

  // Re-open, switch to comma to confirm preview updates, then back to semicolon and import.
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).waitFor();
  const chooser2 = page.waitForEvent('filechooser');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser2).setFiles({
    name: 'sales_eu.csv',
    mimeType: 'text/csv',
    buffer: Buffer.from(euroCsv, 'utf-8'),
  });
  await expect(dialog).toBeVisible();
  await dialog.getByLabel('Delimiter').selectOption('comma');
  await expect(dialog.getByRole('region', { name: 'CSV import preview' })).toContainText('Item;Price;Note');
  await dialog.getByLabel('Delimiter').selectOption('semicolon');
  await dialog.getByRole('button', { name: 'Import', exact: true }).click();

  await expect(dialog).toHaveCount(0);
  await expect(page.locator('.workbook-title')).toHaveText('sales_eu');
  await expect(page.getByRole('gridcell', { name: 'B2, 1234.5' })).toHaveAttribute('aria-label', 'B2, 1234.5');
  // Formula-text safeguard: C2 is literal text, not an evaluated formula.
  await expect(page.getByRole('gridcell', { name: 'C2, =SUM(A1:A2)' })).toHaveAttribute('aria-label', 'C2, =SUM(A1:A2)');

  // Grid focus is restored so arrow keys move the active cell.
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');
});

test('exports active sheet as TSV and CSV with multi-sheet notice without clearing dirty state', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();

  // Populate A1:B2 on Sheet1 and add Sheet2 so multi-sheet warning displays.
  await page.keyboard.type('Name');
  await page.keyboard.press('Tab');
  await page.keyboard.type('Score');
  await page.keyboard.press('Enter');
  await page.getByRole('textbox', { name: 'Name box' }).fill('A2');
  await page.getByRole('textbox', { name: 'Name box' }).press('Enter');
  await page.keyboard.type('Alice');
  await page.keyboard.press('Tab');
  await page.keyboard.type('95');
  await page.keyboard.press('Enter');
  await page.getByRole('button', { name: 'New sheet' }).click();
  await page.getByRole('button', { name: 'Sheet1' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');

  // Export as TSV.
  await page.getByRole('tab', { name: 'File' }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /CSV \/ TSV Text/ }).click();

  const exportDialog = page.getByRole('dialog', { name: /Export CSV \/ TSV — Book1/ });
  await expect(exportDialog).toBeVisible();
  await expect(exportDialog).toContainText('Only the active sheet will be exported');
  await exportDialog.getByLabel('Delimiter').selectOption('tab');
  await exportDialog.getByLabel('Encoding').selectOption('utf-8');
  await expect(exportDialog.getByLabel('CSV export preview')).toContainText('Name\tScore');

  const downloadPromise = page.waitForEvent('download');
  await exportDialog.getByRole('button', { name: 'Export', exact: true }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('Book1.tsv');
  const downloadedPath = await download.path();
  expect(downloadedPath).toBeTruthy();
  const text = await readFile(downloadedPath!, 'utf-8');
  expect(text).toBe('Name\tScore\r\nAlice\t95');

  // Unsaved state is preserved.
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
});
