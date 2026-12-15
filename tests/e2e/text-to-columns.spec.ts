import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';
test.describe.configure({ timeout: 60_000 });

async function go(page: Page, address: string, value?: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
  if (value !== undefined) {
    const formula = page.getByRole('textbox', { name: 'Formula bar' });
    await formula.fill(value);
    await formula.press('Enter');
  }
}

async function enter(page: Page, rows: readonly (readonly [string, string])[]) {
  for (const [address, value] of rows) await go(page, address, value);
}

async function extend(page: Page, address: string, down: number, right: number) {
  await go(page, address);
  for (let index = 0; index < right; index++) await page.getByRole('grid').press('Shift+ArrowRight');
  for (let index = 0; index < down; index++) await page.getByRole('grid').press('Shift+ArrowDown');
}

test('splits delimited text with Text, Date (DMY), Skip, Advanced European numbers, atomic Undo/Redo, and grid focus', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', '"Doe, Jane",0042,skip,15/03/2026,"1.234,50-"'],
    ['A2', '"Roe, Bob",0007,drop,01/02/2026,"98,25"'],
  ]);
  await extend(page, 'A1', 1, 0);

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const ttcBtn = page.getByRole('button', { name: /Text to\s*Columns/i });
  await expect(ttcBtn).toHaveClass(/ribbon-large/);
  await expect(ttcBtn.locator('svg.ribbon-glyph')).toBeVisible();
  await ttcBtn.click();

  const dialog = page.locator('dialog.ttc-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog).toHaveAttribute('aria-label', 'Convert Text to Columns Wizard - Step 1 of 3');
  await expect(dialog.getByRole('radio', { name: /Delimited/i })).toBeChecked();
  await dialog.getByRole('button', { name: 'Next >', exact: true }).click();

  await expect(dialog).toHaveAttribute('aria-label', 'Convert Text to Columns Wizard - Step 2 of 3');
  await dialog.getByRole('checkbox', { name: 'Tab', exact: true }).uncheck();
  await dialog.getByRole('checkbox', { name: 'Comma', exact: true }).check();
  await expect(dialog.getByRole('region', { name: 'Delimited data preview' })).toContainText('Doe, Jane');
  await dialog.getByRole('button', { name: 'Next >', exact: true }).click();

  await expect(dialog).toHaveAttribute('aria-label', 'Convert Text to Columns Wizard - Step 3 of 3');
  const colHeaders = dialog.locator('.ttc-col-header-btn');
  await expect(colHeaders).toHaveCount(5);

  // Column 2 -> Text (preserves leading zeros)
  await colHeaders.nth(1).click();
  await dialog.getByRole('radio', { name: 'Text', exact: true }).check();
  await expect(colHeaders.nth(1)).toHaveText('Text');

  // Column 3 -> Skip
  await colHeaders.nth(2).click();
  await dialog.getByRole('radio', { name: 'Do not import column (skip)', exact: true }).check();
  await expect(colHeaders.nth(2)).toHaveText('Skip Column');

  // Column 4 -> Date (DMY)
  await colHeaders.nth(3).click();
  await dialog.getByRole('radio', { name: 'Date:', exact: true }).check();
  await dialog.getByRole('combobox', { name: 'Date format order' }).selectOption('DMY');
  await expect(colHeaders.nth(3)).toHaveText('DMY');

  // Advanced -> European decimal ',' and thousands '.' (wizard remains visible underneath)
  await dialog.getByRole('button', { name: 'Advanced...', exact: true }).click();
  const advDialog = page.locator('dialog.ttc-advanced-dialog');
  await expect(advDialog).toBeVisible();
  await expect(dialog).toBeVisible();
  await advDialog.getByRole('textbox', { name: 'Decimal separator' }).fill(',');
  await advDialog.getByRole('textbox', { name: 'Thousands separator' }).fill('.');
  await advDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(advDialog).toBeHidden();

  await dialog.getByRole('button', { name: 'Finish', exact: true }).click();
  await expect(dialog).toBeHidden();

  await expect(page.getByRole('gridcell', { name: 'A1, Doe, Jane' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B1, 0042' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C1, 15/3/2026' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'D1, -1234.5' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'D2, 98.25' })).toBeAttached();

  // Grid focus restored: ArrowRight moves active cell caret without extra click.
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');

  // Atomic Undo & Redo
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'B1, 0042' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: /A1, "Doe, Jane"/ })).toBeAttached();

  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'B1, 0042' })).toBeAttached();
});

test('splits fixed-width data to a custom destination with overwrite confirmation and refuses multi-column selection', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', '001 Alpha'],
    ['A2', '002 Beta '],
    ['D1', 'KeepMe'],
  ]);

  // Multi-column selection refusal
  await extend(page, 'A1', 1, 1);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: /Text to\s*Columns/i }).click();
  await expect(page.locator('.edit-status')).toContainText('one column at a time');
  await expect(page.locator('dialog.ttc-dialog')).toHaveCount(0);

  // Single-column fixed-width split to $C$1 (overlaps existing D1)
  await extend(page, 'A1', 1, 0);
  await page.getByRole('button', { name: /Text to\s*Columns/i }).click();
  const dialog = page.locator('dialog.ttc-dialog');
  await expect(dialog).toBeVisible();

  await dialog.getByRole('radio', { name: /Fixed width/i }).check();
  await dialog.getByRole('button', { name: 'Next >', exact: true }).click();

  // Suggested break at 4 separates '001 ' and 'Alpha'
  await expect(dialog.locator('.ttc-break-chip')).toHaveCount(1);
  await dialog.getByRole('button', { name: 'Next >', exact: true }).click();

  await dialog.getByRole('textbox', { name: 'Destination' }).fill('$C$1');
  await dialog.getByRole('button', { name: 'Finish', exact: true }).click();

  // Overwrite alertdialog: Cancel keeps existing data (wizard remains visible underneath)
  const overwrite = page.locator('dialog.ttc-overwrite-dialog');
  await expect(overwrite).toBeVisible();
  await expect(dialog).toBeVisible();
  await expect(overwrite).toContainText("There's already data here");
  await overwrite.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(overwrite).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'D1, KeepMe' })).toBeAttached();

  // Confirm overwrite
  await dialog.getByRole('button', { name: 'Finish', exact: true }).click();
  await expect(overwrite).toBeVisible();
  await overwrite.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();

  await expect(page.getByRole('gridcell', { name: 'C1, 1' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'D1, Alpha' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C2, 2' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /D2, Beta/ })).toBeAttached();
});
