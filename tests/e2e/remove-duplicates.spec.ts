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

test('removes duplicate rows via Data → Data Tools → Remove Duplicates and undoes atomically', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Region'], ['B1', 'Product'], ['C1', 'Amount'],
    ['A2', 'East'], ['B2', 'Pen'], ['C2', '10'],
    ['A3', 'east'], ['B3', 'PEN'], ['C3', '99'],
    ['A4', 'East'], ['B4', 'Book'], ['C4', '5'],
    ['A5', 'West'], ['B5', 'Pen'], ['C5', '7'],
  ]);
  await go(page, 'A2');

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const removeBtn = page.getByRole('button', { name: 'Remove Duplicates', exact: true });
  await expect(removeBtn).toHaveClass(/ribbon-large/);
  await expect(removeBtn.locator('svg.ribbon-glyph')).toBeVisible();

  await removeBtn.click();
  const dialog = page.locator('dialog.remove-duplicates-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog).toHaveAttribute('aria-label', 'Remove Duplicates');
  await expect(dialog.locator('.dialog-actions button')).toHaveText(['OK', 'Cancel']);

  const headersCheck = dialog.getByRole('checkbox', { name: 'My data has headers' });
  await expect(headersCheck).toBeChecked();

  const columnsGroup = dialog.getByRole('group', { name: 'Columns' });
  await expect(columnsGroup.locator('label')).toHaveText(['Region', 'Product', 'Amount']);
  for (const col of ['Region', 'Product', 'Amount']) {
    await expect(columnsGroup.getByRole('checkbox', { name: col })).toBeChecked();
  }

  // Unselect All disables OK; Select All re-enables OK.
  await dialog.getByRole('button', { name: 'Unselect All', exact: true }).click();
  await expect(dialog.getByRole('button', { name: 'OK', exact: true })).toBeDisabled();
  await dialog.getByRole('button', { name: 'Select All', exact: true }).click();
  await expect(dialog.getByRole('button', { name: 'OK', exact: true })).toBeEnabled();

  // Uncheck Amount so duplicate detection compares Region + Product only.
  await columnsGroup.getByRole('checkbox', { name: 'Amount' }).uncheck();

  // Toggling My data has headers switches labels to Column A/B/C while preserving selection.
  await headersCheck.uncheck();
  await expect(columnsGroup.locator('label')).toHaveText(['Column A', 'Column B', 'Column C']);
  await expect(columnsGroup.getByRole('checkbox', { name: 'Column A' })).toBeChecked();
  await expect(columnsGroup.getByRole('checkbox', { name: 'Column C' })).not.toBeChecked();
  await headersCheck.check();
  await expect(columnsGroup.getByRole('checkbox', { name: 'Amount' })).not.toBeChecked();

  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();

  const resultDialog = page.locator('dialog.remove-duplicates-result-dialog');
  await expect(resultDialog).toBeVisible();
  await expect(resultDialog).toHaveAttribute('aria-label', 'Remove Duplicates');
  await expect(resultDialog).toContainText('1 duplicate value found and removed; 3 unique values remain.');
  await resultDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(resultDialog).toBeHidden();

  await expect(page.getByRole('gridcell', { name: 'A2, East' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C2, 10' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, East' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B3, Book' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, West' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C4, 7' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A5, West' })).toHaveCount(0);

  // Undo restores all removed rows atomically.
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A3, east' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A5, West' })).toBeAttached();
});

test('shows Remove Duplicates Warning for partial selection and reports when no duplicates exist', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Item'], ['B1', 'Tag'],
    ['A2', 'Alpha'], ['B2', 'One'],
    ['A3', 'Alpha'], ['B3', 'Two'],
    ['A4', 'Beta'], ['B4', 'Three'],
  ]);

  await extend(page, 'A1', 3, 0);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Remove Duplicates', exact: true }).click();

  const warning = page.getByRole('dialog', { name: 'Remove Duplicates Warning', exact: true });
  await expect(warning).toBeVisible();
  await expect(warning.getByRole('radio', { name: 'Expand the selection' })).toBeChecked();
  await expect(warning.locator('.dialog-actions button')).toHaveText(['Remove Duplicates...', 'Cancel']);

  await warning.getByRole('radio', { name: 'Continue with the current selection' }).check();
  await warning.getByRole('button', { name: 'Remove Duplicates...', exact: true }).click();
  await expect(warning).toBeHidden();

  const dialog = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await expect(dialog.getByRole('checkbox', { name: 'My data has headers' })).not.toBeChecked();
  await expect(dialog.getByRole('group', { name: 'Columns' }).locator('label')).toHaveText(['Column A']);
  await dialog.getByRole('checkbox', { name: 'My data has headers' }).check();
  await expect(dialog.getByRole('group', { name: 'Columns' }).locator('label')).toHaveText(['Item']);
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  const result1 = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await expect(result1).toContainText('1 duplicate value found and removed; 2 unique values remain.');
  await result1.getByRole('button', { name: 'OK', exact: true }).click();

  // Adjacent column B stayed in place.
  await expect(page.getByRole('gridcell', { name: 'A3, Beta' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B3, Two' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B4, Three' })).toBeAttached();

  // Running again on A1:A3 finds no duplicates.
  await extend(page, 'A1', 2, 0);
  await page.getByRole('button', { name: 'Remove Duplicates', exact: true }).click();
  await page.getByRole('dialog', { name: 'Remove Duplicates Warning', exact: true })
    .getByRole('button', { name: 'Remove Duplicates...', exact: true }).click();
  const dialog2 = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await dialog2.getByRole('checkbox', { name: 'My data has headers' }).check();
  await dialog2.getByRole('button', { name: 'OK', exact: true }).click();

  const result2 = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await expect(result2).toContainText('No duplicate values found.');
  await result2.getByRole('button', { name: 'OK', exact: true }).click();
});

test('shrinks an Excel Table with a Total Row and recalculates SUBTOTAL on Remove Duplicates', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Name'], ['B1', 'Amount'],
    ['A2', 'Tea'], ['B2', '10'],
    ['A3', 'tea'], ['B3', '25'],
    ['A4', 'Coffee'], ['B4', '30'],
  ]);
  await extend(page, 'A1', 3, 1);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table', exact: true });
  await expect(create.getByRole('checkbox', { name: 'My table has headers' })).toBeChecked();
  await create.getByRole('button', { name: 'OK', exact: true }).click();

  await page.getByRole('checkbox', { name: 'Total Row' }).check();
  await expect(page.getByRole('gridcell', { name: 'A5, Total' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B5, 65' })).toBeAttached();

  await go(page, 'A2');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Remove Duplicates', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await expect(dialog.getByRole('group', { name: 'Columns' }).locator('label')).toHaveText(['Name', 'Amount']);
  await dialog.getByRole('group', { name: 'Columns' }).getByRole('checkbox', { name: 'Amount' }).uncheck();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  const result = page.getByRole('dialog', { name: 'Remove Duplicates', exact: true });
  await expect(result).toContainText('1 duplicate value found and removed; 2 unique values remain.');
  await result.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(page.getByRole('gridcell', { name: 'A3, Coffee' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, Total' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B4, 40' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A5, Total' })).toHaveCount(0);
});
