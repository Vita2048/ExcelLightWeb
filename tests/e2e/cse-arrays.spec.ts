import { expect, test } from '@playwright/test';

const path = '/ExcelLightWeb/';

test('enters multi-cell CSE array formula with Ctrl+Shift+Enter, displays braces, guards partial edits, and clears full block', async ({ page }) => {
  await page.goto(path);
  const grid = page.getByRole('grid');
  const bar = page.getByRole('textbox', { name: 'Formula bar' });

  // Populate A1:A3 = 1, 2, 3
  await bar.fill('1');
  await bar.press('Enter');
  await bar.fill('2');
  await bar.press('Enter');
  await bar.fill('3');
  await bar.press('Enter');

  // Move to C1 and select C1:C3 with Shift+ArrowDown
  await grid.press('ArrowUp');
  await grid.press('ArrowUp');
  await grid.press('ArrowUp');
  await grid.press('ArrowRight');
  await grid.press('ArrowRight');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');

  // Commit =A1:A3*10 with Ctrl+Shift+Enter
  await bar.click();
  await bar.fill('=A1:A3*10');
  await bar.press('Control+Shift+Enter');

  await expect(page.getByRole('gridcell', { name: 'C1, 10', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C2, 20', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C3, 30', exact: true })).toBeAttached();

  // Formula bar displays braces around CSE formula
  await expect(bar).toHaveValue('{=A1:A3*10}');

  // Attempting to edit C2 alone is rejected with Excel's partial-array error
  await grid.press('ArrowDown');
  await expect(bar).toHaveValue('{=A1:A3*10}');
  await grid.press('Delete');
  await expect(page.getByText(/can't change part of an array/i)).toBeVisible();

  // Selecting full C1:C3 and pressing Delete clears the array
  await grid.press('ArrowUp');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');
  await grid.press('Delete');
  await expect(page.getByRole('gridcell', { name: 'C1, blank', exact: true })).toBeAttached();
  await expect(bar).toHaveValue('');
});
