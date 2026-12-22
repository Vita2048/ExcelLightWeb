import { expect, test } from '@playwright/test';

const path = '/ExcelLightWeb/';

test('defines formula and spill-range names in Define Name, shows them in Name Manager, and evaluates them live', async ({ page }) => {
  await page.goto(path);
  const grid = page.getByRole('grid');
  const bar = page.getByRole('textbox', { name: 'Formula bar' });

  // Populate A1:A3 and spill =A1:A3 in B1
  await bar.fill('10');
  await bar.press('Enter');
  await bar.fill('20');
  await bar.press('Enter');
  await bar.fill('30');
  await bar.press('Enter');
  await grid.press('ArrowUp');
  await grid.press('ArrowUp');
  await grid.press('ArrowUp');
  await grid.press('ArrowRight');
  await bar.fill('=A1:A3');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B3, 30', exact: true })).toBeAttached();

  // Define TaxRate = =0.2
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  const defDialog = page.getByRole('dialog', { name: 'New Name' });
  await defDialog.getByRole('textbox', { name: 'Name', exact: true }).fill('TaxRate');
  await defDialog.getByRole('textbox', { name: 'Refers to' }).fill('=0.2');
  await defDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(defDialog).toBeHidden();

  // Define SpillList = =Sheet1!$B$1#
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  await defDialog.getByRole('textbox', { name: 'Name', exact: true }).fill('SpillList');
  await defDialog.getByRole('textbox', { name: 'Refers to' }).fill('=Sheet1!$B$1#');
  await defDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(defDialog).toBeHidden();

  // Verify Name Manager displays both formulas, Excel-matching values, and error filter classification
  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  const mgr = page.getByRole('dialog', { name: 'Name Manager' });
  const spillRow = mgr.getByRole('row', { name: /SpillList/ });
  const taxRow = mgr.getByRole('row', { name: /TaxRate/ });
  await expect(spillRow).toContainText('=Sheet1!$B$1#');
  await expect(spillRow.locator('td').nth(1)).toHaveText('{...}');
  await expect(spillRow).not.toContainText('#REF!');
  await expect(taxRow).toContainText('=0.2');
  await expect(taxRow.locator('td').nth(1)).toHaveText('0.2');
  await mgr.getByRole('button', { name: 'Filter' }).click();
  await mgr.getByRole('menuitemcheckbox', { name: 'Names with Errors' }).click();
  await expect(spillRow).toHaveCount(0);
  await expect(taxRow).toHaveCount(0);
  await mgr.getByRole('button', { name: 'Filter' }).click();
  await mgr.getByRole('menuitem', { name: 'Clear Filter' }).click();
  await mgr.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(mgr).toBeHidden();

  // Evaluate formulas referencing both defined names in C1 and C2
  await grid.press('ArrowUp');
  await grid.press('ArrowRight');
  await bar.fill('=100*TaxRate');
  await bar.press('Enter');
  await bar.fill('=SUM(SpillList)');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'C1, 20', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C2, 60', exact: true })).toBeAttached();
});
