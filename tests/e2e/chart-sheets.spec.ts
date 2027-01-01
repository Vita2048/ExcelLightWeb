import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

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

async function seedChartData(page: Page) {
  const rows: readonly (readonly [string, string])[] = [
    ['A1', 'Quarter'], ['B1', 'East'], ['C1', 'West'],
    ['A2', 'Q1'], ['B2', '100'], ['C2', '120'],
    ['A3', 'Q2'], ['B3', '150'], ['C3', '180'],
  ];
  for (const [cell, val] of rows) {
    await go(page, cell, val);
  }
}

test('moves chart to New sheet with Excel-style icons, disables worksheet ribbon controls, and moves back with Undo', async ({ page }) => {
  await page.goto(path);
  await seedChartData(page);
  await go(page, 'A1');

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click();

  const chart1 = page.locator('.chart-frame[aria-label="Chart 1"]');
  await expect(chart1).toBeVisible();

  // Open Move Chart dialog from Chart Design ribbon
  await page.getByRole('tab', { name: 'Chart Design', exact: true }).click();
  await page.getByRole('button', { name: 'Move Chart', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Move Chart' });
  await expect(dialog).toBeVisible();
  await expect(dialog.locator('svg.move-chart-icon')).toHaveCount(2);

  // Select New sheet radio and confirm Chart1
  const newSheetInput = dialog.getByLabel('New sheet name');
  await newSheetInput.fill('SalesChart');
  await expect(dialog.getByRole('radio', { name: 'New sheet:' })).toBeChecked();
  await dialog.getByRole('button', { name: 'OK' }).click();

  // Chart sheet view opens without worksheet grid
  const chartSheetView = page.locator('.chart-sheet-view[aria-label="Chart sheet SalesChart"]');
  await expect(chartSheetView).toBeVisible();
  await expect(page.locator('.worksheet-grid')).toHaveCount(0);
  await expect(page.locator('.sheet-tabs button', { hasText: 'SalesChart' })).toBeVisible();

  // Formula bar and Name box are disabled
  await expect(page.getByRole('textbox', { name: 'Name box' })).toBeDisabled();
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toBeDisabled();

  // Chart Design tab is active and Move Chart is available
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toHaveAttribute('aria-selected', 'true');

  // Verify Home ribbon disables worksheet controls while Copy stays enabled
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Cut', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Copy', exact: true })).toBeEnabled();

  // Verify Insert ribbon disables Table
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Table', exact: true })).toBeDisabled();

  // Verify Data ribbon disables Data Tools
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Flash Fill', exact: true })).toBeDisabled();

  // Verify View ribbon disables Gridlines/Headings/Zoom to Selection while Zoom.../100% stay enabled
  await page.getByRole('tab', { name: 'View', exact: true }).click();
  await expect(page.getByRole('checkbox', { name: 'Gridlines' })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Zoom to Selection', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Zoom...', exact: true })).toBeEnabled();
  await expect(page.getByRole('button', { name: '100%', exact: true })).toBeEnabled();

  // Verify Formulas ribbon disables Insert Function while Name Manager stays enabled
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Insert Function', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Name Manager', exact: true })).toBeEnabled();

  // Move chart back to Object in: Sheet1
  await page.getByRole('tab', { name: 'Chart Design', exact: true }).click();
  await page.getByRole('button', { name: 'Move Chart', exact: true }).click();
  const moveBackDialog = page.getByRole('dialog', { name: 'Move Chart' });
  await moveBackDialog.getByRole('radio', { name: 'Object in:' }).check();
  await moveBackDialog.getByLabel('Destination worksheet').selectOption({ label: 'Sheet1' });
  await moveBackDialog.getByRole('button', { name: 'OK' }).click();

  await expect(page.locator('.sheet-tabs button', { hasText: 'SalesChart' })).toHaveCount(0);
  await expect(page.locator('.chart-frame[aria-label="Chart 1"]')).toBeVisible();

  // Undo restores the SalesChart sheet; clicking it opens the chart sheet view again
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  const restoredTab = page.locator('.sheet-tabs button', { hasText: 'SalesChart' });
  await expect(restoredTab).toBeVisible();
  await restoredTab.click();
  await expect(chartSheetView).toBeVisible();
});
