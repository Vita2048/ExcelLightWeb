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

async function seedData(page: Page) {
  const rows: readonly (readonly [string, string])[] = [
    ['A1', 'Quarter'], ['B1', 'East'], ['C1', 'West'],
    ['A2', 'Q1'], ['B2', '100'], ['C2', '120'],
    ['A3', 'Q2'], ['B3', '150'], ['C3', '180'],
    ['A4', 'Q3'], ['B4', '200'], ['C4', '160'],
  ];
  for (const [cell, val] of rows) {
    await go(page, cell, val);
  }
}

test('inserts 3-D Clustered Column chart, adjusts 3-D Rotation in Format Pane, undoes, and switches to 3-D Pie', async ({ page }) => {
  await page.goto(path);
  await seedData(page);
  await go(page, 'A1');

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: '3-D Clustered Column', exact: true }).click();

  const chart = page.locator('.chart-frame[aria-label="Chart 1"]');
  await expect(chart).toBeVisible();
  // 3 walls + 6 columns * 3 faces = 21 3D polygons
  const polyPaths = chart.locator('g > path');
  await expect.poll(async () => polyPaths.count()).toBeGreaterThanOrEqual(21);

  // Open Format Chart Area via Chart Format ribbon or double-clicking the chart frame
  await chart.click();
  await page.getByRole('tab', { name: 'Format', exact: true }).click();
  await page.getByRole('button', { name: 'Format Selection', exact: true }).click();

  const pane = page.getByRole('complementary', { name: 'Format Chart' });
  await expect(pane).toBeVisible();
  await expect(pane.locator('summary', { hasText: '3-D Rotation' })).toBeVisible();

  const rotXInput = pane.getByLabel('3-D X Rotation', { exact: true });
  const rotYInput = pane.getByLabel('3-D Y Rotation', { exact: true });
  const readPaths = () => polyPaths.evaluateAll(nodes => nodes.map(n => n.getAttribute('d') ?? '').join('|'));
  const initialD = await readPaths();

  await rotXInput.fill('35');
  await rotYInput.fill('45');
  await expect.poll(readPaths).not.toBe(initialD);

  // Reset 3-D Rotation restores default projection
  await pane.getByRole('button', { name: 'Reset 3-D Rotation', exact: true }).click();
  await expect.poll(readPaths).toBe(initialD);

  // Switch to 3-D Pie via Chart Design -> Change Chart Type
  await page.getByRole('tab', { name: 'Chart Design', exact: true }).click();
  await page.getByRole('button', { name: 'Change Chart Type', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Change Chart Type' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('option', { name: 'Pie', exact: true }).click();
  await dialog.getByRole('option', { name: '3-D Pie', exact: true }).click();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(dialog).toBeHidden();
  await expect.poll(async () => chart.locator('g > path').count()).toBeGreaterThan(3);

  // Undo switches back to 3-D Clustered Column
  await page.keyboard.press('Control+z');
  await expect.poll(async () => chart.locator('g > path').count()).toBeGreaterThanOrEqual(21);
});
