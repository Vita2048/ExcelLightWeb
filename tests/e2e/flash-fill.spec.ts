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

test('splits names from Data → Data Tools → Flash Fill and undoes atomically', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Full Name'], ['B1', 'First'],
    ['A2', 'John Smith'], ['B2', 'John'],
    ['A3', 'Jane Doe'],
    ['A4', 'Mary Jane Watson'],
  ]);
  await go(page, 'B3');

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const dataTools = page.locator('.ribbon-panel:not([hidden]) fieldset', { hasText: 'Data Tools' });
  const flashFillBtn = dataTools.getByRole('button', { name: 'Flash Fill', exact: true });
  await expect(flashFillBtn).toHaveClass(/ribbon-large/);
  await expect(flashFillBtn).toHaveAttribute('title', 'Flash Fill (Ctrl+E)');
  await expect(flashFillBtn.locator('svg.ribbon-glyph')).toBeVisible();
  await expect(dataTools.locator('> button, > .ribbon-flyout-wrap > button, > .ribbon-split-large > button[aria-haspopup="menu"]')).toHaveText([
    /Text to\s*Columns/,
    /Flash\s*Fill/,
    /Remove\s*Duplicates/,
    /Data\s*Validation/,
  ]);

  await flashFillBtn.click();
  await expect(page.locator('.edit-status')).toContainText('Flash Fill filled 2 cells in B1:B4.');
  await expect(page.getByRole('gridcell', { name: 'B3, Jane' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B4, Mary' })).toBeAttached();

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'B3, Jane' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'B4, Mary' })).toHaveCount(0);
});

test('combines two columns into formatted emails with Ctrl+E and reports when no pattern matches', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'John'], ['B1', 'Smith'], ['C1', 'jsmith@acme.com'],
    ['A2', 'Jane'], ['B2', 'Doe'], ['C2', 'jdoe@acme.com'],
    ['A3', 'Grace'], ['B3', 'Hopper'],
  ]);
  await go(page, 'C3');

  await page.getByRole('grid').press('Control+e');
  await expect(page.locator('.edit-status')).toContainText('Flash Fill filled 1 cell in C1:C3.');
  await expect(page.getByRole('gridcell', { name: 'C3, ghopper@acme.com' })).toBeAttached();

  // Attempting Flash Fill with an uninferable pattern shows Excel-style error feedback.
  await enter(page, [
    ['E1', 'abc'], ['F1', 'xyz'],
    ['E2', 'def'],
  ]);
  await go(page, 'F2');
  await page.getByRole('grid').press('Control+e');
  await expect(page.locator('.edit-status')).toContainText("didn't see a pattern");
});
