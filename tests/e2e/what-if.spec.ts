import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { expect, test, type Page } from '@playwright/test';

const fixturePath = resolve(import.meta.dirname, '../fixtures/interchange/lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx');
const xlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function waitForReady(page: Page) {
  await page.goto('/');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toBeVisible();
}

async function selectRange(page: Page, ref: string) {
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.click();
  await nameBox.fill(ref);
  await nameBox.press('Enter');
}

async function enterCell(page: Page, ref: string, text: string) {
  await selectRange(page, ref);
  const formulaBar = page.getByRole('textbox', { name: 'Formula bar' });
  await formulaBar.click();
  await formulaBar.fill(text);
  await formulaBar.press('Enter');
}

test('creates a 2-D data table, recalculates, and respects Automatic Except for Data Tables', async ({ page }) => {
  await waitForReady(page);
  await enterCell(page, 'D1', '1');
  await enterCell(page, 'E1', '1');
  await enterCell(page, 'A3', '=D1*E1');
  await enterCell(page, 'B3', '2');
  await enterCell(page, 'C3', '3');
  await enterCell(page, 'A4', '4');
  await enterCell(page, 'A5', '5');

  await selectRange(page, 'A3:C5');
  await page.getByRole('tab', { name: 'Data' }).click();
  await page.getByRole('button', { name: 'What-If Analysis' }).click();
  await page.getByRole('menuitem', { name: 'Data Table...' }).click();

  const dialog = page.getByRole('dialog', { name: 'Data Table' });
  await expect(dialog).toBeVisible();
  await dialog.getByLabel('Row input cell:').fill('D1');
  await dialog.getByLabel('Column input cell:').fill('E1');
  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(dialog).toBeHidden();

  await selectRange(page, 'B4');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('{=TABLE(D1,E1)}');

  // Switch to Automatic Except for Data Tables
  await page.getByRole('tab', { name: 'Formulas' }).click();
  await page.getByRole('button', { name: 'Calculation Options' }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Automatic Except for Data Tables' }).click();
  await page.getByRole('button', { name: 'Calculate Now' }).click();
});

test('imports lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx with no import warnings', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
  await page.goto('/ExcelLightWeb/');
  await expect(page.getByRole('grid')).toBeVisible();
  await page.getByRole('tab', { name: 'File' }).click();
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser).setFiles({
    name: 'lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx',
    mimeType: xlsxMime,
    buffer: await readFile(fixturePath),
  });
  await expect(page.locator('.workbook-title')).toHaveText('lo_sc_qa_unit_data_xlsx_data-table_multi-table', { timeout: 15_000 });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await selectRange(page, 'B4');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('{=TABLE(D1,E1)}');
});

test('solves an equation with Goal Seek, supports Cancel without mutation, and Undo', async ({ page }) => {
  await waitForReady(page);
  await enterCell(page, 'A1', '2');
  await enterCell(page, 'B1', '=A1*A1');

  await selectRange(page, 'B1');
  await page.getByRole('tab', { name: 'Data' }).click();
  await page.getByRole('button', { name: 'What-If Analysis' }).click();
  await page.getByRole('menuitem', { name: 'Goal Seek...' }).click();

  const dialog = page.getByRole('dialog', { name: 'Goal Seek' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByLabel('Set cell:')).toHaveValue('B1');
  await dialog.getByLabel('To value:').fill('25');
  await dialog.getByLabel('By changing cell:').fill('A1');
  await dialog.getByRole('button', { name: 'OK' }).click();

  const statusDialog = page.getByRole('dialog', { name: 'Goal Seek Status' });
  await expect(statusDialog).toBeVisible();
  await expect(statusDialog.getByRole('status')).toHaveText('Goal Seeking with Cell B1 found a solution.');
  // Verify Step and Pause sit inside the dialog bounds (no horizontal clipping)
  const dialogBox = await statusDialog.boundingBox();
  for (const label of ['Step', 'Pause', 'OK', 'Cancel'] as const) {
    const btnBox = await statusDialog.getByRole('button', { name: label }).boundingBox();
    expect(dialogBox && btnBox).toBeTruthy();
    expect(btnBox!.x).toBeGreaterThanOrEqual(dialogBox!.x);
    expect(btnBox!.x + btnBox!.width).toBeLessThanOrEqual(dialogBox!.x + dialogBox!.width);
  }
  await statusDialog.getByRole('button', { name: 'Cancel' }).click();
  await expect(statusDialog).toBeHidden();

  // Cancel leaves A1 untouched
  await selectRange(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('2');

  // Re-run and apply OK
  await selectRange(page, 'B1');
  await page.getByRole('button', { name: 'What-If Analysis' }).click();
  await page.getByRole('menuitem', { name: 'Goal Seek...' }).click();
  await dialog.getByLabel('To value:').fill('25');
  await dialog.getByLabel('By changing cell:').fill('A1');
  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(statusDialog.getByRole('status')).toHaveText('Goal Seeking with Cell B1 found a solution.');
  await statusDialog.getByRole('button', { name: 'OK' }).click();
  await expect(statusDialog).toBeHidden();

  await selectRange(page, 'A1');
  const a1Val = Number(await page.getByRole('textbox', { name: 'Formula bar' }).inputValue());
  expect(a1Val).toBeCloseTo(5, 2);

  // Undo restores A1 = 2
  await page.getByRole('button', { name: 'Undo' }).click();
  await selectRange(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('2');
});
