import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';
test.describe.configure({ timeout: 60_000 });

async function go(page: Page, address: string, value?: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  const grid = page.getByRole('grid');
  await name.fill(address);
  await name.press('Enter');
  await expect(name).toHaveValue(address);
  if (value !== undefined) {
    const formula = page.getByRole('textbox', { name: 'Formula bar' });
    await formula.fill(value);
    await formula.press('Enter');
  }
  await expect(grid).toBeFocused();
}

async function enter(page: Page, rows: readonly (readonly [string, string])[]) {
  for (const [address, value] of rows) await go(page, address, value);
}

async function extend(page: Page, address: string, down: number, right: number) {
  await go(page, address);
  for (let i = 0; i < right; i++) await page.getByRole('grid').press('Shift+ArrowRight');
  for (let i = 0; i < down; i++) await page.getByRole('grid').press('Shift+ArrowDown');
}

test('Data → Outline split Group/Ungroup, Auto Outline, gutter collapse/expand, Detail buttons, and Settings', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Item'], ['B1', 'Q1'], ['C1', 'Q2'], ['D1', 'Total'],
    ['A2', 'Alpha'], ['B2', '10'], ['C2', '15'], ['D2', '=B2+C2'],
    ['A3', 'Beta'], ['B3', '20'], ['C3', '25'], ['D3', '=B3+C3'],
  ]);

  const dataTab = page.getByRole('tab', { name: 'Data', exact: true });
  await dataTab.click();
  const panel = page.locator('.ribbon-panel:not([hidden])');
  await expect(panel.locator('> fieldset > legend')).toHaveText(['Sort & Filter', 'Data Tools', 'Forecast', 'Outline']);

  // Group and Ungroup primary icons must be horizontally centered, with visible gap between label and chevron.
  for (const name of ['Group', 'Ungroup'] as const) {
    const primary = panel.getByRole('button', { name, exact: true });
    const iconBox = await primary.locator('svg').boundingBox();
    const btnBox = await primary.boundingBox();
    if (!iconBox || !btnBox) throw new Error(`${name} split icon layout missing.`);
    expect(Math.abs((iconBox.x + iconBox.width / 2) - (btnBox.x + btnBox.width / 2))).toBeLessThan(1.5);
  }
  const ungroupMenuBtn = panel.getByRole('button', { name: 'Ungroup options', exact: true });
  const labelBox = await ungroupMenuBtn.locator('> span').first().boundingBox();
  const chevronBox = await ungroupMenuBtn.locator('.ribbon-chevron').boundingBox();
  if (!labelBox || !chevronBox) throw new Error('Ungroup options label/chevron missing.');
  expect(chevronBox.y - (labelBox.y + labelBox.height)).toBeGreaterThanOrEqual(2);

  // Clicking the upper Group split button directly opens the Group axis dialog (or groups rows immediately on whole-row selection).
  await extend(page, 'A2', 1, 0);
  await page.getByRole('button', { name: 'Group', exact: true }).click();

  const groupDialog = page.locator('dialog.outline-axis-dialog');
  await expect(groupDialog).toBeVisible();
  await groupDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(groupDialog).toBeHidden();

  const rowGutter = page.locator('.outline-gutter-row');
  await expect(rowGutter).toBeVisible();
  await expect(rowGutter.getByRole('button', { name: 'Row outline level 1' })).toBeVisible();
  await expect(rowGutter.getByRole('button', { name: 'Row outline level 2' })).toBeVisible();

  const rowToggle = rowGutter.getByRole('button', { name: 'Collapse row group 2 to 3' });
  await expect(rowToggle).toBeVisible();
  await rowToggle.click();

  // Grid keeps focus after gutter toggle, and row 2 is hidden in the accessible grid.
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /^A2,/ })).toHaveCount(0);
  await expect(rowGutter.getByRole('button', { name: 'Expand row group 2 to 3' })).toBeVisible();

  // Show Detail from ribbon restores row 2 and preserves grid focus.
  await go(page, 'A4');
  await page.getByRole('button', { name: 'Show Detail', exact: true }).click();
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /^A2,/ })).toHaveCount(1);

  // Hide Detail from ribbon collapses rows 2..3 again.
  await page.getByRole('button', { name: 'Hide Detail', exact: true }).click();
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /^A2,/ })).toHaveCount(0);

  // Level 2 button expands rows 2..3; group columns B..C via Group options -> Group...
  await rowGutter.getByRole('button', { name: 'Row outline level 2' }).click();
  await expect(page.getByRole('gridcell', { name: /^A2,/ })).toHaveCount(1);

  await extend(page, 'B1', 0, 1);
  await page.getByRole('button', { name: 'Group options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group...', exact: true }).click();
  await groupDialog.getByRole('radio', { name: 'Columns' }).check();
  await groupDialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(page.locator('.outline-corner')).toBeVisible();
  const colGutter = page.locator('.outline-gutter-column');
  await colGutter.getByRole('button', { name: 'Collapse column group 2 to 3' }).click();
  await expect(page.getByRole('gridcell', { name: /^B1,/ })).toHaveCount(0);

  // Expand columns B..C, re-select B1:C1, then click upper Ungroup split button to ungroup via Ungroup dialog.
  await colGutter.getByRole('button', { name: 'Expand column group 2 to 3' }).click();
  await expect(page.getByRole('gridcell', { name: /^B1,/ })).toHaveCount(1);
  await extend(page, 'B1', 0, 1);
  await page.getByRole('button', { name: 'Ungroup', exact: true }).click();
  await expect(groupDialog).toBeVisible();
  await groupDialog.getByRole('radio', { name: 'Columns' }).check();
  await groupDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.locator('.outline-gutter-column')).toHaveCount(0);

  // Open Outline Settings dialog via launcher and toggle summaryBelow off.
  await page.getByRole('button', { name: 'Outline Settings', exact: true }).click();
  const settingsDialog = page.locator('dialog.outline-settings-dialog');
  await expect(settingsDialog).toBeVisible();
  await settingsDialog.getByRole('checkbox', { name: 'Summary rows below detail' }).uncheck();
  await settingsDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(settingsDialog).toBeHidden();
  await expect(rowGutter.getByRole('button', { name: 'Collapse row group 2 to 3' })).toBeVisible();

  // Clear Outline via Ungroup options removes outline gutter.
  await page.getByRole('button', { name: 'Ungroup options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear Outline', exact: true }).click();
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.locator('.worksheet-outline-frame')).toHaveCount(0);

  // Auto Outline via Group options creates column outline from =B2+C2 in D2/D3.
  await page.getByRole('button', { name: 'Group options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Auto Outline', exact: true }).click();
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.locator('.outline-gutter-column')).toBeVisible();
});

test('Subtotal dialog aligns checkboxes inline with labels and inserts, collapses, and removes SUBTOTALs', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Region'], ['B1', 'Amount'],
    ['A2', 'East'], ['B2', '10'],
    ['A3', 'East'], ['B3', '15'],
    ['A4', 'West'], ['B4', '30'],
  ]);
  await go(page, 'A2');

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Subtotal', exact: true }).click();

  const dialog = page.locator('dialog.subtotal-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('combobox', { name: 'At each change in:' })).toHaveValue('1');
  await expect(dialog.getByRole('combobox', { name: 'Use function:' })).toHaveValue('9');
  await expect(dialog.getByRole('checkbox', { name: 'Amount' })).toBeChecked();

  // Verify checkboxes and labels sit on the same horizontal line (inline-flex, not stacked).
  await expect.poll(async () => {
    const metrics = await dialog.locator('.outline-check-row').evaluateAll(rows =>
      rows.map(row => {
        const input = row.querySelector('input')!.getBoundingClientRect();
        const span = row.querySelector('span')!.getBoundingClientRect();
        return {
          inline: span.left >= input.right,
          aligned: Math.abs((input.top + input.height / 2) - (span.top + span.height / 2)) < 6,
        };
      }));
    return metrics.length > 0 && metrics.every(m => m.inline && m.aligned);
  }).toBe(true);

  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('grid')).toBeFocused();

  await expect(page.getByRole('gridcell', { name: 'A4, East Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'B4, 25' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'A6, West Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'B6, 30' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'A7, Grand Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'B7, 55' })).toHaveCount(1);

  // Level 2 hides detail rows (2,3,5) and keeps East Total (4), West Total (6), Grand Total (7).
  const rowGutter = page.locator('.outline-gutter-row');
  await rowGutter.getByRole('button', { name: 'Row outline level 2' }).click();
  await expect(page.getByRole('gridcell', { name: /^A2,/ })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A4, East Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'A7, Grand Total' })).toHaveCount(1);

  // Remove All strips subtotal rows & outline.
  await go(page, 'A1');
  await page.getByRole('button', { name: 'Subtotal', exact: true }).click();
  await expect(dialog).toBeVisible();
  await dialog.getByRole('button', { name: 'Remove All', exact: true }).click();
  await expect(dialog).toBeHidden();
  await expect(page.locator('.worksheet-outline-frame')).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A4, West' })).toHaveCount(1);
});

test('Subtotal button disables inside an Excel Table and re-enables outside', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Region'], ['B1', 'Amount'],
    ['A2', 'East'], ['B2', '10'],
    ['A3', 'East'], ['B3', '15'],
    ['A4', 'West'], ['B4', '30'],
  ]);

  await extend(page, 'A1', 3, 1);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  await page.getByRole('dialog', { name: 'Create Table' }).getByRole('button', { name: 'OK', exact: true }).click();

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Subtotal', exact: true })).toBeDisabled();

  await go(page, 'D1');
  await expect(page.getByRole('button', { name: 'Subtotal', exact: true })).toBeEnabled();
});

test('Subtotal auto-selects contiguous group column and handles Sort warning and level-2 summary sort', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['E1', 'Order ID'], ['F1', 'Region'], ['G1', 'Revenue'],
    ['E2', 'SO-1'], ['F2', 'East'], ['G2', '100'],
    ['E3', 'SO-2'], ['F3', 'East'], ['G3', '200'],
    ['E4', 'SO-3'], ['F4', 'North'], ['G4', '300'],
    ['E5', 'SO-4'], ['F5', 'North'], ['G5', '400'],
  ]);
  await go(page, 'F2');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Subtotal', exact: true }).click();
  const dialog = page.locator('dialog.subtotal-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('combobox', { name: 'At each change in:' })).toHaveValue('6');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'F4, East Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'G8, 1000' })).toHaveCount(1);

  // Sorting an expanded subtotaled dataset shows Excel's SubtotalSortWarningDialog; Cancel keeps subtotals intact.
  await go(page, 'G2');
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const sortDialog = page.locator('dialog.sort-dialog');
  await expect(sortDialog).toBeVisible();
  await sortDialog.getByRole('button', { name: 'OK', exact: true }).click();
  const subSortWarning = page.locator('dialog.subtotal-sort-warning-dialog');
  await expect(subSortWarning).toBeVisible();
  await expect(subSortWarning).toContainText('This removes the subtotals and sorts again.');
  await subSortWarning.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(subSortWarning).toBeHidden();
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.getByRole('gridcell', { name: 'F4, East Total' })).toHaveCount(1);

  // Collapsing to level 2 and sorting reorders the subtotaled groups by their summary values (descending) without warning.
  await page.locator('.outline-gutter-row').getByRole('button', { name: 'Row outline level 2' }).click();
  await page.getByRole('button', { name: 'Z to A', exact: true }).click();
  await expect(subSortWarning).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'F4, North Total' })).toHaveCount(1);
  await expect(page.getByRole('gridcell', { name: 'G4, 700' })).toHaveCount(1);

  // Expanding and confirming the warning dialog removes subtotals and sorts detail rows.
  await page.locator('.outline-gutter-row').getByRole('button', { name: 'Row outline level 3' }).click();
  await go(page, 'G2');
  await page.getByRole('button', { name: 'Z to A', exact: true }).click();
  await expect(subSortWarning).toBeVisible();
  await subSortWarning.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(subSortWarning).toBeHidden();
  await expect(page.locator('.outline-gutter-row')).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'G2, 400' })).toHaveCount(1);
});
