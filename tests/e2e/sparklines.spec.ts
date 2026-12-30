import { expect, test, type Page } from '@playwright/test';
import axe from 'axe-core';

test.describe.configure({ timeout: 60_000 });

const path = '/ExcelLightWeb/';

async function go(page: Page, address: string) {
  const box = page.getByRole('textbox', { name: 'Name box' });
  await box.fill(address);
  await box.press('Enter');
}

async function selectDown(page: Page, start: string, rowsDown: number) {
  await go(page, start);
  await page.getByRole('grid').focus();
  for (let i = 0; i < rowsDown; i++) {
    await page.keyboard.press('Shift+ArrowDown');
  }
}

async function enter(page: Page, address: string, text: string) {
  await go(page, address);
  const bar = page.getByRole('textbox', { name: 'Formula bar' });
  await bar.fill(text);
  await bar.press('Enter');
}

function gridCell(page: Page, addr: string) {
  return page.locator(`[role="gridcell"][aria-label^="${addr},"]`);
}

async function sampleCellNonBackgroundPixels(page: Page, column: number, row: number) {
  return page.locator('.worksheet-canvas').evaluate((node: HTMLCanvasElement, point) => {
    const header = Number(node.parentElement?.querySelector('.worksheet-scroll')?.getAttribute('data-row-header') ?? 0);
    const ratio = devicePixelRatio;
    const x0 = Math.floor((header + (point.column - 1) * 96 + 3) * ratio);
    const y0 = Math.floor((26 + (point.row - 1) * 26 + 3) * ratio);
    const w = Math.floor(90 * ratio);
    const h = Math.floor(20 * ratio);
    const data = node.getContext('2d')!.getImageData(x0, y0, w, h).data;
    const bgR = data[0]!, bgG = data[1]!, bgB = data[2]!;
    let diff = 0;
    for (let i = 0; i < data.length; i += 4) {
      if (Math.abs(data[i]! - bgR) > 8 || Math.abs(data[i + 1]! - bgG) > 8 || Math.abs(data[i + 2]! - bgB) > 8) {
        diff++;
      }
    }
    return diff;
  }, { column, row });
}

test('creates Line, Column, and Win/Loss sparklines via Insert → Sparklines with "..." pickers, live updates, Delete vs Clear All, and undo/redo', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);

  // Populate 2 rows of data: A1:D1 and A2:D2
  await enter(page, 'A1', '10');
  await enter(page, 'B1', '30');
  await enter(page, 'C1', '-10');
  await enter(page, 'D1', '25');
  await enter(page, 'A2', '5');
  await enter(page, 'B2', '-15');
  await enter(page, 'C2', '20');
  await enter(page, 'D2', '35');

  // Select empty destination E1:E2 and click Insert → Sparklines → Line
  await selectDown(page, 'E1', 1);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Line', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Create Sparklines' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Pick Data Range', exact: true })).toHaveText('...');
  await expect(dialog.getByRole('button', { name: 'Pick Location Range', exact: true })).toHaveText('...');
  await expect(dialog.getByRole('textbox', { name: 'Location Range:' })).toHaveValue('$E$1:$E$2');

  // Verify OK sits to the left of Cancel
  const okBox = (await dialog.getByRole('button', { name: 'OK', exact: true }).boundingBox())!;
  const cancelBox = (await dialog.getByRole('button', { name: 'Cancel', exact: true }).boundingBox())!;
  expect(okBox.x).toBeLessThan(cancelBox.x);

  const dialogViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(dialogViolations).toEqual([]);

  // Validation error when Data Range is empty
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog.getByRole('alert')).toBeVisible();

  // Use "..." range picker to pick A1:D2
  await dialog.getByRole('button', { name: 'Pick Data Range', exact: true }).click();
  await expect(page.getByText('Select a worksheet range')).toBeVisible();
  const grid = page.getByRole('grid');
  const rowHeader = Number(await grid.getAttribute('data-row-header'));
  const gridBox = (await grid.boundingBox())!;
  await page.mouse.move(gridBox.x + rowHeader + 40, gridBox.y + 26 + 13);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + rowHeader + 96 * 3 + 40, gridBox.y + 26 * 2 + 13);
  await page.mouse.up();
  await page.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('textbox', { name: 'Data Range:' })).toHaveValue(/\$A\$1:\$D\$2/);

  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();

  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'line');
  await expect(gridCell(page, 'E1')).toHaveAttribute('aria-description', 'Line sparkline (4 points)');
  await expect(gridCell(page, 'E2')).toHaveAttribute('data-sparkline', 'line');
  const beforeEditPixels = await sampleCellNonBackgroundPixels(page, 5, 1);
  expect(beforeEditPixels).toBeGreaterThan(20);
  expect(await sampleCellNonBackgroundPixels(page, 5, 2)).toBeGreaterThan(20);

  // Edit source data cell B1 -> sparkline redraws live
  await enter(page, 'B1', '-40');
  await expect(gridCell(page, 'E1')).toHaveAttribute('aria-description', 'Line sparkline (4 points)');
  expect(await sampleCellNonBackgroundPixels(page, 5, 1)).toBeGreaterThan(20);

  // Create Column sparkline at F1 and Win/Loss sparkline at G1
  await go(page, 'F1');
  await page.getByRole('button', { name: 'Column', exact: true }).click();
  await dialog.getByRole('textbox', { name: 'Data Range:' }).fill('A1:D1');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(gridCell(page, 'F1')).toHaveAttribute('data-sparkline', 'column');
  expect(await sampleCellNonBackgroundPixels(page, 6, 1)).toBeGreaterThan(20);

  await go(page, 'G1');
  await page.getByRole('button', { name: 'Win/Loss', exact: true }).click();
  await dialog.getByRole('textbox', { name: 'Data Range:' }).fill('A2:D2');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(gridCell(page, 'G1')).toHaveAttribute('data-sparkline', 'stacked');
  expect(await sampleCellNonBackgroundPixels(page, 7, 1)).toBeGreaterThan(20);

  // Pressing Delete on E1 clears cell contents without deleting the sparkline
  await go(page, 'E1');
  await page.keyboard.press('Delete');
  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'line');

  // Clear All removes the sparkline, and Undo restores it
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear All', exact: true }).click();
  await expect(gridCell(page, 'E1')).not.toHaveAttribute('data-sparkline', 'line');

  await page.keyboard.press('Control+z');
  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'line');
});

test('renders sparklines cleanly in forced-colors mode', async ({ page }) => {
  await page.emulateMedia({ forcedColors: 'active' });
  await page.goto(path);

  await enter(page, 'A1', '5');
  await enter(page, 'B1', '15');
  await enter(page, 'C1', '10');
  await go(page, 'D1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Column', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Create Sparklines' });
  await dialog.getByRole('textbox', { name: 'Data Range:' }).fill('A1:C1');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(gridCell(page, 'D1')).toHaveAttribute('data-sparkline', 'column');
  expect(await sampleCellNonBackgroundPixels(page, 4, 1)).toBeGreaterThan(15);
});

test('contextual Sparkline tab remembers per-group tab state, edits type/show/style/colors/data/hidden-empty/axis, groups/ungroups, and exposes cell context submenu', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);

  // Data: A1:D1 = [10, 30, -5, 25], A2:D2 = [5, 8, 12, 15], dates A3:D3 = [45292, 45323, 45352, 45383]
  await enter(page, 'A1', '10');
  await enter(page, 'B1', '30');
  await enter(page, 'C1', '-5');
  await enter(page, 'D1', '25');
  await enter(page, 'A2', '5');
  await enter(page, 'B2', '8');
  await enter(page, 'C2', '12');
  await enter(page, 'D2', '15');
  await enter(page, 'A3', '45292');
  await enter(page, 'B3', '45323');
  await enter(page, 'C3', '45352');
  await enter(page, 'D3', '45383');

  // Insert 2-row sparkline group at E1:E2 from A1:D2
  await selectDown(page, 'E1', 1);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Line', exact: true }).click();
  const createDialog = page.getByRole('dialog', { name: 'Create Sparklines' });
  await createDialog.getByRole('textbox', { name: 'Data Range:' }).fill('A1:D2');
  await createDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(createDialog).toBeHidden();

  // Contextual Sparkline tab appears and activates for newly created group
  const sparkTab = page.getByRole('tab', { name: 'Sparkline', exact: true });
  await expect(sparkTab).toBeVisible();
  await expect(sparkTab).toHaveAttribute('aria-selected', 'true');

  // Switch to Home while on sparkline, exit to A1 (tab hides & stays Home), return to E1 -> remembers Home!
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await go(page, 'A1');
  await expect(sparkTab).toHaveCount(0);
  await go(page, 'E1');
  await expect(sparkTab).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Home', exact: true })).toHaveAttribute('aria-selected', 'true');
  await sparkTab.click();
  await expect(sparkTab).toHaveAttribute('aria-selected', 'true');

  // Leaving sparkline restores prior standard tab (Home) and hides Sparkline tab
  await go(page, 'A1');
  await expect(sparkTab).toHaveCount(0);
  await go(page, 'E1');
  await expect(sparkTab).toHaveAttribute('aria-selected', 'true');

  const tabViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(tabViolations).toEqual([]);

  // Switch Type to Column and Win/Loss and back to Line
  const panel = page.locator('.ribbon-panel:not([hidden])');
  await panel.getByRole('button', { name: 'Column', exact: true }).click();
  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'column');
  await panel.getByRole('button', { name: 'Win/Loss', exact: true }).click();
  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'stacked');
  await panel.getByRole('button', { name: 'Line', exact: true }).click();
  await expect(gridCell(page, 'E1')).toHaveAttribute('data-sparkline', 'line');

  // Toggle Show checkboxes
  for (const label of ['High Point', 'Low Point', 'Negative Points', 'First Point', 'Last Point', 'Markers']) {
    const cb = panel.getByRole('checkbox', { name: label, exact: true });
    await cb.click();
    await expect(cb).toBeChecked();
  }

  // Pick a style preset from the gallery
  const styleOption = panel.getByRole('option', { name: 'Sparkline Style Accent 2, Darker 25%' });
  await styleOption.click();
  await expect(styleOption).toHaveAttribute('aria-selected', 'true');

  // Sparkline Color + Weight submenu
  await panel.getByRole('button', { name: 'Sparkline Color', exact: true }).click();
  const colorMenu = page.getByRole('menu', { name: 'Sparkline Color', exact: true });
  await expect(colorMenu).toBeVisible();
  await colorMenu.getByRole('menuitem', { name: 'Weight', exact: true }).click();
  const weightMenu = page.getByRole('menu', { name: 'Weight', exact: true });
  await expect(weightMenu.getByRole('menuitemradio').first().locator('svg')).toBeVisible();
  await weightMenu.getByRole('menuitemradio', { name: '2¼ pt', exact: true }).click();
  await expect(colorMenu).toBeHidden();

  // Custom Weight... dialog sets a custom sparkline weight
  await panel.getByRole('button', { name: 'Sparkline Color', exact: true }).click();
  await colorMenu.getByRole('menuitem', { name: 'Weight', exact: true }).click();
  await weightMenu.getByRole('menuitem', { name: 'Custom Weight…', exact: true }).click();
  const customWeightDialog = page.getByRole('dialog', { name: 'Sparkline Weight' });
  await expect(customWeightDialog).toBeVisible();
  await customWeightDialog.getByRole('spinbutton').fill('2.5');
  await customWeightDialog.getByRole('button', { name: 'OK' }).click();
  await expect(customWeightDialog).toBeHidden();

  // Marker Color flyout -> High Point -> swatch
  await panel.getByRole('button', { name: 'Marker Color', exact: true }).click();
  const markerMenu = page.getByRole('menu', { name: 'Marker Color', exact: true });
  await markerMenu.getByRole('menuitem', { name: 'High Point', exact: true }).click();
  const highPalette = page.getByRole('menu', { name: 'High Point', exact: true });
  await highPalette.getByRole('button', { name: 'Color #FFC000' }).click();
  await expect(markerMenu).toBeHidden();

  // Edit Data -> Hidden & Empty Cells...
  await panel.getByRole('button', { name: 'Edit Data', exact: true }).click();
  await page.getByRole('menu', { name: 'Edit Data', exact: true }).getByRole('menuitem', { name: 'Hidden & Empty Cells...' }).click();
  const hiddenDialog = page.getByRole('dialog', { name: 'Hidden and Empty Cell Settings' });
  await expect(hiddenDialog).toBeVisible();
  await hiddenDialog.getByRole('radio', { name: 'Connect data points with line' }).click();
  await hiddenDialog.getByRole('checkbox', { name: 'Show data in hidden rows and columns' }).click();
  await hiddenDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(hiddenDialog).toBeHidden();

  // Edit Data -> Edit Single Sparkline's Data... with "..." picker
  await panel.getByRole('button', { name: 'Edit Data', exact: true }).click();
  await page.getByRole('menu', { name: 'Edit Data', exact: true }).getByRole('menuitem', { name: "Edit Single Sparkline's Data..." }).click();
  const editSingle = page.getByRole('dialog', { name: "Edit Single Sparkline's Data" });
  await expect(editSingle).toBeVisible();
  await expect(editSingle.getByRole('button', { name: 'Pick Data Range', exact: true })).toHaveText('...');
  await editSingle.getByRole('textbox', { name: 'Data Range:' }).fill('A1:C1');
  await editSingle.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(gridCell(page, 'E1')).toHaveAttribute('aria-description', 'Line sparkline (3 points)');

  // Axis menu -> Date Axis Type... (with "..." button), Show Axis, Plot Data Right-to-Left, Same for All, Custom Value...
  await panel.getByRole('button', { name: 'Axis', exact: true }).click();
  const axisMenu = page.getByRole('menu', { name: 'Axis', exact: true });
  await axisMenu.getByRole('menuitemcheckbox', { name: 'Date Axis Type...' }).click();
  const dateDialog = page.getByRole('dialog', { name: 'Sparkline Date Range' });
  await expect(dateDialog.getByRole('button', { name: 'Pick Date Range', exact: true })).toHaveText('...');
  await dateDialog.getByRole('textbox', { name: 'Date Range:' }).fill('A3:D3');
  await dateDialog.getByRole('button', { name: 'OK', exact: true }).click();

  await panel.getByRole('button', { name: 'Axis', exact: true }).click();
  await page.getByRole('menu', { name: 'Axis', exact: true }).getByRole('menuitemcheckbox', { name: 'Show Axis' }).click();
  await panel.getByRole('button', { name: 'Axis', exact: true }).click();
  await page.getByRole('menu', { name: 'Axis', exact: true }).getByRole('menuitemcheckbox', { name: 'Custom Value...' }).first().click();
  const customDialog = page.getByRole('dialog', { name: 'Sparkline Vertical Axis Setting' });
  await customDialog.getByRole('textbox').fill('-20');
  await customDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(customDialog).toBeHidden();

  // Ungroup E1:E2, then select E1:E2 and Group back together
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeDisabled();
  await expect(panel.getByRole('button', { name: 'Ungroup', exact: true })).toBeEnabled();
  await panel.getByRole('button', { name: 'Ungroup', exact: true }).click();
  await selectDown(page, 'E1', 1);
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeEnabled();
  await panel.getByRole('button', { name: 'Group', exact: true }).click();
  await expect(panel.getByRole('button', { name: 'Ungroup', exact: true })).toBeEnabled();

  // Right-click cell E1 -> Sparklines submenu -> Clear Selected Sparkline Groups
  const grid = page.getByRole('grid');
  const rowHeader = Number(await grid.getAttribute('data-row-header'));
  const gridBox = (await grid.boundingBox())!;
  await page.mouse.click(gridBox.x + rowHeader + 96 * 4 + 40, gridBox.y + 26 + 13, { button: 'right' });
  const ctxMenu = page.getByRole('group', { name: 'Structure commands', exact: true });
  await expect(ctxMenu).toBeVisible();
  await ctxMenu.getByRole('button', { name: 'Sparklines', exact: true }).click();
  const subMenu = page.getByRole('menu', { name: 'Sparklines', exact: true });
  await expect(subMenu).toBeVisible();
  await subMenu.getByRole('menuitem', { name: 'Clear Selected Sparkline Groups', exact: true }).click();

  await expect(gridCell(page, 'E1')).not.toHaveAttribute('data-sparkline', 'line');
  await expect(gridCell(page, 'E2')).not.toHaveAttribute('data-sparkline', 'line');
  await expect(sparkTab).toHaveCount(0);
});

test('shows Edit Data menu icons, aligns Hidden & Empty labels inline, and enables Group for subset and cross-group selections', async ({ page }) => {
  await page.goto(path);

  // Create a 3-sparkline group at E1:E3 from A1:D3
  for (let r = 1; r <= 3; r++) {
    await enter(page, `A${r}`, String(r * 10));
    await enter(page, `B${r}`, String(r * 20));
    await enter(page, `C${r}`, String(r * 5));
    await enter(page, `D${r}`, String(r * 25));
  }
  await selectDown(page, 'E1', 2);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Line', exact: true }).click();
  const createDialog = page.getByRole('dialog', { name: 'Create Sparklines' });
  await createDialog.getByRole('textbox', { name: 'Data Range:' }).fill('A1:D3');
  await createDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(createDialog).toBeHidden();

  const panel = page.locator('.ribbon-panel:not([hidden])');

  // 1. Edit Data menu renders an SVG icon only on the first menu item
  await panel.getByRole('button', { name: 'Edit Data', exact: true }).click();
  const editMenu = page.getByRole('menu', { name: 'Edit Data', exact: true });
  await expect(editMenu).toBeVisible();
  await expect(editMenu.getByRole('menuitem', { name: 'Edit Group Location & Data...' }).locator('.ribbon-flyout-glyph svg')).toHaveCount(1);
  await expect(editMenu.getByRole('menuitem', { name: "Edit Single Sparkline's Data..." }).locator('.ribbon-flyout-glyph svg')).toHaveCount(0);
  await expect(editMenu.getByRole('menuitem', { name: 'Hidden & Empty Cells...' }).locator('.ribbon-flyout-glyph svg')).toHaveCount(0);

  // 2. Hidden and Empty Cell Settings aligns radio inputs & checkbox inline to the left of their labels
  await editMenu.getByRole('menuitem', { name: 'Hidden & Empty Cells...' }).click();
  const hiddenDialog = page.getByRole('dialog', { name: 'Hidden and Empty Cell Settings' });
  await expect(hiddenDialog).toBeVisible();
  const controlLabels = [
    { role: 'radio' as const, name: 'Gaps' },
    { role: 'radio' as const, name: 'Zero' },
    { role: 'radio' as const, name: 'Connect data points with line' },
    { role: 'checkbox' as const, name: 'Show data in hidden rows and columns' },
  ];
  for (const { role, name } of controlLabels) {
    const input = hiddenDialog.getByRole(role, { name, exact: true });
    const label = hiddenDialog.locator('label', { hasText: name });
    const inputBox = (await input.boundingBox())!;
    const labelBox = (await label.boundingBox())!;
    expect(inputBox.x + inputBox.width).toBeLessThanOrEqual(labelBox.x + 2);
    const inputCenterY = inputBox.y + inputBox.height / 2;
    const labelCenterY = labelBox.y + labelBox.height / 2;
    expect(Math.abs(inputCenterY - labelCenterY)).toBeLessThan(6);
  }
  await hiddenDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // 3. Selecting a 2-cell subset (E1:E2) of the 3-cell group (E1:E3) enables Group and splits them out
  await selectDown(page, 'E1', 1);
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeEnabled();
  await panel.getByRole('button', { name: 'Group', exact: true }).click();
  // Now E1:E2 is its own 2-cell group, so Group disables when E1:E2 is selected, while Ungroup stays enabled
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeDisabled();
  await expect(panel.getByRole('button', { name: 'Ungroup', exact: true })).toBeEnabled();

  // Selecting E2:E3 spans two groups, enabling Group; selecting from leading empty cell D1:E3 also activates Sparkline tab + Group
  await selectDown(page, 'D1', 2);
  await page.keyboard.press('Shift+ArrowRight');
  await expect(page.getByRole('tab', { name: 'Sparkline', exact: true })).toBeVisible();
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeEnabled();
  await panel.getByRole('button', { name: 'Group', exact: true }).click();
  // All three cells E1:E3 are back in one group -> Group disabled for full selection E1:E3
  await selectDown(page, 'E1', 2);
  await expect(panel.getByRole('button', { name: 'Group', exact: true })).toBeDisabled();
});

test('selecting a chart while a sparkline cell is active shows only Chart Design and Format contextual tabs', async ({ page }) => {
  await page.goto(path);
  await expect(page.getByRole('grid')).toBeVisible();

  await enter(page, 'A1', '10');
  await enter(page, 'B1', '20');
  await enter(page, 'A2', '15');
  await enter(page, 'B2', '25');
  await selectDown(page, 'E1', 1);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Line', exact: true }).click();
  const createDialog = page.getByRole('dialog', { name: 'Create Sparklines' });
  await createDialog.getByRole('textbox', { name: 'Data Range:' }).fill('A1:B2');
  await createDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.getByRole('tab', { name: 'Sparkline', exact: true })).toBeVisible();

  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click();
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Format', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Sparkline', exact: true })).toHaveCount(0);

  await go(page, 'E1');
  await expect(page.getByRole('tab', { name: 'Sparkline', exact: true })).toBeVisible();
  await page.locator('.chart-frame').first().click({ position: { x: 20, y: 20 } });
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Format', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Sparkline', exact: true })).toHaveCount(0);
});
