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

async function openConditionalFormatting(page: Page) {
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Conditional Formatting', exact: true }).click();
  const menu = page.getByRole('menu', { name: 'Conditional Formatting', exact: true });
  await expect(menu).toBeVisible();
  return menu;
}

function sampleCellPixel(page: Page, column: number, row: number, offsetX = 12, offsetY = 12) {
  return page.locator('.worksheet-canvas').evaluate((node: HTMLCanvasElement, point) => {
    const header = Number(node.parentElement?.querySelector('.worksheet-scroll')?.getAttribute('data-row-header') ?? 0);
    const ratio = devicePixelRatio;
    const sampleX = header + (point.column - 1) * 96 + point.offsetX;
    const sampleY = 26 + (point.row - 1) * 26 + point.offsetY;
    return Array.from(node.getContext('2d')!.getImageData(
      Math.floor((sampleX + 0.5) * ratio),
      Math.floor((sampleY + 0.5) * ratio),
      1,
      1,
    ).data);
  }, { column, row, offsetX, offsetY });
}

function gridCell(page: Page, addr: string) {
  return page.locator(`[role="gridcell"][aria-label^="${addr},"]`);
}

test('applies Greater Than quick rule with "..." range picker, live preview, canvas fill, clear, and undo/redo', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);

  await enter(page, 'A1', '-50');
  await enter(page, 'A2', '0');
  await enter(page, 'A3', '50');
  await enter(page, 'A4', '100');
  await enter(page, 'B1', '40');

  await selectDown(page, 'A1', 3);
  const menu = await openConditionalFormatting(page);

  const menuViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(menuViolations).toEqual([]);

  await menu.getByRole('menuitem', { name: 'Highlight Cells Rules', exact: true }).click();
  const sub = page.getByRole('menu', { name: 'Highlight Cells Rules', exact: true });
  await sub.getByRole('menuitem', { name: 'Greater Than...', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Greater Than' });
  await expect(dialog).toBeVisible();
  const pickBtn = dialog.getByRole('button', { name: 'Select range from worksheet', exact: true });
  await expect(pickBtn).toHaveText('...');

  const dialogViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(dialogViolations).toEqual([]);

  // Use "..." range picker to select B1 as threshold
  await pickBtn.click();
  await expect(page.getByText('Select a worksheet range')).toBeVisible();
  const grid = page.getByRole('grid');
  const rowHeader = Number(await grid.getAttribute('data-row-header'));
  await grid.click({ position: { x: rowHeader + 96 + 40, y: 26 + 13 } });
  await page.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('textbox', { name: 'Threshold value' })).toHaveValue(/\$B\$1/);

  // Live preview marks A3 & A4 (50 > 40, 100 > 40) before OK
  await expect(gridCell(page, 'A3')).toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A4')).toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A1')).not.toHaveAttribute('data-cf', 'true');

  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toHaveCount(0);

  // Move selection away so selection tint doesn't alter A3/A4 fill check
  await go(page, 'C1');
  await expect(gridCell(page, 'A3')).toHaveAttribute('aria-description', /Conditional fill #FFC7CE/);
  const a3Pixel = await sampleCellPixel(page, 1, 3, 8, 8);
  expect(a3Pixel[0]).toBeGreaterThan(240);
  expect(a3Pixel[1]).toBeGreaterThan(185);
  expect(a3Pixel[2]).toBeGreaterThan(195);

  // Clear from selected cells (A3 only)
  await go(page, 'A3');
  const clearMenu = await openConditionalFormatting(page);
  await clearMenu.getByRole('menuitem', { name: 'Clear Rules', exact: true }).click();
  await page.getByRole('menu', { name: 'Clear Rules', exact: true })
    .getByRole('menuitem', { name: 'Clear Rules from Selected Cells', exact: true }).click();
  await expect(gridCell(page, 'A3')).not.toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A4')).toHaveAttribute('data-cf', 'true');

  // Undo restores A3 rule; Redo removes it again
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(gridCell(page, 'A3')).toHaveAttribute('data-cf', 'true');
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(gridCell(page, 'A3')).not.toHaveAttribute('data-cf', 'true');
});

test('applies Data Bars, Color Scales, and Icon Sets from ribbon galleries, manages rules, and renders in forced-colors', async ({ page }) => {
  await page.goto(path);

  await enter(page, 'A1', '-50');
  await enter(page, 'A2', '0');
  await enter(page, 'A3', '50');
  await enter(page, 'A4', '100');

  // Apply Data Bar
  await selectDown(page, 'A1', 3);
  let menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Data Bars', exact: true }).click();
  await page.getByRole('menu', { name: 'Data Bars', exact: true })
    .getByRole('menuitem', { name: 'Blue Data Bar (Gradient Fill)', exact: true }).click();
  await go(page, 'C1');
  await expect(gridCell(page, 'A1')).toHaveAttribute('aria-description', /Data bar 100%/);
  await expect(gridCell(page, 'A4')).toHaveAttribute('aria-description', /Data bar 100%/);

  // Verify positive blue bar in A4 and negative red bar in A1
  const a4Bar = await sampleCellPixel(page, 1, 4, 42, 13);
  expect(a4Bar[2]!).toBeGreaterThan(a4Bar[0]!);
  const a1Bar = await sampleCellPixel(page, 1, 1, 8, 13);
  expect(a1Bar[0]!).toBeGreaterThan(a1Bar[2]!);

  // Apply Icon Set
  await selectDown(page, 'A1', 3);
  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Icon Sets', exact: true }).click();
  await page.getByRole('menu', { name: 'Icon Sets', exact: true })
    .getByRole('menuitem', { name: '3 Arrows (Colored)' }).click();
  await go(page, 'C1');
  await expect(gridCell(page, 'A1')).toHaveAttribute('aria-description', /Icon 3Arrows 1\/3/);
  await expect(gridCell(page, 'A4')).toHaveAttribute('aria-description', /Icon 3Arrows 3\/3/);

  // Forced-colors mode renders cleanly without throwing and keeps data-cf attributes
  await page.emulateMedia({ forcedColors: 'active' });
  await expect(gridCell(page, 'A4')).toHaveAttribute('data-cf', 'true');
  await page.emulateMedia({ forcedColors: 'none' });

  // Manage Rules dialog deletes one rule via This Worksheet scope, Clear Entire Sheet removes all
  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Manage Rules...', exact: true }).click();
  const mgr = page.getByRole('dialog', { name: 'Conditional Formatting Rules Manager' });
  await mgr.getByRole('combobox', { name: 'Show formatting rules for' }).selectOption({ label: 'This Worksheet' });
  await expect(mgr.locator('tbody tr')).toHaveCount(2);
  await mgr.locator('tbody tr').first().click();
  await mgr.getByRole('button', { name: 'Delete Rule', exact: true }).click();
  await expect(mgr.locator('tbody tr')).toHaveCount(1);
  await mgr.getByRole('button', { name: 'OK', exact: true }).click();

  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Clear Rules', exact: true }).click();
  await page.getByRole('menu', { name: 'Clear Rules', exact: true })
    .getByRole('menuitem', { name: 'Clear Rules from Entire Sheet', exact: true }).click();
  await expect(gridCell(page, 'A1')).not.toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A4')).not.toHaveAttribute('data-cf', 'true');
});

test('aligns quick dialog controls to 28px, supports Custom Format... via Format Cells, and matches formatted Equal To values', async ({ page }) => {
  await page.goto(path);

  await enter(page, 'A1', '2368');
  await enter(page, 'A2', '843');
  await enter(page, 'A3', '4772');

  // Check Greater Than dialog uniform 28px control heights and Custom Format... workflow
  await selectDown(page, 'A1', 2);
  let menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Highlight Cells Rules', exact: true }).click();
  await page.getByRole('menu', { name: 'Highlight Cells Rules', exact: true })
    .getByRole('menuitem', { name: 'Greater Than...', exact: true }).click();

  const greaterDialog = page.getByRole('dialog', { name: 'Greater Than' });
  await expect(greaterDialog).toBeVisible();
  const [inputBox, pickBox, selectBox] = await Promise.all([
    greaterDialog.getByRole('textbox', { name: 'Threshold value' }).boundingBox(),
    greaterDialog.getByRole('button', { name: 'Select range from worksheet', exact: true }).boundingBox(),
    greaterDialog.getByRole('combobox', { name: 'Format style' }).boundingBox(),
  ]);
  expect(Math.abs(inputBox!.height - 28)).toBeLessThanOrEqual(1);
  expect(Math.abs(pickBox!.height - 28)).toBeLessThanOrEqual(1);
  expect(Math.abs(selectBox!.height - 28)).toBeLessThanOrEqual(1);

  // Select Custom Format... and verify Font is default tab with Font family/size disabled & empty
  await greaterDialog.getByRole('combobox', { name: 'Format style' }).selectOption('custom');
  const formatDialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(formatDialog).toBeVisible();
  await expect(formatDialog.getByRole('tablist').getByRole('tab')).toHaveText(['Number', 'Font', 'Border', 'Fill']);
  await expect(formatDialog.getByRole('tab', { name: 'Font', exact: true })).toHaveAttribute('aria-selected', 'true');
  const fontFamilyInput = formatDialog.getByRole('textbox', { name: 'Font family' });
  const fontSizeInput = formatDialog.getByRole('textbox', { name: 'Font size' });
  await expect(fontFamilyInput).toBeDisabled();
  await expect(fontFamilyInput).toHaveValue('');
  await expect(formatDialog.getByRole('listbox', { name: 'Font catalog' })).toBeDisabled();
  await expect(fontSizeInput).toBeDisabled();
  await expect(fontSizeInput).toHaveValue('');
  await expect(formatDialog.getByRole('listbox', { name: 'Font sizes' })).toBeDisabled();
  await formatDialog.getByRole('tab', { name: 'Fill', exact: true }).click();
  await formatDialog.getByRole('group', { name: 'Background Color' }).getByRole('button', { name: 'Color #00B050' }).first().click();
  await formatDialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(greaterDialog).toBeVisible();
  await expect(greaterDialog.getByRole('combobox', { name: 'Format style' })).toHaveValue('custom');
  await greaterDialog.getByRole('textbox', { name: 'Threshold value' }).fill('1,000');
  await expect(gridCell(page, 'A1')).toHaveAttribute('aria-description', /Conditional fill #00B050/);
  await expect(gridCell(page, 'A2')).not.toHaveAttribute('data-cf', 'true');
  await greaterDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Check Between dialog alignment (both range inputs and "and" aligned on the same row)
  await selectDown(page, 'A1', 2);
  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Highlight Cells Rules', exact: true }).click();
  await page.getByRole('menu', { name: 'Highlight Cells Rules', exact: true })
    .getByRole('menuitem', { name: 'Between...', exact: true }).click();

  const betweenDialog = page.getByRole('dialog', { name: 'Between' });
  await expect(betweenDialog).toBeVisible();
  const minInput = betweenDialog.getByRole('textbox', { name: 'Minimum value' });
  const maxInput = betweenDialog.getByRole('textbox', { name: 'Maximum value' });
  const [minBox, maxBox] = await Promise.all([minInput.boundingBox(), maxInput.boundingBox()]);
  const pickBoxes = await betweenDialog.getByRole('button', { name: 'Select range from worksheet', exact: true })
    .evaluateAll(nodes => nodes.map(n => n.getBoundingClientRect()));
  expect(Math.abs(minBox!.y - maxBox!.y)).toBeLessThanOrEqual(2);
  expect(Math.abs(pickBoxes[0]!.y - pickBoxes[1]!.y)).toBeLessThanOrEqual(2);
  expect(Math.abs(minBox!.height - 28)).toBeLessThanOrEqual(1);
  expect(Math.abs(maxBox!.height - 28)).toBeLessThanOrEqual(1);
  await betweenDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Check Equal To matches formatted number "2,368" against numeric cell 2368
  await selectDown(page, 'A1', 2);
  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Highlight Cells Rules', exact: true }).click();
  await page.getByRole('menu', { name: 'Highlight Cells Rules', exact: true })
    .getByRole('menuitem', { name: 'Equal To...', exact: true }).click();

  const equalDialog = page.getByRole('dialog', { name: 'Equal To' });
  await equalDialog.getByRole('textbox', { name: 'Threshold value' }).fill('2,368');
  await expect(gridCell(page, 'A1')).toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A2')).not.toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A3')).not.toHaveAttribute('data-cf', 'true');
  await equalDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'C1');
  await expect(gridCell(page, 'A1')).toHaveAttribute('aria-description', /Conditional fill #FFC7CE/);
});

test('creates formula rules with New Rule... and manages, reorders, duplicates, and edits rules in Manage Rules... with axe checks', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);

  await enter(page, 'A1', '50');
  await enter(page, 'A2', '150');
  await enter(page, 'A3', '250');

  // 1. Create a formula rule via New Rule... + Format...
  await selectDown(page, 'A1', 2);
  let menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'New Rule...', exact: true }).click();

  const newRuleDialog = page.getByRole('dialog', { name: 'New Formatting Rule' });
  await expect(newRuleDialog).toBeVisible();

  // Select a Rule Type listbox shows all 6 rule types without scrollbars
  const listMetrics = await newRuleDialog.locator('.cf-rule-type-list').evaluate(el => ({
    scrollHeight: el.scrollHeight,
    clientHeight: el.clientHeight,
  }));
  expect(listMetrics.scrollHeight).toBeLessThanOrEqual(listMetrics.clientHeight + 1);

  const newRuleViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(newRuleViolations).toEqual([]);

  // Check Data Bar options & inline Negative Value and Axis Settings
  await newRuleDialog.getByRole('combobox', { name: 'Format Style' }).selectOption('dataBar');
  await expect(newRuleDialog.getByRole('checkbox', { name: 'Show Bar Only' })).toBeVisible();
  await expect(newRuleDialog.getByRole('combobox', { name: 'Bar Fill' })).toBeVisible();
  await expect(newRuleDialog.getByRole('combobox', { name: 'Bar Border' })).toBeVisible();
  await expect(newRuleDialog.getByRole('combobox', { name: 'Bar Direction' })).toBeVisible();
  await expect(newRuleDialog.getByRole('radio', { name: 'Apply same fill color as positive bar' })).toBeVisible();
  await expect(newRuleDialog.getByRole('radio', { name: 'Cell midpoint' })).toBeVisible();
  const axisColorBtn = newRuleDialog.getByRole('button', { name: 'Axis Color', exact: true });
  await expect(axisColorBtn).toBeEnabled();
  await newRuleDialog.getByRole('radio', { name: /None/ }).check();
  await expect(axisColorBtn).toBeDisabled();

  // Check Icon Sets visual Icon Style dropdown, Reverse Icon Order button, and top-down rows
  await newRuleDialog.getByRole('combobox', { name: 'Format Style' }).selectOption('iconSet');
  await expect(newRuleDialog.getByRole('button', { name: 'Reverse Icon Order', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await expect(newRuleDialog.getByText('when value is')).toBeVisible();
  await expect(newRuleDialog.getByText('when < 67 and')).toBeVisible();
  await expect(newRuleDialog.getByText('when < 33')).toBeVisible();
  await expect(newRuleDialog.getByRole('textbox', { name: 'Threshold 1 Value' })).toHaveValue('67');
  await expect(newRuleDialog.getByRole('textbox', { name: 'Threshold 2 Value' })).toHaveValue('33');
  await newRuleDialog.getByRole('button', { name: 'Icon Style', exact: true }).click();
  const iconListbox = newRuleDialog.getByRole('listbox', { name: 'Icon Style options' });
  await expect(iconListbox).toBeVisible();
  const iconPickerViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(iconPickerViolations).toEqual([]);
  await iconListbox.getByRole('option', { name: '3 Flags' }).click();
  await expect(iconListbox).toHaveCount(0);

  await newRuleDialog.getByRole('option', { name: 'Use a formula to determine which cells to format' }).click();
  await newRuleDialog.getByRole('textbox', { name: 'Formula condition' }).fill('=A1>100');
  await newRuleDialog.getByRole('button', { name: 'Format...', exact: true }).click();

  const formatDialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(formatDialog.getByRole('tab', { name: 'Font', exact: true })).toHaveAttribute('aria-selected', 'true');
  await formatDialog.getByRole('tab', { name: 'Fill', exact: true }).click();
  await formatDialog.getByRole('group', { name: 'Background Color' }).getByRole('button', { name: 'Color #00B050' }).first().click();
  await formatDialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(newRuleDialog.getByLabel('Rule format preview')).toHaveText('AaBbCcYyZz');
  await newRuleDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'C1');
  await expect(gridCell(page, 'A1')).not.toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A2')).toHaveAttribute('aria-description', /Conditional fill #00B050/);
  await expect(gridCell(page, 'A3')).toHaveAttribute('aria-description', /Conditional fill #00B050/);

  // 2. Manage Rules...: Current Selection vs This Worksheet, New Rule, Duplicate, Edit, Move Down, Stop If True, Applies to, Apply, OK, single Undo/Redo
  menu = await openConditionalFormatting(page);
  await menu.getByRole('menuitem', { name: 'Manage Rules...', exact: true }).click();
  const mgr = page.getByRole('dialog', { name: 'Conditional Formatting Rules Manager' });
  await expect(mgr).toBeVisible();
  // At C1, Current Selection shows 0 rules; switching to This Worksheet shows our 1 rule
  await expect(mgr.locator('tbody tr')).toHaveCount(0);
  await mgr.getByRole('combobox', { name: 'Show formatting rules for' }).selectOption({ label: 'This Worksheet' });
  await expect(mgr.locator('tbody tr')).toHaveCount(1);

  const mgrViolations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(mgrViolations).toEqual([]);

  // Add a 2-Color Scale rule inside Manage Rules...
  await mgr.getByRole('button', { name: 'New Rule...', exact: true }).click();
  const mgrNewRule = page.getByRole('dialog', { name: 'New Formatting Rule' });
  await mgrNewRule.getByRole('option', { name: 'Format all cells based on their values' }).click();
  await mgrNewRule.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(mgr.locator('tbody tr')).toHaveCount(2);

  // Move 2-Color Scale down (behind formula rule), toggle Stop If True on formula rule, edit Applies to on scale rule, duplicate, delete
  await mgr.getByRole('button', { name: 'Move Down', exact: true }).click();
  await expect(mgr.locator('tbody tr').nth(0)).toContainText('Formula: =A1>100');
  await expect(mgr.locator('tbody tr').nth(1)).toContainText('2-Color Scale');

  await mgr.locator('tbody tr').nth(0).getByRole('checkbox').check();
  await mgr.locator('tbody tr').nth(1).click();
  await mgr.getByRole('button', { name: 'Duplicate Rule', exact: true }).click();
  await expect(mgr.locator('tbody tr')).toHaveCount(3);
  await mgr.getByRole('button', { name: 'Delete Rule', exact: true }).click();
  await expect(mgr.locator('tbody tr')).toHaveCount(2);

  // Edit 2-Color Scale Applies to range -> =$A$1:$A$3, verify "..." range picker visually highlights A1:A3, and Edit Rule... -> 3-Color Scale
  const scaleApplies = mgr.locator('tbody tr').nth(1).locator('input[type="text"]');
  await scaleApplies.fill('=$A$1:$A$3');
  await scaleApplies.blur();
  await mgr.locator('tbody tr').nth(1).getByRole('button', { name: /Pick Applies to range/ }).click();
  await expect(page.getByText('Select a worksheet range')).toBeVisible();
  await expect(gridCell(page, 'A1')).toHaveAttribute('aria-selected', 'true');
  await expect(gridCell(page, 'A3')).toHaveAttribute('aria-selected', 'true');
  await expect(gridCell(page, 'C1')).not.toHaveAttribute('aria-selected', 'true');
  await page.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(mgr).toBeVisible();
  await expect(gridCell(page, 'C1')).toHaveAttribute('aria-selected', 'true');

  await mgr.getByRole('button', { name: 'Edit Rule...', exact: true }).click();
  const editDialog = page.getByRole('dialog', { name: 'Edit Formatting Rule' });
  await editDialog.getByRole('combobox', { name: 'Format Style' }).selectOption('3color');
  await editDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(mgr.locator('tbody tr').nth(1)).toContainText('3-Color Scale');

  // Apply commits while keeping dialog open and disables Apply until changed again; OK closes cleanly
  const applyBtn = mgr.getByRole('button', { name: 'Apply', exact: true });
  await expect(applyBtn).toBeEnabled();
  await applyBtn.click();
  await expect(applyBtn).toBeDisabled();
  await mgr.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(mgr).toHaveCount(0);

  // A1 gets 3-Color Scale minimum fill; A2/A3 keep Formula green fill because Formula is priority 1 with Stop If True
  await expect(gridCell(page, 'A1')).toHaveAttribute('data-cf', 'true');
  await expect(gridCell(page, 'A2')).toHaveAttribute('aria-description', /Conditional fill #00B050/);

  // Single Undo reverts entire Manage Rules Apply batch in one step
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(gridCell(page, 'A1')).not.toHaveAttribute('data-cf', 'true');
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(gridCell(page, 'A1')).toHaveAttribute('data-cf', 'true');
});
