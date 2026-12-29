import { expect, test, type Page } from '@playwright/test';
import axe from 'axe-core';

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

async function seedSalesData(page: Page) {
  const rows: readonly (readonly [string, string])[] = [
    ['A1', 'Region'], ['B1', 'Product'], ['C1', 'Sales'],
    ['A2', 'North'], ['B2', 'Widget'], ['C2', '100'],
    ['A3', 'South'], ['B3', 'Gadget'], ['C3', '200'],
    ['A4', 'North'], ['B4', 'Gadget'], ['C4', '150'],
    ['A5', 'South'], ['B5', 'Widget'], ['C5', '50'],
  ];
  for (const [cell, val] of rows) {
    await go(page, cell, val);
  }
}

async function openCreatePivotDialog(page: Page) {
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'PivotTable', exact: true }).click();
  await page.getByRole('menuitem', { name: 'From Table/Range', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'PivotTable from table or range' });
  await expect(dialog).toBeVisible();
  return dialog;
}

test('creates, configures, formats and places PivotTables via Ribbon, Dialog and Fields Pane', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await expect(createDialog.getByLabel('Table/Range:')).toHaveValue(/Sheet1'?!\$A\$1:\$C\$5/u);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await expect(pane).toBeVisible();

  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  await expect(page.getByRole('gridcell', { name: 'E1, Row Labels' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F1, Sum of Sales' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E2, North' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F2, 250' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E3, South' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F3, 250' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E4, Grand Total' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F4, 500' })).toBeAttached();

  // Move Product to Column Labels via chip action menu.
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('button', { name: 'Product options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Column Labels' }).click();

  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F2, Gadget' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'G2, Widget' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'H2, Grand Total' })).toBeAttached();

  // Open Value Field Settings and verify aggregation + Show Values As + Number Format via single-tab Format Cells.
  await pane.getByRole('button', { name: 'Sum of Sales options' }).click();
  await pane.getByRole('menuitem', { name: 'Value Field Settings...' }).click();
  const settingsDialog = page.getByRole('dialog', { name: 'Value Field Settings' });
  await expect(settingsDialog).toBeVisible();
  await settingsDialog.getByRole('option', { name: 'Average' }).click();
  await settingsDialog.getByRole('tab', { name: 'Show Values As' }).click();
  await settingsDialog.getByLabel('Show values as').selectOption('percentOfColumnTotal');
  await settingsDialog.getByRole('button', { name: 'Number Format' }).click();
  const formatDialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(formatDialog).toBeVisible();
  await expect(formatDialog.getByRole('tab')).toHaveCount(1);
  await expect(formatDialog.getByRole('tab', { name: 'Number' })).toBeVisible();
  await formatDialog.getByLabel('Category').selectOption('Percentage');
  await formatDialog.getByRole('button', { name: 'OK' }).click();
  await expect(formatDialog).toBeHidden();
  await settingsDialog.getByRole('button', { name: 'OK' }).click();

  await expect(page.getByRole('gridcell', { name: 'H5, 100.00%' })).toBeAttached();

  // Defer Layout Update holds grid refresh until Update is clicked.
  await pane.getByRole('checkbox', { name: 'Defer Layout Update' }).check();
  await pane.getByRole('checkbox', { name: 'Product' }).uncheck();
  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toBeAttached();
  await pane.getByRole('button', { name: 'Update' }).click();
  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toHaveCount(0);

  // Axe accessibility check while PivotTable Fields pane is active.
  const violations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(violations).toEqual([]);

  // Close and auto-reopen when leaving and returning to the PivotTable.
  await pane.getByRole('button', { name: 'Close PivotTable Fields' }).click();
  await expect(pane).toBeHidden();
  await go(page, 'A1');
  await expect(pane).toBeHidden();
  await go(page, 'E1');
  await expect(pane).toBeVisible();

  // Creating another PivotTable on a New Worksheet activates the new sheet and opens the pane.
  await go(page, 'A1');
  const secondDialog = await openCreatePivotDialog(page);
  await expect(secondDialog.getByRole('radio', { name: 'New Worksheet' })).toBeChecked();
  await secondDialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('button', { name: 'Sheet2' })).toHaveAttribute('aria-current', 'true');
  await expect(page.getByRole('grid', { name: 'Sheet2' })).toBeVisible();
  await expect(pane).toBeVisible();
});

test('supports expand/collapse, in-sheet report/label filter & sort dropdowns, and double-click drill-down', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Multi-level rows render +/- expand/collapse buttons in Compact layout.
  const collapseNorth = page.getByRole('button', { name: 'Collapse North' });
  await expect(collapseNorth).toHaveAttribute('aria-expanded', 'true');
  await collapseNorth.click();
  const expandNorth = page.getByRole('button', { name: 'Expand North' });
  await expect(expandNorth).toHaveAttribute('aria-expanded', 'false');
  await expandNorth.click();
  await expect(page.getByRole('button', { name: 'Collapse North' })).toHaveAttribute('aria-expanded', 'true');

  // Move Product to Report Filters and test single-select & Clear Filter.
  await pane.getByRole('button', { name: 'Product options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Report Filter' }).click();
  await expect(page.getByRole('gridcell', { name: 'E1, Product' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F1, (All)' })).toBeAttached();

  await page.getByRole('button', { name: 'Pivot filter Product' }).click();
  const productMenu = page.getByRole('dialog', { name: 'Filter Product' });
  await productMenu.getByRole('option', { name: 'Gadget' }).click();
  await productMenu.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'F1, Gadget' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F6, 350' })).toBeAttached();

  await page.getByRole('button', { name: 'Pivot filter Product' }).click();
  await page.getByRole('button', { name: 'Clear Filter From "Product"' }).click();
  await expect(page.getByRole('gridcell', { name: 'F6, 500' })).toBeAttached();

  // Row Labels in-sheet sort, filter checklist, axe check, and More Sort Options.
  await page.getByRole('button', { name: 'Pivot filter Row Labels' }).click();
  await page.getByRole('menuitem', { name: 'Sort Z to A' }).or(page.getByRole('button', { name: 'Sort Z to A' })).click();
  await expect(page.getByRole('gridcell', { name: 'E4, South' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E5, North' })).toBeAttached();

  await page.getByRole('button', { name: 'Pivot filter Row Labels' }).click();
  const rowMenu = page.getByRole('dialog', { name: /Filter Row Labels/ });
  await rowMenu.getByRole('checkbox', { name: 'South' }).uncheck();
  const violations = await page.evaluate(async () => (await (window as Window & { axe?: typeof axe }).axe!.run({
    runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] },
  })).violations.map(({ id, nodes }) => ({ id, targets: nodes.map(node => node.target) })));
  expect(violations).toEqual([]);
  await rowMenu.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'E4, North' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F5, 250' })).toBeAttached();

  await page.getByRole('button', { name: 'Pivot filter Row Labels' }).click();
  await page.getByRole('button', { name: 'Clear Filter From "Region"' }).click();
  await expect(page.getByRole('gridcell', { name: 'F6, 500' })).toBeAttached();

  await page.getByRole('button', { name: 'Pivot filter Row Labels' }).click();
  await page.getByRole('button', { name: 'More Sort Options...' }).click();
  await expect(page.getByRole('dialog', { name: 'Field Settings' })).toBeVisible();
  await page.getByRole('dialog', { name: 'Field Settings' }).getByRole('button', { name: 'Cancel' }).click();

  // Double-click F4 (South total = 250 on row 4, col 6) to trigger Show Details drill-down.
  const grid = page.getByRole('grid', { name: 'Sheet1' });
  const box = (await grid.boundingBox())!;
  const header = Number(await grid.getAttribute('data-row-header'));
  await page.mouse.dblclick(box.x + header + 5 * 96 + 48, box.y + 26 + 3 * 26 + 13);

  await expect(page.getByRole('button', { name: 'Sheet2' })).toHaveAttribute('aria-current', 'true');
  await expect(page.getByRole('grid', { name: 'Sheet2' })).toBeVisible();
  await expect(page.getByRole('gridcell', { name: 'A1, Region' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A2, South' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C2, 200' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'C3, 50' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /North/ })).toHaveCount(0);

  // Undo restores original single-sheet workbook.
  await page.keyboard.press('Control+z');
  await expect(page.getByRole('button', { name: 'Sheet2' })).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Sheet1' })).toHaveAttribute('aria-current', 'true');
});

test('keeps chip menus unclipped, persists column filter switches, and defaults value fields to General', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);

  // Format source column C2:C5 as Currency ($#,##0.00) via Home ribbon before creating PivotTable.
  await go(page, 'C2');
  const grid = page.getByRole('grid', { name: 'Sheet1' });
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: /^Number Format(?: |$)/u }).click();
  await page.getByRole('menuitem', { name: /^Currency\b/u }).click();
  await expect(page.getByRole('gridcell', { name: 'C2, $100.00' })).toBeAttached();

  await go(page, 'A1');
  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Move Region to Column Labels and verify left-column chip menu in Rows is never clipped.
  await pane.getByRole('button', { name: 'Region options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Column Labels' }).click();

  await pane.getByRole('button', { name: 'Product options' }).click();
  const productMenu = page.getByRole('menu', { name: 'Product actions' });
  await expect(productMenu).toBeVisible();
  const menuBox = (await productMenu.boundingBox())!;
  const vp = page.viewportSize()!;
  expect(menuBox.x).toBeGreaterThanOrEqual(0);
  expect(menuBox.y).toBeGreaterThanOrEqual(0);
  expect(menuBox.x + menuBox.width).toBeLessThanOrEqual(vp.width);
  expect(menuBox.y + menuBox.height).toBeLessThanOrEqual(vp.height);
  expect(menuBox.width).toBeGreaterThanOrEqual(170);
  await page.keyboard.press('Escape');
  await expect(productMenu).toBeHidden();

  // Matching Excel, PivotTable value fields default to General instead of inheriting source Currency format.
  await expect(page.getByRole('gridcell', { name: 'H5, 500' })).toBeAttached();

  // Open Row Labels filter, then immediately switch to Column Labels filter and hide South.
  await page.getByRole('button', { name: 'Pivot filter Row Labels' }).click();
  await expect(page.getByRole('dialog', { name: /Filter Row Labels/ })).toBeVisible();
  await page.getByRole('button', { name: 'Pivot filter Column Labels' }).click();
  const colMenu = page.getByRole('dialog', { name: 'Filter Column Labels (Region)' });
  await expect(colMenu).toBeVisible();
  await colMenu.getByRole('checkbox', { name: 'South' }).uncheck();
  await colMenu.getByRole('button', { name: 'OK' }).click();

  // South column is removed and Grand Total reflects only North (250).
  await expect(page.getByRole('gridcell', { name: 'G2, Grand Total' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'G5, 250' })).toBeAttached();

  // Reopening Column Labels filter remembers that South is unchecked and North is checked.
  await page.getByRole('button', { name: 'Pivot filter Column Labels' }).click();
  await expect(colMenu).toBeVisible();
  await expect(colMenu.getByRole('checkbox', { name: 'South' })).not.toBeChecked();
  await expect(colMenu.getByRole('checkbox', { name: 'North' })).toBeChecked();
});

async function dragByMouse(page: Page, from: { x: number; y: number }, to: { x: number; y: number }) {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.mouse.move(from.x + (to.x - from.x) / 2, from.y + (to.y - from.y) / 2, { steps: 4 });
  await page.mouse.move(to.x, to.y, { steps: 4 });
  await page.mouse.up();
}

test('supports mouse drag-and-drop in PivotTable Fields and indented hierarchy without button overlap', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Drag Product from top field list directly into Columns area by mouse.
  const productLabel = pane.locator('.pivot-field-check', { hasText: 'Product' }).locator('span');
  const colsArea = pane.getByLabel('Columns area');
  const prodBox = (await productLabel.boundingBox())!;
  const colsBox = (await colsArea.boundingBox())!;
  await dragByMouse(
    page,
    { x: prodBox.x + prodBox.width / 2, y: prodBox.y + prodBox.height / 2 },
    { x: colsBox.x + colsBox.width / 2, y: colsBox.y + colsBox.height / 2 },
  );
  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toBeAttached();
  await expect(colsArea.locator('.pivot-chip-label')).toHaveText(['Product']);

  // Drag Product chip from Columns to Rows above Region and verify multi-level hierarchy & indentation.
  const rowsArea = pane.getByLabel('Rows area');
  const prodChip = colsArea.locator('.pivot-chip-label', { hasText: 'Product' });
  const regionChip = rowsArea.locator('.pivot-chip', { hasText: 'Region' });
  const pChipBox = (await prodChip.boundingBox())!;
  const rChipBox = (await regionChip.boundingBox())!;
  await dragByMouse(
    page,
    { x: pChipBox.x + pChipBox.width / 2, y: pChipBox.y + pChipBox.height / 2 },
    { x: rChipBox.x + rChipBox.width / 2, y: rChipBox.y + 2 },
  );
  await expect(rowsArea.locator('.pivot-chip-label')).toHaveText(['Product', 'Region']);
  await expect(page.getByRole('button', { name: 'Collapse Gadget' })).toBeVisible();

  // Reorder Product below Region within Rows area by mouse.
  const prodRowChip = rowsArea.locator('.pivot-chip-label', { hasText: 'Product' });
  const regionRowChip = rowsArea.locator('.pivot-chip', { hasText: 'Region' });
  const prBox = (await prodRowChip.boundingBox())!;
  const rrBox = (await regionRowChip.boundingBox())!;
  await dragByMouse(
    page,
    { x: prBox.x + prBox.width / 2, y: prBox.y + prBox.height / 2 },
    { x: rrBox.x + rrBox.width / 2, y: rrBox.y + rrBox.height + 6 },
  );
  await expect(rowsArea.locator('.pivot-chip-label')).toHaveText(['Region', 'Product']);
  await expect(page.getByRole('button', { name: 'Collapse North' })).toBeVisible();

  // Drag Product chip outside the areas to remove it.
  const removeTarget = rowsArea.locator('.pivot-chip-label', { hasText: 'Product' });
  await removeTarget.scrollIntoViewIfNeeded();
  const removeBox = (await removeTarget.boundingBox())!;
  const paneBox = (await pane.boundingBox())!;
  await dragByMouse(
    page,
    { x: removeBox.x + removeBox.width / 2, y: removeBox.y + removeBox.height / 2 },
    { x: paneBox.x - 40, y: removeBox.y },
  );
  await expect(rowsArea.locator('.pivot-chip-label')).toHaveText(['Region']);
});

test('supports PivotTable Analyze and Design ribbon actions, options, change source and move PivotTable', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Clicking row label vs value updates Active Field readout on PivotTable Analyze.
  await go(page, 'E2');
  await expect(page.getByLabel('Active Field')).toHaveText('Region');
  await go(page, 'F3');
  await expect(page.getByLabel('Active Field')).toHaveText('Sum of Sales');

  // Rename PivotTable.
  const nameInput = page.getByLabel('PivotTable Name:');
  await nameInput.fill('SalesSummary');
  await nameInput.press('Enter');
  await expect(page.getByLabel('PivotTable Name:')).toHaveValue('SalesSummary');

  // Collapse Field / Expand Field on Region.
  await go(page, 'E2');
  await page.getByRole('button', { name: 'Collapse Field', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'E3, South' })).toBeAttached();
  await page.getByRole('button', { name: 'Expand Field', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'E3, Gadget' })).toBeAttached();

  // Show toggles: Change Data Source, Field List, +/- Buttons, Field Headers are large buttons matching Refresh.
  const refreshBtn = page.getByRole('button', { name: 'Refresh', exact: true });
  const refreshIconTop = (await refreshBtn.locator('.ribbon-glyph').boundingBox())!.y;
  for (const label of ['Change Data Source', 'Field List', '+/- Buttons', 'Field Headers']) {
    const btn = page.getByRole('button', { name: label, exact: true });
    await expect(btn).toHaveClass(/ribbon-large/);
    const box = (await btn.boundingBox())!;
    expect(box.height).toBeGreaterThanOrEqual(68);
    const iconBox = (await btn.locator('.ribbon-glyph').boundingBox())!;
    expect(Math.abs(iconBox.y - refreshIconTop)).toBeLessThanOrEqual(2);
  }

  await page.getByRole('button', { name: 'Field List', exact: true }).click();
  await expect(pane).toHaveCount(0);
  await page.getByRole('button', { name: 'Field List', exact: true }).click();
  await expect(pane).toBeVisible();
  await page.getByRole('button', { name: '+/- Buttons', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Collapse North' })).toHaveCount(0);
  await page.getByRole('button', { name: '+/- Buttons', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Collapse North' })).toBeVisible();

  // Field Headers hides both Column Labels and Row Labels (and their filter triggers).
  await pane.getByRole('button', { name: 'Product options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Column Labels' }).click();
  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E2, Row Labels' })).toBeAttached();
  await page.getByRole('button', { name: 'Field Headers', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: /Column Labels/ })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: /Row Labels/ })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'E1, Sum of Sales' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F1, Gadget' })).toBeAttached();
  await page.getByRole('button', { name: 'Field Headers', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'F1, Column Labels' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E2, Row Labels' })).toBeAttached();
  await pane.getByRole('button', { name: 'Product options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Row Labels' }).click();

  // PivotTable Options dialog: 6 tabs, fixed height across all tabs, checkboxes sit inline left of label text and toggle reliably.
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const optsDialog = page.getByRole('dialog', { name: 'PivotTable Options' });
  await expect(optsDialog.getByRole('tab', { name: 'Layout & Format' })).toBeVisible();
  await expect(optsDialog.getByRole('tab', { name: 'Totals & Filters' })).toBeVisible();
  await expect(optsDialog.getByRole('tab', { name: 'Display' })).toBeVisible();
  await expect(optsDialog.getByRole('tab', { name: 'Printing' })).toBeVisible();
  await expect(optsDialog.getByRole('tab', { name: 'Data' })).toBeVisible();
  await expect(optsDialog.getByRole('tab', { name: 'Alt Text' })).toBeVisible();
  await expect(optsDialog.getByLabel('Preserve cell formatting on update')).toBeChecked();
  const initialHeight = (await optsDialog.boundingBox())!.height;
  for (const tabName of ['Totals & Filters', 'Display', 'Printing', 'Data', 'Alt Text', 'Layout & Format']) {
    await optsDialog.getByRole('tab', { name: tabName }).click();
    const h = (await optsDialog.boundingBox())!.height;
    expect(Math.abs(h - initialHeight)).toBeLessThanOrEqual(1);
  }
  await optsDialog.getByRole('textbox', { name: 'For empty cells show:' }).fill('--');
  await optsDialog.getByRole('tab', { name: 'Totals & Filters' }).click();
  const gtRowCheck = optsDialog.getByLabel('Show grand totals for rows');
  const gtRowLabel = optsDialog.locator('label.pivot-options-check', { hasText: 'Show grand totals for rows' });
  const inputBox = (await gtRowCheck.boundingBox())!;
  const labelBox = (await gtRowLabel.boundingBox())!;
  expect(inputBox.x + inputBox.width).toBeLessThan(labelBox.x + labelBox.width - 20);
  expect(Math.abs((inputBox.y + inputBox.height / 2) - (labelBox.y + labelBox.height / 2))).toBeLessThanOrEqual(6);
  await gtRowCheck.click();
  await expect(gtRowCheck).not.toBeChecked();
  await gtRowLabel.click();
  await expect(gtRowCheck).toBeChecked();
  await gtRowCheck.click();
  await expect(gtRowCheck).not.toBeChecked();
  await optsDialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: /Grand Total/ })).toHaveCount(0);

  // Design tab: Tabular layout, Blank Rows, Subtotals bottom, Green style, Banded Rows.
  await page.getByRole('tab', { name: 'Design', exact: true }).click();
  await page.getByRole('button', { name: 'Subtotals', exact: true }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Show all Subtotals at Bottom of Group' }).click();
  await page.getByRole('button', { name: 'Report Layout', exact: true }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Show in Tabular Form' }).click();
  await page.getByRole('listbox', { name: 'PivotTable Styles' }).getByRole('option', { name: 'Pivot Style Light 7', exact: true }).click();
  await page.getByLabel('Banded Rows').check();
  await expect(page.getByRole('gridcell', { name: 'E4, North Total' })).toBeAttached();

  // Actions: Select -> Entire PivotTable, Change Data Source, Move PivotTable.
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Select', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Entire PivotTable' }).click();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue(/E1/u);

  await page.getByRole('button', { name: 'Change Data Source', exact: true }).click();
  const sourceDialog = page.getByRole('dialog', { name: 'Change PivotTable Data Source' });
  await sourceDialog.getByLabel('Table/Range:').fill("='Sheet1'!$A$1:$C$4");
  await sourceDialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'G6, 200' })).toBeAttached();

  await page.getByRole('button', { name: 'Move PivotTable', exact: true }).click();
  const moveDialog = page.getByRole('dialog', { name: 'Move PivotTable' });
  await moveDialog.getByLabel('Location:').fill("='Sheet1'!$I$1");
  await moveDialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'I1, Region' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E1, Region' })).toHaveCount(0);

  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear All' }).click();
  await expect(page.getByRole('gridcell', { name: 'I1, SalesSummary' })).toBeAttached();
});

test('evaluates GETPIVOTDATA formulas against PivotTables and updates them on source edit + Refresh', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Verify initial GETPIVOTDATA evaluation for North (100 + 150 = 250) and missing item (#REF!).
  await go(page, 'H2', '=GETPIVOTDATA("Sales",E1,"Region","North")');
  await expect(page.getByRole('gridcell', { name: 'H2, 250' })).toBeAttached();
  await go(page, 'H3', '=GETPIVOTDATA("Sales",E1,"Region","Missing")');
  await expect(page.getByRole('gridcell', { name: 'H3, #REF!' })).toBeAttached();

  // Edit source C2 (North Widget 100 -> 400) and trigger PivotTable Analyze -> Refresh.
  await go(page, 'C2', '400');
  await go(page, 'E2');
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Refresh', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Refresh', exact: true }).click();

  await expect(page.getByRole('gridcell', { name: 'F2, 550' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'H2, 550' })).toBeAttached();
});

test('supports Ribbon Field Settings single-tab Number Format and deleting whole PivotTable with Delete', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Ribbon Field Settings on a value cell opens Value Field Settings with a bottom-left Number Format button.
  await go(page, 'F2');
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Field Settings', exact: true }).click();
  const valueSettings = page.getByRole('dialog', { name: 'Value Field Settings' });
  await expect(valueSettings).toBeVisible();
  const numBtn = valueSettings.getByRole('button', { name: 'Number Format' });
  await expect(numBtn).toBeVisible();
  const numBox = (await numBtn.boundingBox())!;
  const okBox = (await valueSettings.getByRole('button', { name: 'OK' }).boundingBox())!;
  expect(numBox.x).toBeLessThan(okBox.x);

  await numBtn.click();
  const formatDialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(formatDialog).toBeVisible();
  await expect(formatDialog.getByRole('tab')).toHaveCount(1);
  await expect(formatDialog.getByRole('tab', { name: 'Number' })).toBeVisible();
  await formatDialog.getByLabel('Category').selectOption('Currency');
  await formatDialog.getByRole('button', { name: 'OK' }).click();
  await valueSettings.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'F2, $250.00' })).toBeAttached();

  // Ribbon Field Settings on a text axis field (Region) omits Number Format; on a numeric axis field (Sales) shows it.
  await go(page, 'E2');
  await page.getByRole('button', { name: 'Field Settings', exact: true }).click();
  const textAxisSettings = page.getByRole('dialog', { name: 'Field Settings' });
  await expect(textAxisSettings).toBeVisible();
  await expect(textAxisSettings.getByRole('button', { name: 'Number Format' })).toHaveCount(0);
  await textAxisSettings.getByRole('button', { name: 'Cancel' }).click();

  await pane.getByRole('checkbox', { name: 'Region' }).uncheck();
  await pane.getByRole('button', { name: 'Sum of Sales options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Row Labels' }).click();
  await go(page, 'E2');
  await page.getByRole('button', { name: 'Field Settings', exact: true }).click();
  const numericAxisSettings = page.getByRole('dialog', { name: 'Field Settings' });
  await expect(numericAxisSettings).toBeVisible();
  await numericAxisSettings.getByRole('button', { name: 'Number Format' }).click();
  await expect(formatDialog.getByRole('tab')).toHaveCount(1);
  await formatDialog.getByLabel('Category').selectOption('Currency');
  await formatDialog.getByRole('button', { name: 'OK' }).click();
  await numericAxisSettings.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'E2, $50.00' })).toBeAttached();

  // Single-cell Delete inside PivotTable is blocked, while selecting the entire PivotTable + Delete deletes it (with Undo).
  await page.getByRole('grid', { name: 'Sheet1' }).press('Delete');
  await expect(page.getByRole('gridcell', { name: 'E2, $50.00' })).toBeAttached();

  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Select', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Entire PivotTable' }).click();
  await page.getByRole('grid', { name: 'Sheet1' }).press('Delete');
  await expect(page.getByRole('gridcell', { name: 'E2, $50.00' })).toHaveCount(0);
  await expect(pane).toHaveCount(0);
  await expect(page.getByRole('tab', { name: 'PivotTable Analyze', exact: true })).toHaveCount(0);

  await page.keyboard.press('Control+z');
  await expect(page.getByRole('gridcell', { name: 'E2, $50.00' })).toBeAttached();
  await expect(pane).toBeVisible();
});

test('opens Excel-style PivotTable context menu with submenus, options, and field list toggle', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();
  await go(page, 'F2');

  const grid = page.getByRole('grid', { name: 'Sheet1' });
  await grid.press('Shift+F10');
  const menu = page.getByRole('menu', { name: 'PivotTable options' });
  await expect(menu).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Refresh' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Show Details' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Value Field Settings...' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'PivotTable Options...' })).toBeVisible();

  // Switch Summarize Values By -> Average
  await menu.getByRole('menuitem', { name: 'Summarize Values By' }).click();
  const summarizeSub = page.getByRole('menu', { name: 'Summarize Values By' });
  await summarizeSub.getByRole('menuitem', { name: 'Average' }).click();
  await expect(menu).toBeHidden();
  await expect(page.getByRole('gridcell', { name: /F1, Average of Sales/ })).toBeAttached();

  // Switch Show Values As -> % of Grand Total
  await grid.press('Shift+F10');
  await expect(menu).toBeVisible();
  await menu.getByRole('menuitem', { name: 'Show Values As' }).click();
  const showAsSub = page.getByRole('menu', { name: 'Show Values As' });
  await showAsSub.getByRole('menuitem', { name: '% of Grand Total' }).click();
  await expect(page.getByRole('gridcell', { name: /F2, .*%/ })).toBeAttached();

  // Undo twice restores Sum of Sales
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  await expect(page.getByRole('gridcell', { name: /F1, Sum of Sales/ })).toBeAttached();

  // Hide / Show Field List via context menu
  await grid.press('Shift+F10');
  await menu.getByRole('menuitem', { name: 'Hide Field List' }).click();
  await expect(pane).toHaveCount(0);
  await grid.press('Shift+F10');
  await menu.getByRole('menuitem', { name: 'Show Field List' }).click();
  await expect(pane).toBeVisible();

  // Open PivotTable Options dialog from context menu, rename, sort Field List A-Z, and disable Show Details
  await grid.press('Shift+F10');
  await menu.getByRole('menuitem', { name: 'PivotTable Options...' }).click();
  const optionsDialog = page.getByRole('dialog', { name: 'PivotTable Options' });
  await expect(optionsDialog).toBeVisible();
  await optionsDialog.getByLabel('PivotTable Name:').fill('SalesPivot');
  await optionsDialog.getByRole('tab', { name: 'Display' }).click();
  await optionsDialog.getByRole('radio', { name: 'Sort A to Z' }).check();
  await optionsDialog.getByRole('tab', { name: 'Data' }).click();
  await optionsDialog.getByLabel('Enable show details').uncheck();
  await optionsDialog.getByRole('button', { name: 'OK' }).click();

  // Verify Field List sorted A to Z: Product, Region, Sales
  const fieldLabels = pane.locator('.pivot-field-check span');
  await expect(fieldLabels.first()).toHaveText('Product');

  // Verify Show Details is disabled in context menu
  await grid.press('Shift+F10');
  await expect(menu.getByRole('menuitem', { name: 'Show Details' })).toBeDisabled();
  await page.keyboard.press('Escape');
  await expect(menu).toBeHidden();
  await expect(grid).toBeFocused();
});

test('clears report filters when moving a field out of Filters to Rows', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await expect(pane).toBeVisible();

  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Move Region to Report Filter
  await pane.getByRole('button', { name: 'Region options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Report Filter' }).click();
  await expect(page.getByRole('gridcell', { name: 'E1, Region' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F1, (All)' })).toBeAttached();

  // Filter Region to North
  await page.getByRole('button', { name: 'Pivot filter Region' }).click();
  const filterDialog = page.getByRole('dialog', { name: 'Filter Region' });
  await expect(filterDialog).toBeVisible();
  await filterDialog.getByRole('option', { name: 'North' }).click();
  await filterDialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'F1, North' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F6, 250' })).toBeAttached();

  // Move Region from Filters back to Row Labels — filter must be cleared (Grand Total back to 500)
  await pane.getByRole('button', { name: 'Region options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Row Labels' }).click();
  await expect(page.getByRole('gridcell', { name: 'E1, Row Labels' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F8, 500' })).toBeAttached();
  await expect(page.getByRole('button', { name: 'Pivot filter Row Labels' })).not.toHaveClass(/active|filtered/u);
});

test('supports Excel-style Insert Calculated Field dialog with Add/Modify/Delete and Name dropdown', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Open Insert Calculated Field via PivotTable Analyze -> Fields, Items, & Sets -> Calculated Field...
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Fields, Items, & Sets' }).click();
  await page.getByRole('menuitem', { name: 'Calculated Field...' }).click();

  const dialog = page.getByRole('dialog', { name: 'Insert Calculated Field' });
  await expect(dialog).toBeVisible();
  const nameInput = dialog.getByLabel('Name:');
  const formulaInput = dialog.getByLabel('Formula:');
  const fieldsList = dialog.getByRole('listbox', { name: 'Fields' });

  await expect(nameInput).toHaveValue('Field1');
  await expect(formulaInput).toHaveValue('= 0');
  await expect(dialog.getByRole('button', { name: 'Add', exact: true })).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Delete', exact: true })).toBeDisabled();
  await expect(dialog.getByRole('button', { name: 'Cancel', exact: true })).toBeVisible();

  // Insert Sales via Insert Field button, then append *2
  await fieldsList.selectOption('Sales');
  await dialog.getByRole('button', { name: 'Insert Field' }).click();
  await expect(formulaInput).toHaveValue('=Sales');
  await formulaInput.fill('=Sales*2');
  await nameInput.fill('DoubleSales');

  // Add keeps dialog open, resets Name/Formula to next default, and switches Cancel -> Close
  await dialog.getByRole('button', { name: 'Add', exact: true }).click();
  await expect(dialog).toBeVisible();
  await expect(nameInput).toHaveValue('Field1');
  await expect(formulaInput).toHaveValue('= 0');
  await expect(dialog.getByRole('button', { name: 'Close', exact: true })).toBeVisible();

  // Select DoubleSales from the Name combobox dropdown -> Add becomes Modify and Delete enables
  await dialog.getByRole('button', { name: 'Select existing calculated field' }).click();
  await dialog.getByRole('listbox', { name: 'Calculated fields' }).getByRole('option', { name: 'DoubleSales' }).click();
  await expect(nameInput).toHaveValue('DoubleSales');
  await expect(formulaInput).toHaveValue('=Sales*2');
  await expect(dialog.getByRole('button', { name: 'Modify', exact: true })).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Delete', exact: true })).toBeEnabled();

  // Confirm with OK closes dialog and PivotTable renders the calculated field
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'F1, Values' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'G2, Sum of DoubleSales' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'G5, 1000' })).toBeAttached();
});

test('keeps PivotTable filter overlays synced on vertical and horizontal scroll', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);
  await go(page, 'A1');

  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$5");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Product' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();
  await pane.getByRole('button', { name: 'Region options' }).click();
  await pane.getByRole('menuitem', { name: 'Move to Report Filter' }).click();
  await expect(page.getByRole('gridcell', { name: 'E5, Region' })).toBeAttached();

  const filterBtn = page.getByRole('button', { name: 'Pivot filter Region' });
  await expect(filterBtn).toBeVisible();
  const initialBox = (await filterBtn.boundingBox())!;

  // Vertically scroll down 10px — filter button must move within 2 animation frames (not wait 120ms).
  await page.evaluate(async () => {
    const scroller = document.querySelector('.worksheet-scroll')!;
    scroller.scrollTop = 10;
    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
  });
  const afterVertical = (await filterBtn.boundingBox())!;
  expect(afterVertical.y).toBeLessThan(initialBox.y - 4);

  // Horizontally drag the custom scrollbar thumb — filter button must move left smoothly.
  await page.evaluate(async () => {
    const scroller = document.querySelector('.worksheet-scroll')!;
    scroller.scrollTop = 0;
    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
  });
  const beforeH = (await filterBtn.boundingBox())!;
  const thumb = page.locator('.h-scrollbar-thumb');
  const thumbBox = (await thumb.boundingBox())!;
  await page.mouse.move(thumbBox.x + thumbBox.width / 2, thumbBox.y + thumbBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(thumbBox.x + thumbBox.width / 2 + 40, thumbBox.y + thumbBox.height / 2, { steps: 4 });
  await page.mouse.up();
  await page.evaluate(() => new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r))));
  const afterH = (await filterBtn.boundingBox())!;
  expect(afterH.x).toBeLessThan(beforeH.x);
});

test('supports New PivotTable Style and Clear in Design gallery and New PivotTable Style in Format as Table', async ({ page }) => {
  await page.goto(path);
  await seedSalesData(page);

  // Verify Format as Table footer includes New PivotTable Style...
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Format as Table' }).click();
  await expect(page.getByRole('menuitem', { name: 'New PivotTable Style...' })).toBeVisible();
  await page.keyboard.press('Escape');

  await go(page, 'A1');
  const createDialog = await openCreatePivotDialog(page);
  await createDialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await createDialog.getByLabel('Location:').fill("='Sheet1'!$E$1");
  await createDialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();

  // Open Design -> More PivotTable Styles -> New PivotTable Style...
  await page.getByRole('tab', { name: 'Design', exact: true }).click();
  await page.getByRole('button', { name: 'More PivotTable Styles' }).click();
  await expect(page.getByRole('menuitem', { name: 'Clear', exact: true })).toBeVisible();
  await page.getByRole('menuitem', { name: 'New PivotTable Style...' }).click();

  const styleDialog = page.getByRole('dialog', { name: 'New PivotTable Style' });
  await expect(styleDialog).toBeVisible();
  const hasHorizontalOverflow = await styleDialog.locator('.el-dialog-body').evaluate(el => el.scrollWidth > el.clientWidth);
  expect(hasHorizontalOverflow).toBe(false);
  await styleDialog.getByLabel('PivotTable style name').fill('My Custom Pivot');
  await styleDialog.getByRole('option', { name: 'Header Row' }).click();
  await expect(styleDialog.getByText('No formatting set.')).toBeVisible();
  await styleDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(styleDialog).toBeHidden();

  // Verify custom style appears under Custom in More PivotTable Styles, then Clear resets to None
  await page.getByRole('button', { name: 'More PivotTable Styles' }).click();
  await expect(page.getByRole('menuitemradio', { name: /My Custom Pivot/ })).toBeVisible();
  await page.getByRole('menuitem', { name: 'Clear', exact: true }).click();
});
