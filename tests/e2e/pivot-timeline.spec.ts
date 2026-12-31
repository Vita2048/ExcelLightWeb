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

async function seedDateSalesPivot(page: Page) {
  const cells: readonly (readonly [string, string])[] = [
    ['A1', 'Date'], ['B1', 'Region'], ['C1', 'Sales'],
    ['A2', '2025-01-10'], ['B2', 'East'], ['C2', '100'],
    ['A3', '2025-02-14'], ['B3', 'East'], ['C3', '200'],
    ['A4', '2025-03-20'], ['B4', 'West'], ['C4', '300'],
    ['A5', '2025-04-05'], ['B5', 'West'], ['C5', '400'],
  ];
  for (const [cell, val] of cells) {
    await go(page, cell, val);
  }
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'PivotTable', exact: true }).click();
  await page.getByRole('menuitem', { name: 'From Table/Range', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'PivotTable from table or range' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('radio', { name: 'Existing Worksheet' }).check();
  await dialog.getByRole('textbox', { name: 'Location:' }).fill('E1');
  await dialog.getByRole('button', { name: 'OK' }).click();

  const pane = page.getByRole('complementary', { name: 'PivotTable Fields' });
  await expect(pane).toBeVisible();
  await pane.getByRole('checkbox', { name: 'Region' }).check();
  await pane.getByRole('checkbox', { name: 'Sales' }).check();
  await go(page, 'E1');
}

test('inserts, filters, styles, customizes, and manages PivotTable Timelines', async ({ page }) => {
  await page.goto(path);
  await seedDateSalesPivot(page);

  // Insert Timeline via PivotTable Analyze -> Filter
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Timeline', exact: true }).click();
  const insDialog = page.getByRole('dialog', { name: 'Insert Timelines' });
  await expect(insDialog).toBeVisible();
  await insDialog.getByRole('checkbox', { name: 'Date' }).check();
  await insDialog.getByRole('button', { name: 'OK' }).click();

  // Timeline card and contextual tab appear
  const card = page.getByRole('region', { name: 'Timeline Date' });
  await expect(card).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Timeline', exact: true })).toHaveAttribute('aria-selected', 'true');
  await expect(card.locator('.timeline-selection-label')).toHaveText('All Time Periods');

  // Verify Timeline Styles gallery + More Styles flyout + New Timeline Style dialog
  const stylesGallery = page.getByRole('listbox', { name: 'Timeline Styles' });
  await expect(stylesGallery).toBeVisible();
  await page.getByRole('button', { name: 'More Timeline Styles' }).click();
  const flyout = page.getByRole('menu', { name: 'Timeline Styles gallery' });
  await expect(flyout).toBeVisible();
  await expect(flyout.getByText('Light')).toBeVisible();
  await expect(flyout.getByText('Dark')).toBeVisible();
  await flyout.getByRole('menuitem', { name: 'New Timeline Style...' }).click();
  const newStyleDlg = page.getByRole('dialog', { name: 'New Timeline Style' });
  await expect(newStyleDlg).toBeVisible();
  await newStyleDlg.getByRole('textbox', { name: 'Timeline style name' }).fill('Custom Accent');
  await newStyleDlg.getByRole('button', { name: 'OK' }).click();
  await expect(newStyleDlg).toBeHidden();

  // Switch Time Level to QUARTERS and verify blocks update
  await card.getByRole('combobox', { name: 'Timeline level' }).selectOption('quarters');
  await expect(card.getByRole('button', { name: 'Q1 2025' })).toBeVisible();
  await card.getByRole('button', { name: 'Q1 2025' }).dispatchEvent('pointerdown', { button: 0 });
  await card.getByRole('button', { name: 'Q1 2025' }).dispatchEvent('pointerup', { button: 0 });
  await expect(card.locator('.timeline-selection-label')).toHaveText('Q1 2025');

  // Clear Filter restores All Time Periods AND highlights the full timeline bar
  await card.getByRole('button', { name: 'Clear Filter Date' }).click();
  await expect(card.locator('.timeline-selection-label')).toHaveText('All Time Periods');
  const allBlocks = card.locator('.timeline-block');
  const selectedBlocks = card.locator('.timeline-block.is-selected');
  expect(await selectedBlocks.count()).toBe(await allBlocks.count());
  expect(await allBlocks.count()).toBeGreaterThan(0);

  // Show checkboxes toggle Header
  await page.getByRole('checkbox', { name: 'Header' }).uncheck();
  await expect(card.locator('.timeline-header')).toBeHidden();
  await page.getByRole('checkbox', { name: 'Header' }).check();
  await expect(card.locator('.timeline-header')).toBeVisible();

  // Arrange controls match Excel (Bring Forward, Send Backward, Selection Pane, Align, Group, Rotate)
  await expect(page.getByRole('button', { name: 'Align', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Group', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Rotate', exact: true })).toBeDisabled();

  // Bottom-right corner resize handle exists and resizes the timeline
  const seHandle = card.locator('.slicer-handle.slicer-handle-se');
  await expect(seHandle).toBeVisible();
  const beforeBox = await card.boundingBox();
  expect(beforeBox).not.toBeNull();
  const handleBox = await seHandle.boundingBox();
  expect(handleBox).not.toBeNull();
  await page.mouse.move(handleBox!.x + handleBox!.width / 2, handleBox!.y + handleBox!.height / 2);
  await page.mouse.down();
  await page.mouse.move(handleBox!.x + handleBox!.width / 2 + 60, handleBox!.y + handleBox!.height / 2 + 30);
  await page.mouse.up();
  const afterBox = await card.boundingBox();
  expect(afterBox!.width).toBeGreaterThan(beforeBox!.width + 40);
  expect(afterBox!.height).toBeGreaterThan(beforeBox!.height + 15);

  // Timeline context menu matches Excel (shared drawing-context-menu + ArrangeContextSection)
  await card.click({ button: 'right', position: { x: 20, y: 12 } });
  const ctxMenu = page.getByRole('menu', { name: 'Timeline context menu' });
  await expect(ctxMenu).toBeVisible();
  await expect(ctxMenu).toHaveClass(/drawing-context-menu/);
  for (const label of ['Cut', 'Copy', 'Paste', 'Refresh', 'Report Connections...', 'Remove Timeline', 'Group', 'Bring to Front', 'Send to Back', 'View Alt Text...', 'Size and Properties...']) {
    await expect(ctxMenu.getByRole('menuitem', { name: label, exact: true })).toBeVisible();
  }
  await expect(ctxMenu.getByRole('menuitem', { name: /Clear Filter from .Date./ })).toBeVisible();
  await expect(ctxMenu.getByRole('menuitem', { name: 'Assign Macro...' })).toHaveCount(0);
  await page.keyboard.press('Escape');

  // Report Connections dialog opens cleanly
  await page.getByRole('button', { name: 'Report Connections' }).click();
  const rcDialog = page.getByRole('dialog', { name: 'Report Connections' });
  await expect(rcDialog).toBeVisible();
  await rcDialog.getByRole('button', { name: 'Cancel' }).click();

  // Filter Connections dialog on PivotTable Analyze opens cleanly
  await go(page, 'E1');
  await page.getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
  await page.getByRole('button', { name: 'Filter Connections' }).click();
  const fcDialog = page.getByRole('dialog', { name: 'Filter Connections' });
  await expect(fcDialog).toBeVisible();
  await expect(fcDialog.getByRole('cell', { name: 'Timeline', exact: true })).toBeVisible();
  await fcDialog.getByRole('button', { name: 'Cancel' }).click();

  // Insert Slicer, Ctrl+click Timeline, Group, and verify group frame + moving together
  await page.getByRole('button', { name: 'Insert Slicer', exact: true }).click();
  const slDlg = page.getByRole('dialog', { name: 'Insert Slicers' });
  await slDlg.getByRole('checkbox', { name: 'Region' }).check();
  await slDlg.getByRole('button', { name: 'OK' }).click();
  const slicerCard = page.getByRole('region', { name: 'Region slicer' });
  await expect(slicerCard).toBeVisible();

  // Slicer context menu uses shared drawing-context-menu styling and Excel items (no Assign Macro)
  await slicerCard.click({ button: 'right', position: { x: 20, y: 12 } });
  const slMenu = page.getByRole('menu', { name: 'Region slicer options' });
  await expect(slMenu).toBeVisible();
  await expect(slMenu).toHaveClass(/drawing-context-menu/);
  for (const label of ['Cut', 'Copy', 'Paste', 'Refresh', 'Report Connections...', 'Group', 'Bring to Front', 'Send to Back', 'View Alt Text...', 'Size and Properties...', 'Slicer Settings...']) {
    await expect(slMenu.getByRole('menuitem', { name: label, exact: true })).toBeVisible();
  }
  await expect(slMenu.getByRole('menuitem', { name: 'Assign Macro...' })).toHaveCount(0);
  // Context menu stays inside viewport bounds
  const slMenuBox = await slMenu.boundingBox();
  const vp = page.viewportSize()!;
  expect(slMenuBox!.y + slMenuBox!.height).toBeLessThanOrEqual(vp.height);
  expect(slMenuBox!.x + slMenuBox!.width).toBeLessThanOrEqual(vp.width);

  // Size and Properties... opens the docked Format Slicer right task pane
  await slMenu.getByRole('menuitem', { name: 'Size and Properties...', exact: true }).click();
  const fmtSlicerPane = page.getByRole('complementary', { name: 'Format Slicer' });
  await expect(fmtSlicerPane).toBeVisible();
  await fmtSlicerPane.getByRole('button', { name: 'Close Format Slicer pane' }).click();
  await expect(fmtSlicerPane).toBeHidden();

  await card.click({ modifiers: ['Control'], position: { x: 260, y: 12 } });
  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group', exact: true }).click();
  const groupFrame = page.locator('.drawing-group-frame');
  await expect(groupFrame).toBeVisible();

  const sBefore = await slicerCard.boundingBox();
  const tBefore = await card.boundingBox();
  await page.mouse.move(sBefore!.x + 20, sBefore!.y + 12);
  await page.mouse.down();
  await page.mouse.move(sBefore!.x + 80, sBefore!.y + 42);
  await page.mouse.up();
  const sAfter = await slicerCard.boundingBox();
  const tAfter = await card.boundingBox();
  expect(sAfter!.x).toBeGreaterThan(sBefore!.x + 30);
  expect(tAfter!.x).toBeGreaterThan(tBefore!.x + 30);
});
