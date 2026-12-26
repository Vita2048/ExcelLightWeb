import { expect, test, type Page } from '@playwright/test';

async function go(page: Page, address: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
}

async function author(page: Page, address: string, value: string) {
  await go(page, address);
  const formula = page.getByRole('textbox', { name: 'Formula bar' });
  await formula.fill(value);
  await formula.press('Enter');
}

test('sheet context commands target the clicked sheet and restore cross-sheet references on undo', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  await author(page, 'A1', '12');
  await page.getByRole('button', { name: 'New sheet' }).click();
  await expect(page.getByRole('grid', { name: 'Sheet2' })).toBeFocused();
  await author(page, 'A1', '=Sheet1!$A$1');
  await page.getByRole('button', { name: 'Sheet1', exact: true }).click({ button: 'right' });
  const menu = page.getByRole('group', { name: 'Structure commands' });
  await menu.getByRole('button', { name: 'Rename Sheet' }).click();
  const name = page.getByRole('textbox', { name: 'Sheet name' });
  await name.fill("O'Brien");
  await name.press('Enter');
  await page.getByRole('button', { name: 'Sheet2', exact: true }).click();
  await go(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue("='O''Brien'!$A$1");

  const source = page.getByRole('button', { name: "O'Brien", exact: true });
  await source.click({ button: 'right' });
  await menu.getByRole('button', { name: 'Move or Copy Sheet…', exact: true }).click();
  const place = page.getByRole('dialog', { name: 'Move or Copy Sheet', exact: true });
  await place.getByLabel('Before worksheet').selectOption({ label: 'Move to end' });
  await place.getByLabel('Create a copy').check();
  await place.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('grid', { name: 'Sheet1' })).toBeFocused();
  await expect(page.getByRole('gridcell', { name: 'A1, 12', exact: true })).toBeAttached();

  await source.click({ button: 'right' });
  await menu.getByRole('button', { name: 'Delete Sheet' }).click();
  const confirm = page.getByRole('dialog', { name: 'Delete Sheet' });
  await expect(confirm.getByRole('button')).toHaveText(['Delete', 'Cancel']);
  await expect(confirm.getByRole('button', { name: 'Cancel' })).toBeFocused();
  await confirm.getByRole('button', { name: 'Cancel' }).click();
  await expect(source).toBeVisible();
  await source.click({ button: 'right' });
  await menu.getByRole('button', { name: 'Delete Sheet' }).click();
  await confirm.getByRole('button', { name: 'Delete', exact: true }).click();
  await expect(source).toHaveCount(0);
  await page.getByRole('button', { name: 'Sheet2', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A1, #REF!', exact: true })).toBeAttached();
  await page.getByRole('button', { name: 'Undo' }).click();
  await expect(source).toBeVisible();
  await expect(page.getByRole('gridcell', { name: 'A1, 12', exact: true })).toBeAttached();
});

test('sheet tabs hide and unhide from the context menu with Unhide disabled until a sheet is hidden', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  await author(page, 'A1', '7');
  await page.getByRole('button', { name: 'New sheet' }).click();
  const menu = page.getByRole('group', { name: 'Structure commands' });
  const sheet1 = page.getByRole('button', { name: 'Sheet1', exact: true });
  const sheet2 = page.getByRole('button', { name: 'Sheet2', exact: true });

  await sheet2.click({ button: 'right' });
  await expect(menu.getByRole('button', { name: 'Hide', exact: true })).toBeEnabled();
  await expect(menu.getByRole('button', { name: 'Unhide…', exact: true })).toBeDisabled();
  await menu.getByRole('button', { name: 'Hide', exact: true }).click();
  await expect(sheet2).toHaveCount(0);
  await expect(page.getByRole('grid', { name: 'Sheet1' })).toBeVisible();

  await sheet1.click({ button: 'right' });
  await expect(menu.getByRole('button', { name: 'Hide', exact: true })).toBeDisabled();
  await expect(menu.getByRole('button', { name: 'Unhide…', exact: true })).toBeEnabled();
  await menu.getByRole('button', { name: 'Unhide…', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Unhide', exact: true });
  await dialog.getByLabel('Unhide sheet').selectOption({ label: 'Sheet2' });
  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(sheet2).toBeVisible();

  await page.getByRole('button', { name: 'Undo' }).click();
  await expect(sheet2).toHaveCount(0);
  await page.getByRole('button', { name: 'Redo' }).click();
  await expect(sheet2).toBeVisible();
});

test('cell and axis commands shift populated cells and update absolute dependents', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  await author(page, 'B2', '27');
  await author(page, 'D1', '=$B$2');
  await go(page, 'B2');
  const grid = page.getByRole('grid');
  const header = Number(await grid.getAttribute('data-row-header'));
  const bounds = (await grid.boundingBox())!;
  await page.mouse.click(bounds.x + header + 96 + 40, bounds.y + 60, { button: 'right' });
  await page.getByRole('group', { name: 'Structure commands' }).getByRole('button', { name: 'Insert Cells…' }).click();
  const dialog = page.getByRole('dialog', { name: 'Insert', exact: true });
  await expect(dialog.getByRole('radio', { name: 'Shift cells right' })).toBeChecked();
  await dialog.getByRole('radio', { name: 'Shift cells down' }).check();
  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(page.getByRole('gridcell', { name: 'B3, 27', exact: true })).toBeAttached();
  await go(page, 'D1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=$B$3');
  await go(page, 'B3');
  await page.getByRole('button', { name: 'Delete', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Delete Sheet Rows', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'D1, #REF!', exact: true })).toBeAttached();
  await grid.press('Control+z');
  await expect(page.getByRole('gridcell', { name: 'D1, 27', exact: true })).toBeAttached();
});

test('headers resize selected columns together, fit content, and navigate over hidden columns', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  const grid = page.getByRole('grid');
  const header = Number(await grid.getAttribute('data-row-header'));
  const { x, y } = (await grid.boundingBox())!;
  const columnEdge = (column: number) => header + column * 96;
  await page.mouse.move(x + header + 40, y + 10);
  await expect(grid).toHaveCSS('cursor', /^url\(.+\) 8 14, default$/u);
  await page.mouse.move(x + 20, y + 38);
  await expect(grid).toHaveCSS('cursor', /^url\(.+\) 14 8, default$/u);
  await page.mouse.move(x + 20, y + 51);
  await expect(grid).toHaveCSS('cursor', 'row-resize');
  await page.mouse.move(x + header + 40, y + 38);
  await expect(grid).toHaveCSS('cursor', 'auto');
  const spacer = grid.locator('.worksheet-spacer');
  const spacerWidth = () => spacer.evaluate(element => Number.parseFloat((element as HTMLElement).style.width));
  const spacerHeight = () => spacer.evaluate(element => Number.parseFloat((element as HTMLElement).style.height));
  const baseWidth = await spacerWidth();
  const baseHeight = await spacerHeight();
  await page.mouse.click(x + header + 40, y + 10);
  await page.keyboard.down('Shift');
  await page.mouse.click(x + header + 96 + 40, y + 10);
  await page.keyboard.up('Shift');
  await page.mouse.move(x + columnEdge(1) - 1, y + 10);
  await expect(grid).toHaveCSS('cursor', 'col-resize');
  await page.mouse.down();
  await page.mouse.move(x + columnEdge(1) + 29, y + 10);
  await page.mouse.up();
  await expect.poll(spacerWidth).toBeGreaterThan(baseWidth + 40);
  await expect.poll(spacerWidth).toBeLessThan(baseWidth + 80);
  await page.getByRole('button', { name: 'Undo' }).click();
  await expect.poll(async () => Math.abs(await spacerWidth() - baseWidth)).toBeLessThan(2);

  await author(page, 'B1', 'An entry long enough to make its column substantially wider');
  await page.mouse.dblclick(x + columnEdge(2) - 1, y + 10);
  await expect.poll(() => spacer.evaluate(element => element.getBoundingClientRect().width)).toBeGreaterThan(baseWidth);
  await page.getByRole('button', { name: 'Undo' }).click();
  await page.mouse.click(x + header + 96 + 40, y + 10, { button: 'right' });
  await page.getByRole('group', { name: 'Structure commands' }).getByRole('button', { name: 'Hide Columns', exact: true }).click();
  await go(page, 'A1');
  await grid.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C1');
  await page.mouse.click(x + header + 96 + 40, y + 10, { button: 'right' });
  await page.getByRole('group', { name: 'Structure commands' }).getByRole('button', { name: 'Unhide Columns' }).click();
  await go(page, 'B1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue(/An entry long enough/);
  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Row Height…', exact: true }).click();
  const sizeDialog = page.getByRole('dialog', { name: 'Row Height', exact: true });
  await expect(sizeDialog.getByRole('button')).toHaveText(['OK', 'Cancel']);
  const size = sizeDialog.getByLabel('Size in pixels');
  await expect(size).toHaveCSS('appearance', 'textfield');
  await size.fill('44');
  await sizeDialog.getByRole('button', { name: 'OK' }).click();
  await expect.poll(spacerHeight).toBeGreaterThan(baseHeight + 14);
  await expect.poll(spacerHeight).toBeLessThan(baseHeight + 22);
});

test('reorders sheet tabs by drag and drop and supports atomic Undo/Redo', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  await page.getByRole('button', { name: 'New sheet' }).click();
  await page.getByRole('button', { name: 'New sheet' }).click();

  const tabStrip = page.locator('.sheet-tabs');
  const tabNames = () => tabStrip.locator('[data-sheet-tab]').evaluateAll(nodes => nodes.map(n => n.textContent));
  await expect.poll(tabNames).toEqual(['Sheet1', 'Sheet2', 'Sheet3']);

  const sheet3 = tabStrip.locator('[data-sheet-tab]', { hasText: 'Sheet3' });
  const sheet1 = tabStrip.locator('[data-sheet-tab]', { hasText: 'Sheet1' });
  const box3 = (await sheet3.boundingBox())!;
  const box1 = (await sheet1.boundingBox())!;

  // Drag Sheet3 before Sheet1.
  await page.mouse.move(box3.x + box3.width / 2, box3.y + box3.height / 2);
  await page.mouse.down();
  await page.mouse.move(box1.x + 4, box1.y + box1.height / 2, { steps: 10 });
  await expect(sheet1).toHaveAttribute('data-drop-before', 'true');
  await page.mouse.up();
  await expect.poll(tabNames).toEqual(['Sheet3', 'Sheet1', 'Sheet2']);
  await expect(sheet3).toHaveAttribute('aria-current', 'true');

  // Drag Sheet1 to the end (past Sheet2's right half).
  const box1After = (await sheet1.boundingBox())!;
  const sheet2 = tabStrip.locator('[data-sheet-tab]', { hasText: 'Sheet2' });
  const box2After = (await sheet2.boundingBox())!;
  await page.mouse.move(box1After.x + box1After.width / 2, box1After.y + box1After.height / 2);
  await page.mouse.down();
  await page.mouse.move(box2After.x + box2After.width - 4, box2After.y + box2After.height / 2, { steps: 10 });
  await expect(sheet2).toHaveAttribute('data-drop-after', 'true');
  await page.mouse.up();
  await expect.poll(tabNames).toEqual(['Sheet3', 'Sheet2', 'Sheet1']);

  // Undo and Redo restore sheet order atomically.
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect.poll(tabNames).toEqual(['Sheet3', 'Sheet1', 'Sheet2']);
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect.poll(tabNames).toEqual(['Sheet1', 'Sheet2', 'Sheet3']);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect.poll(tabNames).toEqual(['Sheet3', 'Sheet1', 'Sheet2']);
});

test('resizes sheet tab strip and horizontal scrollbar with splitter and syncs horizontal scrolling', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  for (let i = 0; i < 4; i++) {
    await page.getByRole('button', { name: 'New sheet', exact: true }).click();
  }
  await expect(page.locator('[data-sheet-tab]')).toHaveCount(5);

  const pane = page.locator('.sheet-tabs-pane');
  const splitter = page.locator('.sheet-strip-splitter');
  const initialWidth = (await pane.boundingBox())!.width;
  const splitterBox = (await splitter.boundingBox())!;

  // Drag splitter left so tabs overflow and show the "…" button.
  await page.mouse.move(splitterBox.x + splitterBox.width / 2, splitterBox.y + splitterBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(splitterBox.x - 420, splitterBox.y + splitterBox.height / 2, { steps: 10 });
  await page.mouse.up();

  await expect.poll(async () => (await pane.boundingBox())!.width).toBeLessThan(initialWidth - 150);
  await expect(splitter).toHaveAttribute('data-manual', 'true');
  await expect(page.getByRole('button', { name: 'More sheets', exact: true })).toBeVisible();

  // Right-click splitter menu resets to automatic width.
  await splitter.click({ button: 'right' });
  const autoItem = page.getByRole('menuitemcheckbox', { name: 'Auto-size tabs & scrollbar' });
  await expect(autoItem).toBeEnabled();
  await autoItem.click();
  await expect(splitter).not.toHaveAttribute('data-manual', 'true');
  await expect.poll(async () => (await pane.boundingBox())!.width).toBeCloseTo(initialWidth, 0);

  // Drag splitter away, then drag back near natural end to magnetically snap to automatic.
  const splitterBox2 = (await splitter.boundingBox())!;
  await page.mouse.move(splitterBox2.x + splitterBox2.width / 2, splitterBox2.y + splitterBox2.height / 2);
  await page.mouse.down();
  await page.mouse.move(splitterBox2.x + 120, splitterBox2.y + splitterBox2.height / 2, { steps: 6 });
  await expect(splitter).toHaveAttribute('data-manual', 'true');
  await page.mouse.move(splitterBox2.x + 4, splitterBox2.y + splitterBox2.height / 2, { steps: 6 });
  await page.mouse.up();
  await expect(splitter).not.toHaveAttribute('data-manual', 'true');

  // Double-click splitter keeps/resets automatic width.
  await splitter.dblclick();
  await expect.poll(async () => (await pane.boundingBox())!.width).toBeCloseTo(initialWidth, 0);

  // Dragging the horizontal scrollbar thumb to the right end must NOT resize the thumb mid-drag.
  const grid = page.getByRole('grid');
  await grid.focus();
  const thumb = page.locator('.h-scrollbar-thumb');
  const track = page.locator('.h-scrollbar-track');
  const thumbBoxBefore = (await thumb.boundingBox())!;
  const trackBox = (await track.boundingBox())!;
  const scrollWidthBeforeDrag = await grid.evaluate(node => node.scrollWidth);
  await page.mouse.move(thumbBoxBefore.x + thumbBoxBefore.width / 2, thumbBoxBefore.y + thumbBoxBefore.height / 2);
  await page.mouse.down();
  await page.mouse.move(trackBox.x + trackBox.width, thumbBoxBefore.y + thumbBoxBefore.height / 2, { steps: 6 });
  const thumbBoxAtEnd = (await thumb.boundingBox())!;
  expect(Math.abs(thumbBoxAtEnd.width - thumbBoxBefore.width)).toBeLessThanOrEqual(1);
  expect(await grid.evaluate(node => node.scrollWidth)).toBe(scrollWidthBeforeDrag);
  await page.mouse.up();
  await expect(grid).toBeFocused();

  // Clicking the right arrow at the end expands further past content and scrolls right.
  const scrollLeftAtEnd = await grid.evaluate(node => node.scrollLeft);
  await page.getByRole('button', { name: 'Scroll right', exact: true }).dispatchEvent('mousedown');
  await page.getByRole('button', { name: 'Scroll right', exact: true }).dispatchEvent('pointerup');
  await expect.poll(() => grid.evaluate(node => node.scrollWidth)).toBeGreaterThan(scrollWidthBeforeDrag);
  await expect.poll(() => grid.evaluate(node => node.scrollLeft)).toBeGreaterThan(scrollLeftAtEnd);
  await expect(grid).toBeFocused();
});
