import { expect, test } from '@playwright/test';

const appUrl = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

test('Draw tab freehand ink, Eraser, Lasso, contextual Shape Format, Context Menu, Format Ink side panel, and .exlt persistence', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // 1. Open Draw tab and verify tool buttons
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Select', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Lasso Select', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Eraser', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Red Pen', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Highlighter', exact: true })).toBeVisible();

  // 2. Draw a stroke with Red Pen
  await page.getByRole('button', { name: 'Red Pen', exact: true }).click();
  const overlay = page.locator('.ink-overlay[data-ink-tool]');
  await expect(overlay).toHaveAttribute('data-ink-tool', 'pen');
  const box = (await overlay.boundingBox())!;

  await page.mouse.move(box.x + 120, box.y + 100);
  await page.mouse.down();
  await page.mouse.move(box.x + 220, box.y + 140, { steps: 6 });
  await page.mouse.up();

  const strokes = page.locator('.ink-stroke-group');
  await expect(strokes).toHaveCount(1);

  // 3. Draw a second stroke with Highlighter
  await page.getByRole('button', { name: 'Highlighter', exact: true }).click();
  await page.mouse.move(box.x + 130, box.y + 200);
  await page.mouse.down();
  await page.mouse.move(box.x + 250, box.y + 220, { steps: 6 });
  await page.mouse.up();
  await expect(strokes).toHaveCount(2);

  // 4. Undo & Redo
  await page.keyboard.press('Control+z');
  await expect(strokes).toHaveCount(1);
  await page.keyboard.press('Control+y');
  await expect(strokes).toHaveCount(2);

  // 5. Switch to Select mode (via Escape) and select first ink stroke -> Shape Format ribbon opens!
  await page.keyboard.press('Escape');
  await expect(overlay).toHaveAttribute('data-ink-tool', 'select');

  await page.locator('[data-ink-hit]').first().click({ force: true });
  const selBox = page.locator('.ink-selection-box');
  await expect(selBox).toBeVisible();

  const shapeFormatTab = page.getByRole('tab', { name: 'Shape Format', exact: true });
  await expect(shapeFormatTab).toBeVisible();
  await expect(shapeFormatTab).toHaveAttribute('aria-selected', 'true');
  await expect(shapeFormatTab).toHaveClass(/ribbon-tab-contextual/);

  // Shape Fill & Edit Shape are disabled for ink; Shape Outline & Size are enabled
  await expect(page.getByRole('button', { name: 'Shape Fill', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Edit Shape', exact: true })).toBeDisabled();
  const shapeOutlineBtn = page.getByRole('button', { name: 'Shape Outline', exact: true });
  await expect(shapeOutlineBtn).toBeEnabled();

  // Change ink color via Shape Outline
  await shapeOutlineBtn.click();
  const outlinePalette = page.getByRole('menu', { name: 'Shape Outline', exact: true });
  await expect(outlinePalette).toBeVisible();
  await outlinePalette.getByRole('button', { name: 'Color #0070C0', exact: true }).click();

  const firstStrokePath = strokes.first().locator('path').first();
  await expect(firstStrokePath).toHaveAttribute('stroke', '#0070C0');

  // 6. Right-click ink -> Context Menu (Cut, Copy, Bring to Front, Send to Back, Save as Picture..., View Alt Text..., Size and Properties..., Format Ink..., Delete)
  await selBox.click({ button: 'right' });
  const ctxMenu = page.getByRole('menu', { name: 'Ink context menu' });
  await expect(ctxMenu).toBeVisible();
  for (const label of [
    'Cut',
    'Copy',
    'Bring to Front',
    'Send to Back',
    'Save as Picture...',
    'View Alt Text...',
    'Size and Properties...',
    'Format Ink...',
    'Delete',
  ]) {
    await expect(ctxMenu.getByRole('menuitem', { name: label, exact: true })).toBeVisible();
  }

  // Test Save as Picture... triggers a PNG download
  const [pngDownload] = await Promise.all([
    page.waitForEvent('download'),
    ctxMenu.getByRole('menuitem', { name: 'Save as Picture...', exact: true }).click(),
  ]);
  expect(pngDownload.suggestedFilename()).toMatch(/\.png$/i);

  // Open Format Ink... side panel via context menu
  await selBox.click({ button: 'right' });
  await page.getByRole('menu', { name: 'Ink context menu' }).getByRole('menuitem', { name: 'Format Ink...', exact: true }).click();
  const formatPane = page.getByRole('complementary', { name: 'Format Ink' });
  await expect(formatPane).toBeVisible();
  await formatPane.getByLabel('Ink Pane Width', { exact: true }).fill('8');
  await expect(firstStrokePath).toHaveAttribute('stroke-width', '8');
  await formatPane.getByRole('button', { name: 'Close Format Ink', exact: true }).click();
  await expect(formatPane).toHaveCount(0);

  // 7. Escape restores worksheet grid focus and arrow keys move cell selection
  await page.keyboard.press('Escape');
  await expect(selBox).toHaveCount(0);
  await expect(grid).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(page.getByLabel('Name Box')).toHaveValue('B1');

  // 8. Lasso Select selects strokes
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Lasso Select', exact: true }).click();
  await page.mouse.move(box.x + 80, box.y + 70);
  await page.mouse.down();
  await page.mouse.move(box.x + 300, box.y + 70, { steps: 4 });
  await page.mouse.move(box.x + 300, box.y + 260, { steps: 4 });
  await page.mouse.move(box.x + 80, box.y + 260, { steps: 4 });
  await page.mouse.up();
  await expect(page.locator('.ink-selection-box')).toBeVisible();

  // 9. Eraser removes a stroke
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Eraser', exact: true }).click();
  await page.mouse.move(box.x + 170, box.y + 180);
  await page.mouse.down();
  await page.mouse.move(box.x + 190, box.y + 240, { steps: 6 });
  await page.mouse.up();
  await expect(strokes).toHaveCount(1);

  // 10. Save to browser workspace, reload, and reopen -> ink survives
  await page.getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(saveDialog).toBeVisible();
  await saveDialog.getByRole('textbox').fill('InkWorkbook');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toContainText('InkWorkbook');

  await page.reload();
  await page.locator('[role="grid"]').waitFor({ state: 'visible' });
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await page.getByRole('button', { name: /InkWorkbook/i }).first().click();
  await expect(strokes).toHaveCount(1);

  // 11. Draw ribbon has no Ink section (Clear Ink / Selection Pane removed)
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await expect(page.getByRole('group', { name: 'Drawing Tools', exact: true })).toBeVisible();
  await expect(page.getByRole('group', { name: 'Ink', exact: true })).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Clear Ink', exact: true })).toHaveCount(0);
});

test('ink corner resize handles & aspect lock, unified z-order with chart, chart context icons, and Ctrl mixed selection -> Shape Format', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // Seed small data and insert a chart
  await grid.focus();
  await page.keyboard.type('Cat');
  await page.keyboard.press('Tab');
  await page.keyboard.type('Val');
  await page.keyboard.press('Enter');
  await page.keyboard.type('A');
  await page.keyboard.press('Tab');
  await page.keyboard.type('10');
  await page.keyboard.press('Enter');

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).first().click();

  const chartFrame = page.locator('.chart-frame').first();
  await expect(chartFrame).toBeVisible();

  // Draw an overlapping ink stroke over the chart area
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Red Pen', exact: true }).click();
  const drawSurface = page.locator('.ink-overlay[data-ink-tool]');
  const chartBox = (await chartFrame.boundingBox())!;

  await page.mouse.move(chartBox.x + 20, chartBox.y + 20);
  await page.mouse.down();
  await page.mouse.move(chartBox.x + chartBox.width + 60, chartBox.y + 60, { steps: 6 });
  await page.mouse.up();

  const inkLayer = page.locator('.ink-stroke-layer').first();
  await expect(inkLayer).toBeVisible();

  // Select ink and inspect 8 corner/edge .figure-handle resize handles + aspect-locked corner resize
  await page.keyboard.press('Escape');
  await page.locator('[data-ink-hit]').first().click({ force: true });
  const selBox = page.locator('.ink-selection-box');
  await expect(selBox).toBeVisible();

  const handles = selBox.locator('.figure-handle');
  await expect(handles).toHaveCount(8);
  const brHandle = selBox.locator('.figure-handle.bottom-right');
  await expect(brHandle).toHaveCSS('cursor', 'nwse-resize');

  const beforeBox = (await selBox.boundingBox())!;
  const beforeRatio = beforeBox.width / beforeBox.height;
  const brBox = (await brHandle.boundingBox())!;
  await page.mouse.move(brBox.x + brBox.width / 2, brBox.y + brBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(brBox.x + 60, brBox.y + 15, { steps: 4 });
  await page.mouse.up();
  const afterBox = (await selBox.boundingBox())!;
  expect(afterBox.width).toBeGreaterThan(beforeBox.width + 20);
  const afterRatio = afterBox.width / afterBox.height;
  expect(Math.abs(afterRatio - beforeRatio)).toBeLessThan(0.15);

  // Unified z-order: ink starts above chart, Send to Back puts ink below chart
  const inkZBefore = Number(await inkLayer.evaluate(el => getComputedStyle(el).zIndex));
  const chartZBefore = Number(await chartFrame.evaluate(el => getComputedStyle(el).zIndex));
  expect(inkZBefore).toBeGreaterThan(chartZBefore);

  await selBox.click({ button: 'right' });
  await page.getByRole('menu', { name: 'Ink context menu' }).getByRole('menuitem', { name: 'Send to Back', exact: true }).click();

  const inkZAfterBack = Number(await inkLayer.evaluate(el => getComputedStyle(el).zIndex));
  const chartZAfterBack = Number(await chartFrame.evaluate(el => getComputedStyle(el).zIndex));
  expect(inkZAfterBack).toBeLessThan(chartZAfterBack);

  // Plain-clicking the chart deselects ink and opens Chart Design/Format
  await chartFrame.click({ position: { x: 20, y: 20 } });
  await expect(selBox).toHaveCount(0);
  await expect(chartFrame).toHaveClass(/selected/);
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toBeVisible();

  // Right-click chart -> verify all menu items have SVG icons
  await chartFrame.click({ button: 'right', position: { x: 20, y: 20 } });
  const chartMenu = page.getByRole('menu', { name: 'Chart context menu' });
  await expect(chartMenu).toBeVisible();
  const menuItems = chartMenu.locator('[role="menuitem"]:not(.context-menu-split-arrow)');
  const itemCount = await menuItems.count();
  expect(itemCount).toBeGreaterThan(5);
  await expect(chartMenu.locator('.ribbon-flyout-glyph svg')).toHaveCount(itemCount);
  await page.keyboard.press('Escape');

  // Ctrl+click exposed ink tip while chart is selected -> BOTH stay selected, and ONLY Shape Format contextual tab shows
  const inkHitBox = (await inkLayer.locator('[data-ink-hit]').boundingBox())!;
  const inkTipX = inkHitBox.x + inkHitBox.width - 8;
  const inkTipY = inkHitBox.y + inkHitBox.height - 8;
  await page.keyboard.down('Control');
  await page.mouse.click(inkTipX, inkTipY);
  await page.keyboard.up('Control');
  await expect(chartFrame).toHaveClass(/selected/);
  await expect(selBox).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Shape Format', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Shape Format', exact: true })).toHaveAttribute('aria-selected', 'true');
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toHaveCount(0);
  await expect(page.getByRole('tab', { name: 'Format', exact: true })).toHaveCount(0);

  // Plain-clicking chart from mixed selection clears ink and restores Chart Design
  await chartFrame.click({ position: { x: 20, y: 20 } });
  await expect(selBox).toHaveCount(0);
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toBeVisible();

  // Select ink first, then Ctrl+click chart -> BOTH stay selected and ONLY Shape Format shows
  await page.mouse.click(inkTipX, inkTipY);
  await expect(selBox).toBeVisible();
  await expect(chartFrame).not.toHaveClass(/selected/);
  await chartFrame.click({ position: { x: 20, y: 20 }, modifiers: ['Control'] });
  await expect(selBox).toBeVisible();
  await expect(chartFrame).toHaveClass(/selected/);
  await expect(page.getByRole('tab', { name: 'Shape Format', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toHaveCount(0);
  void drawSurface;
});

test('chart Arrange context menu icons, mixed Selection context menu, Align Left, and Excel rotation+grouping rules', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  await grid.focus();
  await page.keyboard.type('Item');
  await page.keyboard.press('Tab');
  await page.keyboard.type('Val');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Alpha');
  await page.keyboard.press('Tab');
  await page.keyboard.type('12');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Beta');
  await page.keyboard.press('Tab');
  await page.keyboard.type('24');
  await page.keyboard.press('Enter');

  // Insert Chart
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).first().click();
  const chartFrame = page.locator('.chart-frame').first();
  await expect(chartFrame).toBeVisible();

  // Chart context menu shows Group, split Bring to Front options, split Send to Back options with icons, plus Cut/Copy/Paste
  await chartFrame.click({ button: 'right', position: { x: 20, y: 20 } });
  const chartMenu = page.getByRole('menu', { name: 'Chart context menu' });
  await expect(chartMenu).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Group', exact: true })).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Bring to Front', exact: true })).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Bring to Front options', exact: true })).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Send to Back', exact: true })).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Send to Back options', exact: true })).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'Copy', exact: true })).toBeVisible();

  // Copy Chart & Paste Chart -> duplicates chart cleanly
  await chartMenu.getByRole('menuitem', { name: 'Copy', exact: true }).click();
  await chartFrame.click({ button: 'right', position: { x: 20, y: 20 } });
  await expect(page.getByRole('menu', { name: 'Chart context menu' }).getByRole('menuitem', { name: 'Paste', exact: true })).toBeEnabled();
  await page.getByRole('menu', { name: 'Chart context menu' }).getByRole('menuitem', { name: 'Paste', exact: true }).click();
  await expect(page.locator('.chart-frame')).toHaveCount(2);
  await page.keyboard.press('Delete');
  await expect(page.locator('.chart-frame')).toHaveCount(1);

  // Insert a Rectangle shape away from chart
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const shapesGallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await expect(shapesGallery).toBeVisible();
  await shapesGallery.getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  const chartBox = (await chartFrame.boundingBox())!;
  await page.mouse.move(chartBox.x + chartBox.width + 60, chartBox.y + 20);
  await page.mouse.down();
  await page.mouse.move(chartBox.x + chartBox.width + 180, chartBox.y + 110, { steps: 5 });
  await page.mouse.up();
  const shapeObj = page.locator('.drawing-object[data-drawing-kind="shape"]').first();
  await expect(shapeObj).toBeVisible();

  // Ctrl+select Chart + Shape -> ONLY Shape Format shows, Align Left aligns both, Rotate is enabled and rotates Shape only
  await page.keyboard.down('Control');
  await chartFrame.click({ position: { x: 20, y: 250 } });
  await page.keyboard.up('Control');
  await expect(chartFrame).toHaveClass(/selected/);
  await expect(shapeObj).toHaveClass(/selected/);
  await expect(page.getByRole('tab', { name: 'Shape Format', exact: true })).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Chart Design', exact: true })).toHaveCount(0);

  // Align Left -> aligns Shape's X to Chart's X
  await page.getByRole('button', { name: 'Align', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Align Left', exact: true }).click();
  const alignedChartBox = (await chartFrame.boundingBox())!;
  const alignedShapeBox = (await shapeObj.boundingBox())!;
  expect(Math.abs(alignedShapeBox.x - alignedChartBox.x)).toBeLessThan(3);

  const rotateBtn = page.getByRole('button', { name: 'Rotate', exact: true });
  await expect(rotateBtn).toBeEnabled();
  await rotateBtn.click();
  await page.getByRole('menuitem', { name: 'Rotate Right 90°', exact: true }).click();
  await expect(shapeObj).toHaveAttribute('style', /rotate\(90deg\)/);
  await expect(chartFrame).not.toHaveAttribute('style', /rotate/);

  // Right-click mixed selection -> shows unified Selection context menu with Cut, Copy, Paste, Group, Bring to Front, Send to Back, Delete
  await shapeObj.click({ button: 'right' });
  const mixedMenu = page.getByRole('menu', { name: 'Selection context menu' });
  await expect(mixedMenu).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Cut', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Copy', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Paste', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Group', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Bring to Front', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Send to Back', exact: true })).toBeVisible();
  await expect(mixedMenu.getByRole('menuitem', { name: 'Delete', exact: true })).toBeVisible();
  await page.keyboard.press('Escape');

  // Group Chart + Shape -> unified group frame appears WITHOUT rotation handle, Rotate is disabled
  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group', exact: true }).click();
  const groupFrame = page.locator('.drawing-group-frame');
  await expect(groupFrame).toBeVisible();
  await expect(groupFrame.locator('.drawing-rotate-handle')).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Rotate', exact: true })).toBeDisabled();

  // Resizing group updates both Chart and Shape width
  const brGroup = groupFrame.locator('.figure-handle.bottom-right');
  const brBox = (await brGroup.boundingBox())!;
  const chartWBefore = (await chartFrame.boundingBox())!.width;
  await page.mouse.move(brBox.x + brBox.width / 2, brBox.y + brBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(brBox.x + 80, brBox.y + 40, { steps: 5 });
  await page.mouse.up();
  const chartWAfter = (await chartFrame.boundingBox())!.width;
  expect(chartWAfter).toBeGreaterThan(chartWBefore + 40);

  // Clicking elsewhere then clicking Chart selects whole group together
  await page.getByRole('grid').click({ position: { x: 60, y: 500 } });
  await expect(groupFrame).toHaveCount(0);
  await chartFrame.click({ position: { x: 20, y: 250 } });
  await expect(groupFrame).toBeVisible();
  await expect(shapeObj).toHaveClass(/selected/);

  // Ungroup re-enables Rotate
  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Ungroup', exact: true }).click();
  await expect(groupFrame).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Rotate', exact: true })).toBeEnabled();
});

test('Ink selection rectangle rotates like a shape with numeric Rotation (°), Format Ink transparency commits smoothly, and grouped charts drag smoothly', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // 1. Draw an ink stroke and select it
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Red Pen', exact: true }).click();
  const overlay = page.locator('.ink-overlay[data-ink-tool]');
  const overlayBox = (await overlay.boundingBox())!;
  await page.mouse.move(overlayBox.x + 120, overlayBox.y + 120);
  await page.mouse.down();
  await page.mouse.move(overlayBox.x + 280, overlayBox.y + 160, { steps: 6 });
  await page.mouse.up();

  await page.keyboard.press('Escape');
  await page.locator('[data-ink-hit]').first().click({ force: true });
  const selBox = page.locator('.ink-selection-box');
  await expect(selBox).toBeVisible();

  // 2. Open Format Ink -> Size and Properties, verify numeric Rotation (°) and mouse rotation of selection box
  await selBox.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'Size and Properties...', exact: true }).click();
  const formatInkPane = page.getByRole('complementary', { name: 'Format Ink' });
  await expect(formatInkPane).toBeVisible();
  const inkRotInput = formatInkPane.getByRole('spinbutton', { name: 'Format Ink Rotation', exact: true });
  await expect(inkRotInput).toHaveValue('0');

  // Drag rotate handle 90deg clockwise around box center
  const selRect = (await selBox.boundingBox())!;
  const selCenter = { x: selRect.x + selRect.width / 2, y: selRect.y + selRect.height / 2 };
  const rotateHandleBox = (await selBox.locator('[data-ink-rotate]').boundingBox())!;
  await page.mouse.move(rotateHandleBox.x + rotateHandleBox.width / 2, rotateHandleBox.y + rotateHandleBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(selCenter.x + 120, selCenter.y, { steps: 6 });
  await page.mouse.up();

  await expect(selBox).toHaveAttribute('data-ink-rotation', '90');
  await expect(selBox).toHaveAttribute('style', /rotate\(90deg\)/);
  await expect(inkRotInput).toHaveValue('90');

  // Edit numeric Rotation (°) input directly -> selection box and SVG group rotate
  await inkRotInput.fill('45');
  await expect(selBox).toHaveAttribute('data-ink-rotation', '45');
  await expect(selBox).toHaveAttribute('style', /rotate\(45deg\)/);
  const strokeGroup = page.locator('.ink-stroke-group').first();
  await expect(strokeGroup).toHaveAttribute('transform', /rotate\(45 /);

  // 3. Switch to Ink & Line and adjust Transparency slider -> commits cleanly
  await formatInkPane.getByRole('tab', { name: 'Ink & Line', exact: true }).click();
  const transparencySlider = formatInkPane.getByRole('slider', { name: 'Ink Pane Transparency', exact: true });
  await transparencySlider.fill('40');
  await expect(strokeGroup).toHaveCSS('opacity', '0.6');
  await expect(formatInkPane).toContainText('Transparency (40%)');

  await formatInkPane.getByRole('button', { name: 'Close Format Ink', exact: true }).click();
  await selBox.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'Format Ink...', exact: true }).click();
  await expect(page.getByRole('complementary', { name: 'Format Ink' })).toContainText('Transparency (40%)');
  await page.getByRole('complementary', { name: 'Format Ink' }).getByRole('button', { name: 'Close Format Ink', exact: true }).click();

  // 4. Insert a Rectangle shape and change Format Shape Fill Color
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await page.mouse.move(overlayBox.x + 420, overlayBox.y + 80);
  await page.mouse.down();
  await page.mouse.move(overlayBox.x + 540, overlayBox.y + 170, { steps: 4 });
  await page.mouse.up();
  const shapeObj = page.locator('.drawing-object[data-drawing-kind="shape"]').first();
  await expect(shapeObj).toBeVisible();
  await shapeObj.click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
  const shapePane = page.getByRole('complementary', { name: 'Format Shape' });
  await expect(shapePane).toBeVisible();
  const fillColorInput = shapePane.getByLabel('Shape Pane Fill Color', { exact: true });
  await fillColorInput.fill('#ff0000');
  await expect(shapeObj.locator('svg.drawing-shape-svg path').first()).toHaveAttribute('fill', '#FF0000');
  await shapePane.getByRole('button', { name: 'Close Format Shape', exact: true }).click();

  // 5. Enter data, create two charts, group them, and drag smoothly via CSS var preview
  await page.getByRole('grid').click({ position: { x: 100, y: 40 } });
  await page.keyboard.type('Alpha');
  await page.keyboard.press('Tab');
  await page.keyboard.type('10');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Beta');
  await page.keyboard.press('Tab');
  await page.keyboard.type('25');
  await page.keyboard.press('Enter');

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Insert Column or Bar Chart', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).first().click();
  const chart1 = page.locator('.chart-frame').first();
  await expect(chart1).toBeVisible();

  // Chart context menu shows View Alt Text... directly above Format Chart Area... and opens right-hand Format Chart pane
  await chart1.click({ button: 'right', position: { x: 20, y: 20 } });
  const chartMenu = page.getByRole('menu', { name: 'Chart context menu' });
  await expect(chartMenu).toBeVisible();
  await expect(chartMenu.getByRole('menuitem', { name: 'View Alt Text...', exact: true })).toBeVisible();
  await chartMenu.getByRole('menuitem', { name: 'View Alt Text...', exact: true }).click();
  const chartFormatPane = page.getByRole('complementary', { name: 'Format Chart' });
  await expect(chartFormatPane).toBeVisible();
  const chartAltDesc = chartFormatPane.getByLabel('Chart Alt Text Description', { exact: true });
  await expect(chartAltDesc).toBeVisible();
  await expect(chartAltDesc).toBeFocused();
  await chartAltDesc.fill('Sales column chart summary');
  await chartAltDesc.blur();
  await chartFormatPane.getByRole('button', { name: 'Close Format pane', exact: true }).click();

  // Highlighter default color is bright green (#00FF00) and renders rectangular chisel-tip geometry
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Highlighter', exact: true }).click();
  await page.mouse.move(overlayBox.x + 120, overlayBox.y + 420);
  await page.mouse.down();
  await page.mouse.move(overlayBox.x + 260, overlayBox.y + 420, { steps: 4 });
  await page.mouse.up();
  await expect(page.locator('.ink-stroke-group path[data-ink-chisel="true"]').last()).toHaveAttribute('fill', '#00FF00');
  await page.keyboard.press('Escape');

  await chart1.click({ button: 'right', position: { x: 20, y: 20 } });
  await page.getByRole('menu', { name: 'Chart context menu' }).getByRole('menuitem', { name: 'Copy', exact: true }).click();
  await chart1.click({ button: 'right', position: { x: 20, y: 20 } });
  await page.getByRole('menu', { name: 'Chart context menu' }).getByRole('menuitem', { name: 'Paste', exact: true }).click();
  await expect(page.locator('.chart-frame')).toHaveCount(2);
  const chart2 = page.locator('.chart-frame').nth(1);

  await chart1.click({ position: { x: 10, y: 10 } });
  await page.keyboard.down('Control');
  await chart2.click({ position: { x: 20, y: 20 } });
  await page.keyboard.up('Control');

  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group', exact: true }).click();
  await expect(page.locator('.drawing-group-frame')).toBeVisible();

  const before1 = (await chart1.boundingBox())!;
  const before2 = (await chart2.boundingBox())!;
  const dragStart = { x: before1.x + 40, y: before1.y + 16 };
  await page.mouse.move(dragStart.x, dragStart.y);
  await page.mouse.down();
  await page.mouse.move(dragStart.x + 80, dragStart.y + 60, { steps: 6 });
  // Mid-drag CSS transform variable preview is active on the floating layer
  const floatingLayer = page.locator('.worksheet-floating-layer');
  await expect(floatingLayer).toHaveAttribute('data-floating-dragging', 'true');
  await page.mouse.up();

  await expect(floatingLayer).not.toHaveAttribute('data-floating-dragging', 'true');
  const after1 = (await chart1.boundingBox())!;
  const after2 = (await chart2.boundingBox())!;
  expect(after1.x - before1.x).toBeGreaterThan(60);
  expect(after1.y - before1.y).toBeGreaterThan(40);
  expect(after2.x - before2.x).toBeGreaterThan(60);
  expect(after2.y - before2.y).toBeGreaterThan(40);
});

test('Review -> Ink -> Hide Ink menu toggles ink visibility and deletes ink on sheet or workbook', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // 1. Verify Ink group appears right of Protect on Review tab, uses the two-part split button, clears the legend, and delete items are disabled when empty
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  const reviewPanel = page.locator('.ribbon-panel:not([hidden])');
  await expect(reviewPanel.locator('> fieldset > legend')).toHaveText(['Comments', 'Protect', 'Ink']);

  const inkGroup = reviewPanel.locator('.review-ink-ribbon');
  const splitBox = (await inkGroup.locator('.ribbon-split-large').boundingBox())!;
  const inkLegendBox = (await inkGroup.locator('> legend').boundingBox())!;
  expect(splitBox.y + splitBox.height).toBeLessThanOrEqual(inkLegendBox.y);

  const hideInkToggle = page.getByRole('button', { name: 'Hide Ink', exact: true });
  const hideInkTrigger = page.getByRole('button', { name: 'Hide Ink options', exact: true });
  await expect(hideInkToggle).toHaveAttribute('aria-pressed', 'false');
  await hideInkTrigger.click();
  const menu = page.getByRole('menu', { name: 'Hide Ink options', exact: true });
  await expect(menu).toBeVisible();
  await expect(menu.getByRole('menuitemcheckbox', { name: 'Hide Ink', exact: true })).toBeEnabled();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink on Sheet', exact: true })).toBeDisabled();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink in Workbook', exact: true })).toBeDisabled();
  await page.keyboard.press('Escape');

  // 2. Draw a stroke on Sheet1
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Red Pen', exact: true }).click();
  const overlay = page.locator('.ink-overlay[data-ink-tool]');
  const box = (await overlay.boundingBox())!;
  await page.mouse.move(box.x + 120, box.y + 100);
  await page.mouse.down();
  await page.mouse.move(box.x + 220, box.y + 140, { steps: 5 });
  await page.mouse.up();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);

  // 3. Add Sheet2 and draw a stroke on Sheet2
  await page.getByRole('button', { name: 'New sheet' }).click();
  await page.getByRole('tab', { name: 'Draw', exact: true }).click();
  await page.getByRole('button', { name: 'Red Pen', exact: true }).click();
  const overlay2 = page.locator('.ink-overlay[data-ink-tool]');
  const box2 = (await overlay2.boundingBox())!;
  await page.mouse.move(box2.x + 150, box2.y + 120);
  await page.mouse.down();
  await page.mouse.move(box2.x + 260, box2.y + 160, { steps: 5 });
  await page.mouse.up();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);

  // 4. Click upper Hide Ink switch -> hides ink overlay, sets aria-pressed, preserves grid focus
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('textbox', { name: 'Name box' }).fill('A1');
  await page.getByRole('textbox', { name: 'Name box' }).press('Enter');
  await hideInkToggle.click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(0);
  await expect(hideInkToggle).toHaveAttribute('aria-pressed', 'true');

  // Grid focus is preserved so ArrowRight moves A1 -> B1
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');

  // Open lower menu -> Hide Ink checkbox reflects active state; clicking it toggles ink back on
  await hideInkTrigger.click();
  await expect(menu.getByRole('menuitemcheckbox', { name: 'Hide Ink', exact: true })).toHaveAttribute('aria-checked', 'true');
  await menu.getByRole('menuitemcheckbox', { name: 'Hide Ink', exact: true }).click();
  await expect(hideInkToggle).toHaveAttribute('aria-pressed', 'false');
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);

  // 5. Delete All Ink on Sheet removes only Sheet2's ink; Sheet1 keeps its ink
  await hideInkTrigger.click();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink on Sheet', exact: true })).toBeEnabled();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink in Workbook', exact: true })).toBeEnabled();
  await menu.getByRole('menuitem', { name: 'Delete All Ink on Sheet', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(0);

  await hideInkTrigger.click();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink on Sheet', exact: true })).toBeDisabled();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink in Workbook', exact: true })).toBeEnabled();
  await page.keyboard.press('Escape');

  // Undo restores Sheet2's ink
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);

  // 6. Delete All Ink in Workbook removes ink from both sheets in one undo step
  await hideInkTrigger.click();
  await menu.getByRole('menuitem', { name: 'Delete All Ink in Workbook', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(0);

  await hideInkTrigger.click();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink on Sheet', exact: true })).toBeDisabled();
  await expect(menu.getByRole('menuitem', { name: 'Delete All Ink in Workbook', exact: true })).toBeDisabled();
  await page.keyboard.press('Escape');

  // Verify Sheet1 is also cleared
  await page.getByRole('button', { name: 'Sheet1', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(0);

  // Undo restores ink on both sheets
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);
  await page.getByRole('button', { name: 'Sheet2', exact: true }).click();
  await expect(page.locator('.ink-stroke-group')).toHaveCount(1);
});
