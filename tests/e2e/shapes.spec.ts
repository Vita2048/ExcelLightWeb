import { expect, test } from '@playwright/test';

const appUrl = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

test('insert shapes, connectors, and text boxes via Excel-style Shapes gallery and Text Box, edit text, rotate, restore grid focus, undo/redo, and persist in .exlt', async ({ page }) => {
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // Navigate to B2 first
  await grid.focus();
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('ArrowDown');
  await expect(page.getByRole('textbox', { name: 'Name Box' })).toHaveValue('B2');

  // Open Insert -> Illustrations -> Shapes gallery and verify Excel categories
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await expect(gallery).toBeVisible();

  for (const heading of [
    'Recently Used Shapes',
    'Lines',
    'Rectangles',
    'Basic Shapes',
    'Block Arrows',
    'Equation Shapes',
    'Flowchart',
    'Stars and Banners',
    'Callouts',
  ]) {
    await expect(gallery.locator('.shapes-gallery-header', { hasText: heading })).toBeVisible();
  }

  // Pick Rectangle and drag-to-draw with Shift held to lock 1:1 square proportions
  await gallery.getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await expect(gallery).toHaveCount(0);

  const gridBox = (await grid.boundingBox())!;
  const startX = gridBox.x + 150;
  const startY = gridBox.y + 80;
  await page.mouse.move(startX, startY);
  await page.mouse.down();
  await page.keyboard.down('Shift');
  await page.mouse.move(startX + 120, startY + 70);
  await expect(page.locator('.worksheet-draw-preview')).toBeVisible();
  await page.mouse.up();
  await page.keyboard.up('Shift');

  const shape1 = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(shape1).toBeVisible();
  await expect(shape1).toHaveClass(/selected/);
  await expect(page.getByRole('tab', { name: 'Picture Format', exact: true })).toHaveCount(0);

  const squareBox = (await shape1.boundingBox())!;
  expect(Math.abs(squareBox.width - squareBox.height)).toBeLessThanOrEqual(3);

  // Rotate Shape 1 via top rotation handle
  const rotateHandle = shape1.locator('[data-drawing-rotate="true"]');
  await expect(rotateHandle).toBeVisible();
  const rotBox = (await rotateHandle.boundingBox())!;
  await page.mouse.move(rotBox.x + rotBox.width / 2, rotBox.y + rotBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(rotBox.x + 60, rotBox.y + 45);
  await page.mouse.up();
  await expect(shape1).toHaveAttribute('style', /rotate\(\d+deg\)/);

  // Double-click Shape 1 to add inline text
  await shape1.dblclick();
  const shape1Editor = shape1.locator('.drawing-shape-editor');
  await expect(shape1Editor).toBeVisible();
  await shape1Editor.fill('Milestone');
  await page.keyboard.press('Escape');
  await expect(shape1Editor).toHaveCount(0);
  await expect(shape1.locator('.drawing-shape-text')).toHaveText('Milestone');

  // Insert Line Arrow connector by clicking on the sheet, then drag its end handle
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const reopenedGallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await reopenedGallery.getByRole('button', { name: 'Line Arrow', exact: true }).first().click();

  await page.mouse.click(gridBox.x + 360, gridBox.y + 100);
  const connector1 = page.locator('.drawing-object[aria-label="Straight Connector 1"]');
  await expect(connector1).toBeVisible();
  await expect(connector1).toHaveClass(/selected/);

  const endEndpoint = connector1.locator('[data-connector-endpoint="end"]');
  await expect(endEndpoint).toBeVisible();
  const beforeConnBox = (await connector1.boundingBox())!;
  const endBox = (await endEndpoint.boundingBox())!;
  await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(endBox.x + 70, endBox.y + 40);
  await page.mouse.up();
  const afterConnBox = (await connector1.boundingBox())!;
  expect(afterConnBox.width).toBeGreaterThan(beforeConnBox.width + 40);

  // Insert Text Box via Insert -> Text -> Text Box and immediately type inline text
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Text Box', exact: true }).click();
  await page.mouse.click(gridBox.x + 220, gridBox.y + 240);

  const textBox1 = page.locator('.drawing-object[aria-label="TextBox 1"]');
  await expect(textBox1).toBeVisible();
  const tbEditor = textBox1.locator('.drawing-shape-editor');
  await expect(tbEditor).toBeVisible();
  await tbEditor.fill('Revenue Note');

  // First Escape commits text and keeps TextBox selected; second Escape deselects & restores grid focus
  await page.keyboard.press('Escape');
  await expect(tbEditor).toHaveCount(0);
  await expect(textBox1).toHaveClass(/selected/);
  await expect(textBox1.locator('.drawing-shape-text')).toHaveText('Revenue Note');

  await page.keyboard.press('Escape');
  await expect(textBox1).not.toHaveClass(/selected/);
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name Box' })).toHaveValue('C2');

  // Copy & Paste TextBox via right-click context menu, then Undo/Redo
  await textBox1.click({ button: 'right' });
  const ctxMenu = page.getByRole('menu', { name: 'Drawing context menu' });
  await expect(ctxMenu).toBeVisible();
  await ctxMenu.getByRole('menuitem', { name: 'Copy', exact: true }).click();

  await textBox1.click({ button: 'right' });
  await ctxMenu.getByRole('menuitem', { name: 'Paste', exact: true }).click();
  await expect(page.locator('.drawing-object[aria-label="TextBox 2"]')).toBeVisible();

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.locator('.drawing-object[aria-label="TextBox 2"]')).toHaveCount(0);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(page.locator('.drawing-object[aria-label="TextBox 2"]')).toBeVisible();

  // Save .exlt to browser workspace and reload to verify lossless persistence
  await page.getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(saveDialog).toBeVisible();
  await saveDialog.getByRole('textbox').fill('ShapesWorkbook');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toContainText('ShapesWorkbook');

  await page.reload();
  await grid.waitFor({ state: 'visible' });
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await page.getByRole('button', { name: /ShapesWorkbook/i }).first().click();
  await expect(page.locator('.drawing-object[aria-label="Shape 1"] .drawing-shape-text')).toHaveText('Milestone');
  await expect(page.locator('.drawing-object[aria-label="Straight Connector 1"]')).toBeVisible();
  await expect(page.locator('.drawing-object[aria-label="TextBox 1"] .drawing-shape-text')).toHaveText('Revenue Note');
  await expect(page.locator('.drawing-object[aria-label="TextBox 2"] .drawing-shape-text')).toHaveText('Revenue Note');
});

test('shapes gallery hides unnecessary scrollbars, adjustment yellow handles tweak shape geometry, Home alignment moves shape text, and z-order works across pictures and shapes', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // Open Insert -> Shapes and verify no horizontal or vertical scrollbars at 900px viewport height + new shapes exist
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await expect(gallery).toBeVisible();

  const overflow = await gallery.evaluate(node => ({
    scrollW: node.scrollWidth,
    clientW: node.clientWidth,
    scrollH: node.scrollHeight,
    clientH: node.clientHeight,
  }));
  expect(overflow.scrollW).toBeLessThanOrEqual(overflow.clientW + 1);
  expect(overflow.scrollH).toBeLessThanOrEqual(overflow.clientH + 1);

  for (const label of ['Pie', 'Double Bracket', 'Arrow: Circular', 'Flowchart: Card', 'Double Wave', 'Callout: Line 2']) {
    await expect(gallery.getByRole('button', { name: label, exact: true }).first()).toBeVisible();
  }

  // Insert Arrow: Right and tweak yellow adjustment handles
  await gallery.getByRole('button', { name: 'Arrow: Right', exact: true }).first().click();
  const gridBox = (await grid.boundingBox())!;
  const arrowStartX = gridBox.x + 140;
  const arrowStartY = gridBox.y + 80;
  await page.mouse.move(arrowStartX, arrowStartY);
  await page.mouse.down();
  await page.mouse.move(arrowStartX + 180, arrowStartY + 100);
  await page.mouse.up();

  const arrowShape = page.locator('.drawing-object[aria-label="Arrow 1"]');
  await expect(arrowShape).toBeVisible();
  const adj1Handle = arrowShape.locator('[data-drawing-adjust="adj1"]');
  const adj2Handle = arrowShape.locator('[data-drawing-adjust="adj2"]');
  await expect(adj1Handle).toBeVisible();
  await expect(adj2Handle).toBeVisible();

  const arrowPath = arrowShape.locator('.drawing-shape-svg path').first();
  const dBefore = await arrowPath.getAttribute('d');
  const adj2Box = (await adj2Handle.boundingBox())!;
  const adjStartX = adj2Box.x + adj2Box.width / 2;
  const adjStartY = adj2Box.y + adj2Box.height / 2;
  await page.mouse.move(adjStartX, adjStartY);
  await page.mouse.down();
  await page.mouse.move(adjStartX - 20, adjStartY, { steps: 5 });
  const dMid = await arrowPath.getAttribute('d');
  expect(dMid).not.toBe(dBefore);
  await page.mouse.move(adjStartX - 55, adjStartY, { steps: 10 });
  const dBeforeUp = await arrowPath.getAttribute('d');
  expect(dBeforeUp).not.toBe(dMid);
  await page.mouse.up();
  const dAfter = await arrowPath.getAttribute('d');
  expect(dAfter).toBe(dBeforeUp);
  const adj2AfterBox = (await adj2Handle.boundingBox())!;
  expect(adj2AfterBox.x).toBeLessThan(adj2Box.x - 35);

  // Undo & redo adjustment change
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  expect(await arrowPath.getAttribute('d')).toBe(dBefore);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  expect(await arrowPath.getAttribute('d')).toBe(dAfter);

  // Type text inside the shape and test Home -> Alignment controls while editing AND while selected
  await arrowShape.dblclick();
  const editor = arrowShape.locator('.drawing-shape-editor');
  await expect(editor).toBeVisible();
  await editor.fill('Flow');

  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Align Left', exact: true }).click();
  await page.getByRole('button', { name: 'Top Align', exact: true }).click();
  await expect(editor).toBeVisible();
  await expect(page.getByRole('button', { name: 'Align Left', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByRole('button', { name: 'Top Align', exact: true })).toHaveAttribute('aria-pressed', 'true');

  // Escape exits editing and keeps Shape 1 selected; change alignment via Home -> Align Right / Bottom Align
  await page.keyboard.press('Escape');
  await expect(editor).toHaveCount(0);
  await page.getByRole('button', { name: 'Align Right', exact: true }).click();
  await page.getByRole('button', { name: 'Bottom Align', exact: true }).click();
  const shapeText = arrowShape.locator('.drawing-shape-text');
  await expect(shapeText).toHaveCSS('text-align', 'right');
  await expect(shapeText).toHaveCSS('justify-content', 'flex-end');

  // Insert an overlapping floating Picture over the same area and test Send Backward / Bring Forward / Bring to Front / Send to Back
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  const svgBuffer = Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="80"><rect width="120" height="80" fill="#2563eb"/></svg>',
    'utf8',
  );
  await page.getByRole('button', { name: 'Pictures', exact: true }).click();
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('menuitem', { name: 'Place over Cells' }).click(),
  ]);
  await chooser.setFiles({ name: 'overlap.svg', mimeType: 'image/svg+xml', buffer: svgBuffer });

  const pic = page.locator('.drawing-object[aria-label="Picture 1"]');
  await expect(pic).toBeVisible();

  // Drag Picture 1 so it partially overlaps Arrow 1 while leaving an exposed edge on each object
  const picBox = (await pic.boundingBox())!;
  const arrowBox = (await arrowShape.boundingBox())!;
  const arrowCenterX = arrowBox.x + arrowBox.width / 2;
  const arrowCenterY = arrowBox.y + arrowBox.height / 2;
  const picDropX = arrowCenterX + 60;
  const picDropY = arrowCenterY + 20;
  await page.mouse.move(picBox.x + picBox.width / 2, picBox.y + picBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(picDropX, picDropY, { steps: 5 });
  await page.mouse.up();

  const overlapX = arrowCenterX + 45;
  const overlapY = arrowCenterY + 15;
  const topDrawingAtOverlap = async () => page.evaluate(({ x, y }) => {
    const el = document.elementFromPoint(x, y)?.closest('.drawing-object');
    return el?.getAttribute('aria-label') ?? null;
  }, { x: overlapX, y: overlapY });

  expect(await topDrawingAtOverlap()).toBe('Picture 1');

  // Picture Format ribbon: Send Backward -> Arrow 1 becomes topmost
  await page.getByRole('button', { name: 'Send Backward', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Arrow 1');

  // Bring Forward -> Picture 1 becomes topmost again
  await page.getByRole('button', { name: 'Bring Forward', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Picture 1');

  // Context menu on Picture 1: Send to Back -> Arrow 1 becomes topmost
  await pic.click({ button: 'right', position: { x: 105, y: 40 } });
  const picMenu = page.getByRole('menu', { name: 'Picture context menu' });
  await expect(picMenu).toBeVisible();
  await picMenu.getByRole('menuitem', { name: 'Send to Back', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Arrow 1');

  // Insert two non-overlapping shapes away from the overlap so multiple shapes exist between Picture 1 and Arrow 1
  for (let i = 0; i < 2; i++) {
    await page.getByRole('tab', { name: 'Insert', exact: true }).click();
    await page.getByRole('button', { name: 'Shapes', exact: true }).click();
    await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
    await page.mouse.click(gridBox.x + 680, gridBox.y + 320 + i * 110);
  }
  await expect(page.locator('.drawing-object[aria-label="Shape 2"]')).toBeVisible();

  // Picture 1 is behind both non-overlapping shapes and Arrow 1; a single Context Submenu -> Bring Forward jumps straight above Arrow 1
  await pic.click({ button: 'right', position: { x: 105, y: 40 } });
  await expect(picMenu).toBeVisible();
  await picMenu.getByRole('menuitem', { name: 'Bring to Front options', exact: true }).hover();
  const bringSubmenu = page.getByRole('menu', { name: 'Bring to Front submenu' });
  await expect(bringSubmenu).toBeVisible();
  await bringSubmenu.getByRole('menuitem', { name: 'Bring Forward', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Picture 1');

  // Context Submenu on Picture 1 -> Send Backward jumps straight behind Arrow 1 again in one click
  await pic.click({ button: 'right', position: { x: 105, y: 40 } });
  await expect(picMenu).toBeVisible();
  await picMenu.getByRole('menuitem', { name: 'Send to Back options', exact: true }).hover();
  const sendSubmenu = page.getByRole('menu', { name: 'Send to Back submenu' });
  await expect(sendSubmenu).toBeVisible();
  await sendSubmenu.getByRole('menuitem', { name: 'Send Backward', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Arrow 1');

  // Context Submenu on Arrow 1 -> Send Backward jumps behind Picture 1 in one click
  await arrowShape.click({ button: 'right', position: { x: 10, y: 10 } });
  const shapeMenu = page.getByRole('menu', { name: 'Drawing context menu' });
  await expect(shapeMenu).toBeVisible();
  await shapeMenu.getByRole('menuitem', { name: 'Send to Back options', exact: true }).hover();
  await expect(sendSubmenu).toBeVisible();
  await sendSubmenu.getByRole('menuitem', { name: 'Send Backward', exact: true }).click();
  expect(await topDrawingAtOverlap()).toBe('Picture 1');
});

test('rotating a callout shape by 90 degrees updates resize handle cursors to match visual orientation', async ({ page }) => {
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await gallery.getByRole('button', { name: 'Callout: Rectangular', exact: true }).first().click();

  const gridBox = (await grid.boundingBox())!;
  await page.mouse.click(gridBox.x + 260, gridBox.y + 180);

  const callout = page.locator('.drawing-object.selected').first();
  await expect(callout).toBeVisible();
  await expect(callout.locator('[data-drawing-edge="top"]')).toHaveCSS('cursor', 'ns-resize');
  await expect(callout.locator('[data-drawing-edge="right"]')).toHaveCSS('cursor', 'ew-resize');
  await expect(callout.locator('[data-drawing-edge="top-left"]')).toHaveCSS('cursor', 'nwse-resize');

  await page.getByRole('tab', { name: 'Shape Format', exact: true }).click();
  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Rotate Right 90°', exact: true }).click();

  await expect(callout).toHaveAttribute('style', /rotate\(90deg\)/);
  await expect(callout.locator('[data-drawing-edge="top"]')).toHaveCSS('cursor', 'ew-resize');
  await expect(callout.locator('[data-drawing-edge="right"]')).toHaveCSS('cursor', 'ns-resize');
  await expect(callout.locator('[data-drawing-edge="top-left"]')).toHaveCSS('cursor', 'nesw-resize');
});
