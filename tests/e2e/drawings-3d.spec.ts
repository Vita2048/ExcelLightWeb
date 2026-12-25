import { expect, test } from '@playwright/test';

const appUrl = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

test('True 3D drawing effects: extrusion, bevels, materials, lighting, rotation, undo/redo, and canvas pixels', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // Insert a rectangle shape
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();

  const gridBox = (await grid.boundingBox())!;
  await page.mouse.move(gridBox.x + 160, gridBox.y + 120);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 320, gridBox.y + 220);
  await page.mouse.up();

  const shape = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(shape).toBeVisible();

  // Open Format Shape pane via Shape Styles launcher
  await shape.click({ button: 'right' });
  await page.getByRole('menuitem', { name: /Format Shape/i }).click();

  const formatPane = page.getByRole('complementary', { name: 'Format Shape' });
  await expect(formatPane).toBeVisible();
  await formatPane.getByRole('tab', { name: 'Effects', exact: true }).click();

  // Verify 3-D Format section is present and open
  await expect(formatPane.locator('summary', { hasText: '3-D Format' })).toBeVisible();

  // Apply Depth (extrusionH) = 24 pt
  const depthInput = formatPane.getByLabel('Shape Pane 3-D Depth', { exact: true });
  await depthInput.fill('24');

  // Verify true 3D canvas renderer mounts
  const canvas3d = shape.locator('canvas.drawing-3d-canvas[data-drawing-3d="active"]');
  await expect(canvas3d).toBeVisible();

  // Configure Top Bevel
  await formatPane.getByRole('button', { name: 'Shape Pane Bevel Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Round', exact: true }).click();
  await expect(formatPane.getByLabel('Shape Pane Top Bevel Width', { exact: true })).toBeVisible();

  // Configure Material -> Metal and Lighting -> Harsh
  await formatPane.getByLabel('Shape Pane 3-D Material', { exact: true }).selectOption('metal');
  await formatPane.getByLabel('Shape Pane 3-D Lighting', { exact: true }).selectOption('harsh');

  // Expand 3-D Rotation and set X/Y/Z rotation + Perspective FOV
  await formatPane.locator('summary', { hasText: '3-D Rotation' }).click();
  await formatPane.getByLabel('Shape Pane X Rotation', { exact: true }).fill('25');
  await formatPane.getByLabel('Shape Pane Y Rotation', { exact: true }).fill('35');
  await formatPane.getByLabel('Shape Pane Perspective', { exact: true }).fill('50');

  // Verify non-empty rendered pixels on the 3D canvas
  const nonEmptyPixels = await canvas3d.evaluate((el: HTMLCanvasElement) => {
    const ctx = el.getContext('2d');
    if (!ctx || el.width === 0 || el.height === 0) return 0;
    const data = ctx.getImageData(0, 0, el.width, el.height).data;
    let count = 0;
    for (let i = 3; i < data.length; i += 16) {
      if (data[i]! > 0) count++;
    }
    return count;
  });
  expect(nonEmptyPixels).toBeGreaterThan(20);

  // Undo clears the last 3D change (FOV -> 0) and Redo restores it
  await page.keyboard.press('Control+z');
  await expect(formatPane.getByLabel('Shape Pane Perspective', { exact: true })).toHaveValue('0');
  await page.keyboard.press('Control+y');
  await expect(formatPane.getByLabel('Shape Pane Perspective', { exact: true })).toHaveValue('50');

  // Reset 3-D Format and 3-D Rotation returns to 2D SVG shape
  await formatPane.getByRole('button', { name: 'Shape Pane Reset 3-D Format', exact: true }).click();
  await formatPane.getByRole('button', { name: 'Shape Pane Reset 3-D Rotation', exact: true }).click();
  await expect(shape.locator('canvas.drawing-3d-canvas')).toHaveCount(0);
  await expect(shape.locator('svg.drawing-shape-svg')).toBeVisible();
});

test('WordArt Transform gallery presents all 40 presets and renders curved Curve Down warp canvas', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();

  const gridBox = (await grid.boundingBox())!;
  await page.mouse.move(gridBox.x + 160, gridBox.y + 120);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 360, gridBox.y + 220);
  await page.mouse.up();

  const shape = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(shape).toBeVisible();
  await shape.dblclick();
  await page.keyboard.type('This is my text');
  await page.keyboard.press('Escape');
  await shape.click();

  // Open Shape Format -> Text Effects -> Transform
  await page.getByRole('button', { name: 'Text Effects', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Transform', exact: true }).hover();

  const submenu = page.getByRole('menu', { name: 'Text Effects transform' });
  await expect(submenu).toBeVisible();
  await expect(submenu.getByRole('menuitemradio')).toHaveCount(41); // No Transform + 4 Follow Path + 36 Warp

  // Apply Curve Down warp
  await submenu.getByRole('menuitemradio', { name: 'Curve Down', exact: true }).click();
  const warpCanvas = shape.locator('canvas.drawing-shape-text-warp-canvas[data-text-transform="curve-down"]');
  await expect(warpCanvas).toBeVisible();

  const nonEmptyPixels = await warpCanvas.evaluate((el: HTMLCanvasElement) => {
    const ctx = el.getContext('2d');
    if (!ctx || el.width === 0 || el.height === 0) return 0;
    const data = ctx.getImageData(0, 0, el.width, el.height).data;
    let count = 0;
    for (let i = 3; i < data.length; i += 16) {
      if (data[i]! > 0) count++;
    }
    return count;
  });
  expect(nonEmptyPixels).toBeGreaterThan(20);
});
