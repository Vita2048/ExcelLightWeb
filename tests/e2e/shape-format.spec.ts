import { expect, test } from '@playwright/test';

const appUrl = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

test('Shape Format contextual ribbon, marquee Select Objects, Align/Group/Rotate, WordArt/Shape Styles, and Selection Pane', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // 1. Insert first shape via Insert -> Shapes
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();

  const gridBox = (await grid.boundingBox())!;
  await page.mouse.move(gridBox.x + 120, gridBox.y + 80);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 260, gridBox.y + 170);
  await page.mouse.up();

  const shape1 = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(shape1).toBeVisible();

  // Shape Format contextual tab auto-activates, uses green contextual styling, and shows Excel groups
  const shapeFormatTab = page.getByRole('tab', { name: 'Shape Format', exact: true });
  await expect(shapeFormatTab).toHaveAttribute('aria-selected', 'true');
  await expect(shapeFormatTab).toHaveClass(/ribbon-tab-contextual/);
  for (const legend of ['Insert Shapes', 'Shape Styles', 'WordArt Styles', 'Accessibility', 'Arrange', 'Size']) {
    await expect(page.locator('fieldset > legend', { hasText: legend })).toBeVisible();
  }
  const accGroupBox = (await page.locator('.ribbon-group-accessibility').boundingBox())!;
  const accLegendBox = (await page.locator('.ribbon-group-accessibility > legend').boundingBox())!;
  expect(accLegendBox.x).toBeGreaterThanOrEqual(accGroupBox.x - 1);
  expect(accLegendBox.x + accLegendBox.width).toBeLessThanOrEqual(accGroupBox.x + accGroupBox.width + 1);

  // Double-click Shape 1 -> edit text and use floating font Mini Toolbar + Home -> Font (partial & whole-shape)
  await shape1.dblclick();
  const miniToolbar = page.getByRole('toolbar', { name: 'Shape text formatting' });
  await expect(miniToolbar).toBeVisible();
  const editor = shape1.locator('.drawing-shape-editor');
  await editor.fill('Sprint 2.3');
  // Select only "2.3" inside the shape editor and apply Shape Bold only to that selection
  await editor.evaluate(el => {
    const sel = window.getSelection()!;
    const range = document.createRange();
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const node = walker.nextNode()!;
    range.setStart(node, 7);
    range.setEnd(node, 10);
    sel.removeAllRanges();
    sel.addRange(range);
  });
  await miniToolbar.getByRole('button', { name: 'Shape Bold', exact: true }).click();
  await miniToolbar.getByLabel('Shape font size', { exact: true }).selectOption('24');
  await page.keyboard.press('Escape');
  await expect(shape1.locator('.drawing-shape-text')).toHaveText('Sprint 2.3');
  const runSpans = shape1.locator('.drawing-shape-text > span > span');
  await expect(runSpans).toHaveCount(2);
  await expect(runSpans.nth(0)).toHaveText('Sprint ');
  await expect(runSpans.nth(0)).not.toHaveCSS('font-weight', '700');
  await expect(runSpans.nth(1)).toHaveText('2.3');
  await expect(runSpans.nth(1)).toHaveCSS('font-weight', '700');

  // Home -> Font edits shape text formatting while preserving selection
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Italic', exact: true }).click();
  await expect(shape1).toHaveClass(/selected/);
  await expect(shape1.locator('.drawing-shape-text')).toHaveCSS('font-style', 'italic');
  await shapeFormatTab.click();

  // Shape Effects: apply contour Shadow + Bevel SVG filters, clear Shadow via No Shadow, then clear all via No Presets
  const shapeSvg = shape1.locator('.drawing-shape-svg');
  await page.getByRole('button', { name: /Shape Effects/i }).click();
  await page.getByRole('menuitem', { name: 'Shadow', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'Offset: Bottom Right', exact: true }).click();
  await expect(shapeSvg).toHaveAttribute('data-shape-filter', 'active');

  await page.getByRole('button', { name: /Shape Effects/i }).click();
  await page.getByRole('menuitem', { name: 'Shadow', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'No Shadow', exact: true }).click();
  await expect(shapeSvg).not.toHaveAttribute('data-shape-filter', 'active');

  await page.getByRole('button', { name: /Shape Effects/i }).click();
  await page.getByRole('menuitem', { name: 'Bevel', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'Round', exact: true }).click();
  await expect(shapeSvg).toHaveAttribute('data-shape-filter', 'active');
  await expect(shapeSvg.locator('filter feSpecularLighting')).toHaveCount(2);

  await page.getByRole('button', { name: /Shape Effects/i }).click();
  await page.getByRole('menuitem', { name: 'Preset', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'No Presets', exact: true }).click();
  await expect(shapeSvg).not.toHaveAttribute('data-shape-filter', 'active');

  // 2. Test Edit Shape menu structure: Edit Points black vertex drag & Change Shape full-size gallery
  const pathBeforeEditPoints = await shapeSvg.locator('path').first().getAttribute('d');
  await page.getByRole('button', { name: /Edit Shape/i }).click();
  await page.getByRole('menuitemradio', { name: 'Edit Points', exact: true }).click();
  const editPointHandle = shape1.locator('.drawing-edit-point-handle').first();
  await expect(editPointHandle).toBeVisible();
  await expect(shape1.locator('.drawing-edit-points-outline')).toBeVisible();
  const ptBox = (await editPointHandle.boundingBox())!;
  await page.mouse.move(ptBox.x + ptBox.width / 2, ptBox.y + ptBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(ptBox.x + 28, ptBox.y + 18);
  await page.mouse.up();
  expect(await shapeSvg.locator('path').first().getAttribute('d')).not.toBe(pathBeforeEditPoints);

  await page.getByRole('button', { name: /Edit Shape/i }).click();
  await expect(page.getByRole('menuitem', { name: 'Reroute Connectors', exact: true })).toBeDisabled();
  await page.getByRole('menuitem', { name: 'Change Shape', exact: true }).hover();
  const changeGallery = page.getByRole('menu', { name: 'Change Shape gallery' });
  await expect(changeGallery).toBeVisible();
  const changeTileBox = (await changeGallery.locator('.shapes-gallery-tile').first().boundingBox())!;
  expect(changeTileBox.width).toBeGreaterThanOrEqual(18);
  expect(changeTileBox.height).toBeGreaterThanOrEqual(18);
  await changeGallery.getByRole('menuitem', { name: 'Change to Oval', exact: true }).click();
  await expect(shape1).toHaveAttribute('data-shape-preset', 'ellipse');

  // 3. Apply a Shape Style via expanded Theme Styles / Presets gallery and WordArt + Text Effects
  await page.getByRole('button', { name: 'More shape styles', exact: true }).click();
  const allStylesMenu = page.getByRole('menu', { name: 'All Shape Styles' });
  await expect(allStylesMenu).toBeVisible();
  await expect(allStylesMenu.locator('.picture-gallery-heading', { hasText: 'Theme Styles' })).toBeVisible();
  await expect(allStylesMenu.locator('.picture-gallery-heading', { hasText: 'Presets' })).toBeVisible();
  await allStylesMenu.getByRole('menuitem', { name: 'Colored Fill - Orange, Accent 2', exact: true }).click();
  await expect(shape1.locator('.drawing-shape-svg path').first()).toHaveAttribute('fill', '#ED7D31');

  await page.getByRole('option', { name: 'Fill: White; Outline: Orange, Accent color 2', exact: true }).click();
  await expect(shape1.locator('.drawing-shape-text')).toHaveCSS('color', 'rgb(255, 255, 255)');

  await page.getByRole('button', { name: /Text Effects/i }).click();
  for (const cat of ['Shadow', 'Reflection', 'Glow', 'Bevel', '3-D Rotation', 'Transform']) {
    await expect(page.getByRole('menuitem', { name: cat, exact: true })).toBeVisible();
  }
  await page.getByRole('menuitem', { name: 'Glow', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'Orange, 8 pt glow', exact: true }).click();
  await expect(shape1.locator('.drawing-shape-text')).toHaveCSS('text-shadow', /rgba?\(/);

  // 4. Resize via Shape Format Size inputs
  const widthInput = page.getByLabel('Shape Width', { exact: true });
  await widthInput.fill('180');
  await widthInput.press('Enter');
  expect(Math.round((await shape1.boundingBox())!.width)).toBe(180);

  // 5. Update Alt Text via Accessibility -> Alt Text opens right-side Format Shape pane
  await page.getByRole('button', { name: /Alt Text/i }).click();
  const altPane = page.getByRole('complementary', { name: 'Format Shape' });
  await expect(altPane).toBeVisible();
  const shapeAltDesc = altPane.getByLabel('Shape Alt Description', { exact: true });
  await expect(shapeAltDesc).toBeVisible();
  await expect(shapeAltDesc).toBeFocused();
  await shapeAltDesc.fill('Primary hero shape');
  await shapeAltDesc.blur();
  await altPane.getByRole('button', { name: 'Close Format Shape', exact: true }).click();
  await expect(altPane).toHaveCount(0);

  // 6. Insert a second shape using Shape Format's mini Insert Shapes gallery
  await page.locator('.shape-format-mini-grid').getByRole('button', { name: 'Triangle: Isosceles', exact: true }).first().click();
  await page.mouse.move(gridBox.x + 360, gridBox.y + 120);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 480, gridBox.y + 220);
  await page.mouse.up();

  const triangle = page.locator('.drawing-object[aria-label="Triangle 1"]');
  await expect(triangle).toBeVisible();

  // Deselect via Escape -> Shape Format closes
  await page.keyboard.press('Escape');
  await expect(shapeFormatTab).toHaveCount(0);

  // 7. Multi-select via Home -> Find & Select -> Select Objects marquee drag
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Find & Select', exact: true }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Select Objects', exact: true }).click();

  await page.mouse.move(gridBox.x + 80, gridBox.y + 50);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 520, gridBox.y + 260, { steps: 6 });
  await expect(page.locator('.worksheet-marquee-box')).toBeVisible();
  await page.mouse.up();

  await expect(shape1).toHaveClass(/selected/);
  await expect(triangle).toHaveClass(/selected/);
  await expect(shapeFormatTab).toHaveAttribute('aria-selected', 'true');

  // 8. Align Left, Group, Rotate 90°, then Ungroup
  await page.getByRole('button', { name: 'Align', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Align Left', exact: true }).click();
  const s1BoxAfterAlign = (await shape1.boundingBox())!;
  const triBoxAfterAlign = (await triangle.boundingBox())!;
  expect(Math.abs(s1BoxAfterAlign.x - triBoxAfterAlign.x)).toBeLessThanOrEqual(2);

  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group', exact: true }).click();
  await expect(page.locator('.drawing-group-frame')).toBeVisible();

  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Rotate Right 90°', exact: true }).click();
  await expect(shape1).toHaveAttribute('style', /rotate\(90deg\)/);

  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Ungroup', exact: true }).click();
  await expect(page.locator('.drawing-group-frame')).toHaveCount(0);

  // 9. Selection Pane: open, rename, hide/show, Show All, reorder, and persist in .exlt
  await page.getByRole('button', { name: /Selection\s*Pane/i }).click();
  const pane = page.getByRole('complementary', { name: 'Selection' });
  await expect(pane).toBeVisible();

  await pane.getByRole('button', { name: 'Rename Shape 1', exact: true }).click();
  const renameInput = pane.getByLabel('Rename Shape 1', { exact: true });
  await renameInput.fill('Banner Oval');
  await renameInput.press('Enter');
  await expect(page.locator('.drawing-object[aria-label="Banner Oval"]')).toBeVisible();

  // Hide Banner Oval via Selection Pane eye button
  await pane.getByRole('button', { name: 'Hide Banner Oval', exact: true }).click();
  await expect(page.locator('.drawing-object[aria-label="Banner Oval"]')).toHaveCount(0);

  // Show All restores visibility
  await pane.getByRole('button', { name: 'Show All', exact: true }).click();
  await expect(page.locator('.drawing-object[aria-label="Banner Oval"]')).toBeVisible();

  // Save .exlt & reload to confirm full Sprint 2.3 state persistence
  await page.getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await saveDialog.getByRole('textbox').fill('ShapeFormatWorkbook');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toContainText('ShapeFormatWorkbook');

  await page.reload();
  await grid.waitFor({ state: 'visible' });
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await page.getByRole('button', { name: /ShapeFormatWorkbook/i }).first().click();

  const reloadedBanner = page.locator('.drawing-object[aria-label="Banner Oval"]');
  await expect(reloadedBanner).toBeVisible();
  await expect(reloadedBanner).toHaveAttribute('data-shape-preset', 'ellipse');
  await expect(reloadedBanner.locator('.drawing-shape-text')).toHaveText('Sprint 2.3');
});

test('grouping shapes placed before and after an overlapping picture coalesces them on one z-order level', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });
  const gridBox = (await grid.boundingBox())!;

  // Shape 1 at B2
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await page.mouse.move(gridBox.x + 120, gridBox.y + 80);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 280, gridBox.y + 170);
  await page.mouse.up();
  const rectShape = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(rectShape).toBeVisible();

  // Overlapping Picture 1 at B2 (middle z-order)
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  const svgBuffer = Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="140" height="140"><rect width="140" height="140" fill="#2563eb"/></svg>',
    'utf8',
  );
  await page.getByRole('button', { name: 'Pictures', exact: true }).click();
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('menuitem', { name: 'Place over Cells' }).click(),
  ]);
  await chooser.setFiles({ name: 'pic.svg', mimeType: 'image/svg+xml', buffer: svgBuffer });
  const pic = page.locator('.drawing-object[aria-label="Picture 1"]');
  const picBox = (await pic.boundingBox())!;
  await page.mouse.move(picBox.x + picBox.width / 2, picBox.y + picBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 220, gridBox.y + 160);
  await page.mouse.up();

  // Shape 2 overlapping lower half of Picture 1 (top z-order)
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Oval', exact: true }).first().click();
  await page.mouse.move(gridBox.x + 120, gridBox.y + 150);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 280, gridBox.y + 240);
  await page.mouse.up();
  const ovalShape = page.locator('.drawing-object[aria-label="Oval 1"]');
  await expect(ovalShape).toBeVisible();

  // Control+Click left exposed edge of Shape 1 + Oval 1 and Group them
  await ovalShape.click({ position: { x: 10, y: 10 } });
  await rectShape.click({ modifiers: ['Control'], position: { x: 10, y: 10 } });
  await page.getByRole('tab', { name: 'Shape Format', exact: true }).click();
  await page.getByRole('button', { name: 'Group', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Group', exact: true }).click();
  await expect(page.locator('.drawing-group-frame')).toBeVisible();

  // Both grouped shapes are now on top of Picture 1 together
  const zOrderCheck = async () => page.evaluate(() => {
    const z = (label: string) => Number(getComputedStyle(document.querySelector(`.drawing-object[aria-label="${label}"]`)!).zIndex);
    return { r: z('Shape 1'), o: z('Oval 1'), p: z('Picture 1') };
  });
  const afterGroup = await zOrderCheck();
  expect(afterGroup.r).toBeGreaterThan(afterGroup.p);
  expect(afterGroup.o).toBeGreaterThan(afterGroup.p);

  // One click Send Backward sends BOTH grouped shapes behind Picture 1 together
  await page.getByRole('button', { name: 'Send Backward', exact: true }).click();
  const afterSendBack = await zOrderCheck();
  expect(afterSendBack.r).toBeLessThan(afterSendBack.p);
  expect(afterSendBack.o).toBeLessThan(afterSendBack.p);
});

test('gallery pager More button fits, double-click selects single word for selective font, and Shape Fill/Outline menus work', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto(appUrl);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });
  const gridBox = (await grid.boundingBox())!;

  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await page.mouse.move(gridBox.x + 140, gridBox.y + 90);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 360, gridBox.y + 200);
  await page.mouse.up();

  const rectShape = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(rectShape).toBeVisible();
  await expect(page.getByRole('tab', { name: 'Shape Format', exact: true })).toHaveAttribute('aria-selected', 'true');

  // 1. All 3 pager buttons in .shape-format-mini-box are visible and within compact 56px box height
  const miniBox = page.locator('.shape-format-mini-box').first();
  const moreShapesBtn = miniBox.getByRole('button', { name: 'More shapes', exact: true });
  await expect(moreShapesBtn).toBeVisible();
  const boxMetrics = await miniBox.evaluate(el => {
    const r = el.getBoundingClientRect();
    const m = el.querySelector('[aria-label="More shapes"]')!.getBoundingClientRect();
    return { boxH: r.height, moreBottomWithin: m.bottom <= r.bottom + 1 };
  });
  expect(boxMetrics.boxH).toBeLessThanOrEqual(58);
  expect(boxMetrics.moreBottomWithin).toBe(true);
  await moreShapesBtn.click();
  await expect(page.getByRole('dialog', { name: 'Shapes gallery' })).toBeVisible();
  await page.keyboard.press('Escape');

  // 2. Type two words, commit, reopen, double-click second word, selectively change font family
  await rectShape.dblclick();
  const editor = page.locator('.drawing-shape-editor');
  await expect(editor).toBeVisible();
  await page.keyboard.type('Alpha Beta');
  await page.keyboard.press('Escape');
  await expect(editor).toBeHidden();

  await rectShape.dblclick();
  await expect(editor).toBeVisible();
  const wordPos = await editor.evaluate(el => {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const node = walker.nextNode() as Text | null;
    if (!node) return null;
    const range = document.createRange();
    range.setStart(node, 7);
    range.setEnd(node, 8);
    const rect = range.getBoundingClientRect();
    return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
  });
  expect(wordPos).not.toBeNull();
  await page.mouse.dblclick(wordPos!.x, wordPos!.y);
  const selectedWord = await page.evaluate(() => window.getSelection()?.toString().trim());
  expect(selectedWord).toBe('Beta');

  const miniToolbar = page.getByRole('toolbar', { name: 'Shape text formatting' });
  await expect(miniToolbar).toBeVisible();
  await miniToolbar.getByLabel('Shape font family', { exact: true }).selectOption('Georgia');
  await miniToolbar.getByRole('button', { name: 'Shape Bold', exact: true }).click();
  await page.keyboard.press('Escape');

  const spanStyles = await rectShape.locator('.drawing-shape-text > span > span').evaluateAll(nodes =>
    nodes.map(n => ({ text: n.textContent, font: (n as HTMLElement).style.fontFamily, weight: (n as HTMLElement).style.fontWeight })),
  );
  const betaSpan = spanStyles.find(s => s.text?.includes('Beta'));
  const alphaSpan = spanStyles.find(s => s.text?.includes('Alpha'));
  expect(betaSpan?.font).toContain('Georgia');
  expect(betaSpan?.weight).toBe('700');
  expect(alphaSpan?.font ?? '').not.toContain('Georgia');

  // 3. Shape Fill: Picture… text aligns with Gradient/Texture, and Gradient, Texture, Picture... apply SVG fills
  await page.getByRole('button', { name: 'Shape Fill', exact: true }).click();
  const fillMenu = page.getByRole('menu', { name: 'Shape Fill', exact: true });
  const picLabelX = await fillMenu.getByRole('button', { name: 'Picture…', exact: true }).locator('span').last().evaluate(el => el.getBoundingClientRect().left);
  const gradLabelX = await fillMenu.getByRole('button', { name: 'Gradient' }).locator('span').nth(1).evaluate(el => el.getBoundingClientRect().left);
  expect(Math.abs(picLabelX - gradLabelX)).toBeLessThanOrEqual(2);
  await fillMenu.getByRole('button', { name: 'Gradient' }).hover();
  await expect(page.getByRole('menuitemradio', { name: 'No Gradient', exact: true })).toBeVisible();
  await page.getByRole('menuitemradio', { name: 'Linear Down', exact: true }).click();
  await expect(rectShape.locator('svg.drawing-shape-svg linearGradient')).toHaveCount(1);

  await page.getByRole('button', { name: 'Shape Fill', exact: true }).click();
  await fillMenu.getByRole('button', { name: 'Texture' }).hover();
  await page.getByRole('menuitemradio', { name: 'Oak', exact: true }).click();
  await expect(rectShape.locator('svg.drawing-shape-svg pattern')).toHaveCount(1);

  await page.getByRole('button', { name: 'Shape Fill', exact: true }).click();
  const svgFill = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="80" height="80"><rect width="80" height="80" fill="#16a34a"/></svg>', 'utf8');
  const [fillChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    fillMenu.getByRole('button', { name: 'Picture…', exact: true }).click(),
  ]);
  await fillChooser.setFiles({ name: 'shape-fill.svg', mimeType: 'image/svg+xml', buffer: svgFill });
  await expect(rectShape.locator('svg.drawing-shape-svg pattern image')).toHaveCount(1);

  // 4. Shape Outline: Weight includes 1/4 pt, Sketched enabled & applies SVG filter, Arrows visible yet disabled on closed shape
  await page.getByRole('button', { name: 'Shape Outline', exact: true }).click();
  const outlineMenu = page.getByRole('menu', { name: 'Shape Outline', exact: true });
  await expect(outlineMenu.getByRole('button', { name: 'Arrows' })).toBeDisabled();
  await outlineMenu.getByRole('button', { name: 'Weight' }).hover();
  await expect(page.getByRole('menuitemradio', { name: '¼ pt', exact: true })).toBeVisible();
  await outlineMenu.getByRole('button', { name: 'Sketched' }).hover();
  await page.getByRole('menuitemradio', { name: 'Freehand', exact: true }).click();
  await expect(rectShape.locator('svg.drawing-shape-svg[data-shape-filter="active"] feDisplacementMap')).toHaveCount(1);
  await page.keyboard.press('Escape');

  // 5. Shape context menu: Edit Points, Link / Edit Link / Open Link / Remove Link, Size and Properties..., Format Shape...
  await rectShape.click({ button: 'right' });
  const ctxMenu = page.getByRole('menu', { name: 'Drawing context menu' });
  await expect(ctxMenu).toBeVisible();
  await expect(ctxMenu.getByRole('menuitem', { name: 'Open Link', exact: true })).toBeDisabled();
  await ctxMenu.getByRole('menuitem', { name: 'Edit Points', exact: true }).click();
  await expect(rectShape.locator('.drawing-edit-points-svg')).toBeVisible();

  await rectShape.click({ button: 'right' });
  await ctxMenu.getByRole('menuitem', { name: 'Link', exact: true }).click();
  const linkDialog = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await expect(linkDialog).toBeVisible();
  await linkDialog.getByRole('tab', { name: 'Place in This Document', exact: true }).click();
  await linkDialog.getByLabel('Type the cell reference:', { exact: true }).fill('C5');
  await linkDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(linkDialog).toBeHidden();

  await rectShape.click({ button: 'right' });
  await expect(ctxMenu.getByRole('menuitem', { name: 'Edit Link', exact: true })).toBeVisible();
  await expect(ctxMenu.getByRole('menuitem', { name: 'Open Link', exact: true })).toBeEnabled();
  await expect(ctxMenu.getByRole('menuitem', { name: 'Remove Link', exact: true })).toBeVisible();
  await ctxMenu.getByRole('menuitem', { name: 'Open Link', exact: true }).click();
  await expect(page.getByLabel('Name box')).toHaveValue('C5');

  await rectShape.click({ button: 'right' });
  await ctxMenu.getByRole('menuitem', { name: 'Remove Link', exact: true }).click();
  await rectShape.click({ button: 'right' });
  await expect(ctxMenu.getByRole('menuitem', { name: 'Link', exact: true })).toBeVisible();
  await expect(ctxMenu.getByRole('menuitem', { name: 'Open Link', exact: true })).toBeDisabled();

  await ctxMenu.getByRole('menuitem', { name: 'Size and Properties...', exact: true }).click();
  const formatShapePane = page.locator('aside[aria-label="Format Shape"]');
  await expect(formatShapePane).toBeVisible();
  await expect(formatShapePane.getByRole('tab', { name: 'Size & Properties' })).toHaveAttribute('aria-selected', 'true');

  // Verify visual dropdown pickers (no raw <select> elements) in Format Shape pane
  await rectShape.click({ button: 'right' });
  await ctxMenu.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
  await expect(formatShapePane.getByRole('tab', { name: 'Fill & Line' })).toHaveAttribute('aria-selected', 'true');
  await expect(formatShapePane.locator('select')).toHaveCount(0);
  await formatShapePane.getByText('Gradient fill', { exact: true }).click();
  await formatShapePane.getByRole('button', { name: 'Shape Pane Gradient Direction', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Gradient Direction' })).toBeVisible();
  await page.getByRole('menuitemradio', { name: 'Dark Linear Up', exact: true }).click();
  await formatShapePane.getByRole('tab', { name: 'Effects' }).click();
  await expect(formatShapePane.locator('select')).toHaveCount(3);
  await expect(formatShapePane.locator('summary', { hasText: '3-D Format' })).toBeVisible();
  await expect(formatShapePane.getByRole('button', { name: 'Shape Pane Bevel Presets', exact: true })).toBeVisible();
  await formatShapePane.getByRole('button', { name: 'Shape Pane Shadow Presets', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Shadow Presets' })).toBeVisible();
  await page.getByRole('menuitemradio', { name: 'Offset: Bottom Right', exact: true }).click();
  await formatShapePane.locator('summary', { hasText: 'Reflection' }).click();
  await formatShapePane.getByRole('button', { name: 'Shape Pane Reflection Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: /Tight Reflection/i }).first().click();
  await expect(rectShape.locator('.drawing-shape-reflection-wrap')).toHaveCount(1);

  // Disabling one effect in Format Shape pane clears it even when another effect remains active
  await formatShapePane.getByRole('button', { name: 'Shape Pane Reflection Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'No Reflection', exact: true }).click();
  await expect(rectShape.locator('.drawing-shape-reflection-wrap')).toHaveCount(0);
  await formatShapePane.getByRole('button', { name: 'Shape Pane Shadow Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'No Shadow', exact: true }).click();
  await formatShapePane.getByRole('button', { name: 'Shape Pane Shadow Presets', exact: true }).click();
  await expect(page.getByRole('menuitemradio', { name: 'No Shadow', exact: true })).toHaveAttribute('aria-checked', 'true');
  await page.keyboard.press('Escape');

  // 6. Connector Shape Outline -> Arrows renders visual SVG previews, Shape Effects is enabled, and connector context menu has Format Shape / Size & Properties
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Line Arrow', exact: true }).first().click();
  await page.mouse.click(gridBox.x + 440, gridBox.y + 140);
  const connector = page.locator('.drawing-object[aria-label="Straight Connector 1"]');
  await expect(connector).toBeVisible();
  const shapeEffectsBtn = page.getByRole('button', { name: 'Shape Effects', exact: true });
  await expect(shapeEffectsBtn).toBeEnabled();
  await shapeEffectsBtn.click();
  await page.getByRole('menuitem', { name: 'Shadow', exact: true }).hover();
  await page.getByRole('menuitemradio', { name: 'Offset: Bottom Right', exact: true }).click();
  await expect(connector.locator('svg.drawing-connector-svg[data-shape-filter="active"]')).toHaveCount(1);

  await page.getByRole('button', { name: 'Shape Outline', exact: true }).click();
  await expect(outlineMenu.getByRole('button', { name: 'Arrows' })).toBeEnabled();
  await outlineMenu.getByRole('button', { name: 'Arrows' }).hover();
  const arrowItem = page.getByRole('menuitemradio', { name: 'Double Arrow (Triangle)', exact: true });
  await expect(arrowItem).toBeVisible();
  await expect(arrowItem.locator('svg polygon')).toHaveCount(2);
  await arrowItem.click();

  await connector.click({ button: 'right' });
  await expect(ctxMenu.getByRole('menuitem', { name: 'Size and Properties...', exact: true })).toBeVisible();
  await ctxMenu.getByRole('menuitem', { name: 'Format Shape...', exact: true }).click();
  await expect(formatShapePane).toBeVisible();
  await expect(formatShapePane.getByRole('button', { name: 'Shape Pane Arrows', exact: true })).toBeVisible();
  await formatShapePane.getByRole('button', { name: 'Close Format Shape', exact: true }).click();

  // 7. Increase Font Size on a shape with mixed font sizes steps each size group independently
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Text Box', exact: true }).click();
  await page.mouse.move(gridBox.x + 120, gridBox.y + 360);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 320, gridBox.y + 440, { steps: 4 });
  await page.mouse.up();
  const mixedBox = page.locator('.drawing-object[aria-label="TextBox 1"]');
  await expect(mixedBox).toBeVisible();
  const mixedEditor = mixedBox.locator('[contenteditable="true"]');
  await expect(mixedEditor).toBeVisible();
  await page.keyboard.type('Alpha Beta');
  await mixedEditor.evaluate(el => {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const node = walker.nextNode();
    if (!node) return;
    const range = document.createRange();
    range.setStart(node, 6);
    range.setEnd(node, 10);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(range);
  });
  await mixedEditor.dispatchEvent('mouseup');
  const mixedMiniToolbar = page.getByRole('toolbar', { name: 'Shape text formatting' });
  await mixedMiniToolbar.getByRole('combobox', { name: 'Shape font size' }).selectOption('20');
  await page.keyboard.press('Escape');

  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Increase Font Size', exact: true }).click();
  await expect(mixedBox).toContainText('Alpha');
  const runSizes = await mixedBox.locator('.drawing-shape-text > span > span').evaluateAll(nodes =>
    nodes.map(n => getComputedStyle(n).fontSize),
  );
  expect(runSizes.length).toBeGreaterThanOrEqual(2);
  expect(parseFloat(runSizes[0]!)).toBeGreaterThan(14.5);
  expect(parseFloat(runSizes[1]!)).toBeGreaterThan(27);
});

test('right-clicking a Shape Style shows Apply and Set as Default Shape and applies the default to new shapes', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto('/ExcelLightWeb/');
  await page.locator('[role="grid"]').waitFor({ state: 'visible' });

  // Insert first shape
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  const scrollBox = (await page.locator('.worksheet-scroll').boundingBox())!;
  await page.mouse.move(scrollBox.x + 120, scrollBox.y + 100);
  await page.mouse.down();
  await page.mouse.move(scrollBox.x + 220, scrollBox.y + 160, { steps: 4 });
  await page.mouse.up();

  const shapeFormatTab = page.getByRole('tab', { name: 'Shape Format', exact: true });
  await expect(shapeFormatTab).toBeVisible();

  // Right-click Orange Accent 2 style swatch -> verify menu and set as default
  const orangeStyle = page.getByRole('listbox', { name: 'Shape Styles' }).getByRole('option', { name: 'Colored Fill - Orange, Accent 2', exact: true });
  await orangeStyle.click({ button: 'right' });
  const menu = page.getByRole('menu', { name: 'Shape Style options', exact: true });
  await expect(menu).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Apply', exact: true })).toBeEnabled();
  await expect(menu.getByRole('menuitem', { name: 'Set as Default Shape', exact: true })).toBeEnabled();
  await menu.getByRole('menuitem', { name: 'Set as Default Shape', exact: true }).click();
  await expect(menu).toHaveCount(0);

  // Insert a second shape and verify it inherits the orange fill (#ED7D31)
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await page.mouse.move(scrollBox.x + 300, scrollBox.y + 100);
  await page.mouse.down();
  await page.mouse.move(scrollBox.x + 400, scrollBox.y + 160, { steps: 4 });
  await page.mouse.up();

  const shape2Fill = await page.locator('.drawing-object').nth(1).locator('.drawing-shape-svg path').first().getAttribute('fill');
  expect((shape2Fill ?? '').toUpperCase()).toBe('#ED7D31');
});

test('right-clicking a shape on the canvas shows Set as Default Shape between View Alt Text and Size and Properties', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto('/ExcelLightWeb/');
  await page.locator('[role="grid"]').waitFor({ state: 'visible' });

  // Insert first shape
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  const scrollBox = (await page.locator('.worksheet-scroll').boundingBox())!;
  await page.mouse.move(scrollBox.x + 120, scrollBox.y + 100);
  await page.mouse.down();
  await page.mouse.move(scrollBox.x + 220, scrollBox.y + 160, { steps: 4 });
  await page.mouse.up();

  // Style first shape via Shape Styles gallery -> Colored Fill - Orange, Accent 2 (#ED7D31)
  const orangeStyle = page.getByRole('listbox', { name: 'Shape Styles' }).getByRole('option', { name: 'Colored Fill - Orange, Accent 2', exact: true });
  await orangeStyle.click();
  const shape1 = page.locator('.drawing-object').nth(0);
  await expect(shape1.locator('.drawing-shape-svg path').first()).toHaveAttribute('fill', '#ED7D31');

  // Right-click the shape on the canvas
  await shape1.click({ button: 'right' });
  const menu = page.getByRole('menu', { name: 'Drawing context menu', exact: true });
  await expect(menu).toBeVisible();
  const labels = (await menu.getByRole('menuitem').allTextContents()).map(t => t.trim());
  const altIdx = labels.indexOf('View Alt Text...');
  const defaultIdx = labels.indexOf('Set as Default Shape');
  const sizeIdx = labels.indexOf('Size and Properties...');
  expect(altIdx).toBeGreaterThanOrEqual(0);
  expect(defaultIdx).toBe(altIdx + 1);
  expect(sizeIdx).toBe(defaultIdx + 1);

  // Click Set as Default Shape
  await menu.getByRole('menuitem', { name: 'Set as Default Shape', exact: true }).click();
  await expect(menu).toHaveCount(0);

  // Insert a second shape and verify it inherits #ED7D31
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  await page.getByRole('dialog', { name: 'Shapes gallery' }).getByRole('button', { name: 'Rectangle', exact: true }).first().click();
  await page.mouse.move(scrollBox.x + 300, scrollBox.y + 100);
  await page.mouse.down();
  await page.mouse.move(scrollBox.x + 400, scrollBox.y + 160, { steps: 4 });
  await page.mouse.up();

  const shape2Fill = await page.locator('.drawing-object').nth(1).locator('.drawing-shape-svg path').first().getAttribute('fill');
  expect((shape2Fill ?? '').toUpperCase()).toBe('#ED7D31');
});
