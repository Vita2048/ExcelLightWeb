import { deflateSync } from 'node:zlib';
import { expect, test, type Page } from '@playwright/test';

const appUrl = '/ExcelLightWeb/';
test.describe.configure({ timeout: 120_000 });

const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  crcTable[n] = c >>> 0;
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
  return out;
}

function buildSamplePng(width: number, height: number): Buffer {
  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const raw = new Uint8Array(height * (1 + width * 4));
  for (let y = 0; y < height; y++) {
    const rowStart = y * (1 + width * 4);
    for (let x = 0; x < width; x++) {
      const px = rowStart + 1 + x * 4;
      raw[px] = 78;
      raw[px + 1] = 161;
      raw[px + 2] = 255;
      raw[px + 3] = 255;
    }
  }
  const idat = new Uint8Array(deflateSync(raw));
  return Buffer.concat([
    sig,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', idat),
    pngChunk('IEND', new Uint8Array(0)),
  ]);
}

async function openInsertTab(page: Page) {
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
}

test('insert PNG and SVG pictures, format via Picture Format ribbon, crop, move, restore grid focus, undo/redo, and persist in .exlt', async ({ page }) => {
  await page.goto(appUrl);
  await page.locator('[role="grid"]').waitFor({ state: 'visible' });

  // Navigate to B2 first
  await page.locator('[role="grid"]').focus();
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('ArrowDown');
  await expect(page.getByRole('textbox', { name: 'Name Box' })).toHaveValue('B2');

  // Verify hidden file input is not rendered in the ribbon and Pictures offers Place in Cell / Place over Cells
  await openInsertTab(page);
  const fileInput = page.locator('[data-testid="insert-picture-file-input"]');
  await expect(fileInput).toBeHidden();

  await page.getByRole('button', { name: 'Pictures', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Place in Cell' })).toBeVisible();
  await expect(page.getByRole('menuitem', { name: 'Place over Cells' })).toBeVisible();

  const [overCellsChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('menuitem', { name: 'Place over Cells' }).click(),
  ]);
  await overCellsChooser.setFiles({
    name: 'sample.png',
    mimeType: 'image/png',
    buffer: buildSamplePng(160, 80),
  });

  const pic1 = page.locator('.drawing-object[aria-label="Picture 1"]');
  await expect(pic1).toBeVisible();
  await expect(pic1).toHaveClass(/selected/);

  // Contextual Picture Format ribbon tab appears and is selected
  const formatTab = page.getByRole('tab', { name: 'Picture Format', exact: true });
  await expect(formatTab).toBeVisible();
  await expect(formatTab).toHaveAttribute('aria-selected', 'true');

  // Adjust Width (aspect ratio locked: 160x80 -> 240x120)
  const widthInput = page.getByRole('spinbutton', { name: 'Picture Width' });
  const heightInput = page.getByRole('spinbutton', { name: 'Picture Height' });
  await widthInput.fill('240');
  await widthInput.press('Enter');
  await expect(heightInput).toHaveValue('120');

  // Verify Adjust section controls: Corrections, Color, Artistic Effects, Transparency, Compress Pictures, Change Picture (plain button), Reset Picture
  await page.getByRole('button', { name: 'Corrections', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Brightness: +20% Contrast: +20%' }).click();
  await expect(pic1.locator('.drawing-picture-viewport img')).toHaveCSS('filter', /brightness/);

  await page.getByRole('button', { name: 'Color', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Grayscale' }).click();
  await expect(pic1.locator('.drawing-picture-viewport img')).toHaveCSS('filter', /grayscale/);

  await page.getByRole('button', { name: 'Artistic Effects', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Blur' }).click();
  await expect(pic1.locator('.drawing-picture-viewport img')).toHaveCSS('filter', /blur/);

  await page.getByRole('button', { name: 'Transparency', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Transparency 50%' }).click();
  await expect(pic1).toHaveCSS('opacity', '1');
  await expect(pic1.locator('.drawing-visual-surface')).toHaveCSS('opacity', '0.5');

  // Change Picture is a plain button (not a combo/flyout)
  const changeBtn = page.getByRole('button', { name: 'Change Picture', exact: true });
  await expect(changeBtn).toBeVisible();
  await expect(changeBtn).not.toHaveAttribute('aria-haspopup', 'menu');

  // Compress Pictures dialog: labels align horizontally to the right of checkboxes and radio buttons
  await page.getByRole('button', { name: 'Compress Pictures', exact: true }).click();
  const compressDialog = page.getByRole('dialog', { name: 'Compress Pictures' });
  await expect(compressDialog).toBeVisible();
  const applyCheckBox = compressDialog.getByLabel('Apply only to this picture');
  await expect(applyCheckBox).toBeChecked();
  const checkInputBox = (await applyCheckBox.boundingBox())!;
  const checkSpanBox = (await compressDialog.locator('.compress-check span', { hasText: 'Apply only to this picture' }).boundingBox())!;
  expect(checkInputBox.x).toBeLessThan(checkSpanBox.x);
  expect(Math.abs(checkInputBox.y - checkSpanBox.y)).toBeLessThan(12);
  const firstRadioInput = (await compressDialog.locator('.compress-radio input[type="radio"]').first().boundingBox())!;
  const firstRadioSpan = (await compressDialog.locator('.compress-radio span').first().boundingBox())!;
  expect(firstRadioInput.x).toBeLessThan(firstRadioSpan.x);
  expect(Math.abs(firstRadioInput.y - firstRadioSpan.y)).toBeLessThan(12);
  await compressDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Split Reset Picture: clicking main button immediately resets picture adjustments/opacity
  await page.getByRole('button', { name: 'Reset Picture', exact: true }).click();
  await expect(pic1.locator('.drawing-visual-surface')).toHaveCSS('opacity', '1');
  await expect(pic1.locator('.drawing-picture-viewport img')).toHaveCSS('filter', 'none');

  // Picture Styles gallery (Shape Styles box size + pager + More expanded 28-item grid) + Picture Border + Picture Effects
  const simpleWhiteOption = page.getByRole('option', { name: 'Simple Frame, White' });
  const optionBox = (await simpleWhiteOption.boundingBox())!;
  expect(Math.round(optionBox.width)).toBe(33);
  expect(Math.round(optionBox.height)).toBe(36);
  await simpleWhiteOption.click();
  await expect(pic1.locator('.drawing-border-svg rect')).toHaveCount(1);

  await page.getByRole('button', { name: 'Next picture styles', exact: true }).click();
  await expect(page.getByRole('option', { name: 'Simple Frame, Black' })).toBeVisible();
  await page.getByRole('button', { name: 'More picture styles', exact: true }).click();
  const expandedPicStyles = page.getByRole('menu', { name: 'All Picture Styles', exact: true });
  await expect(expandedPicStyles).toBeVisible();
  await expect(expandedPicStyles.locator('.shape-styles-more-bar')).toHaveCount(0);
  await expect(expandedPicStyles.getByRole('option')).toHaveCount(28);
  await expandedPicStyles.getByRole('option', { name: 'Metal Oval', exact: true }).click();
  await expect(expandedPicStyles).toHaveCount(0);
  await page.getByRole('button', { name: 'Previous picture styles', exact: true }).click();
  await simpleWhiteOption.click();

  await page.getByRole('button', { name: 'Picture Border', exact: true }).click();
  await page.locator('.chart-shape-palette .color-swatch').first().click();
  await expect(pic1.locator('.drawing-border-svg rect')).toHaveCount(1);

  await page.getByRole('button', { name: 'Picture Effects', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Glow' }).click();
  await page.getByRole('menuitemradio', { name: 'Blue, 8 pt glow', exact: true }).click();
  await expect(pic1.locator('.drawing-visual-surface')).toHaveCSS('box-shadow', /rgb/);

  // Size ribbon omits Lock Aspect Ratio & Move mode; Crop has vertical split primary button + Crop options menu (with Aspect Ratio, Fill, Fit, without Crop to Shape)
  await expect(page.getByRole('checkbox', { name: 'Lock Aspect Ratio' })).toHaveCount(0);
  await expect(page.getByRole('combobox', { name: 'Picture Placement Mode' })).toHaveCount(0);

  await page.getByRole('button', { name: 'Crop options', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Crop to Shape' })).toHaveCount(0);
  await expect(page.getByRole('menuitem', { name: 'Fill', exact: true })).toBeVisible();
  await expect(page.getByRole('menuitem', { name: 'Fit', exact: true })).toBeVisible();
  await page.getByRole('menuitem', { name: 'Aspect Ratio', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: '16:9', exact: true })).toBeVisible();
  await page.getByRole('menuitem', { name: '1:1', exact: true }).click();
  await expect(pic1).toHaveClass(/cropping/);
  const aspectCropImgBox = (await pic1.locator('.drawing-picture-viewport img').boundingBox())!;
  const aspectGhostImgBox = (await pic1.locator('.drawing-crop-ghost img').boundingBox())!;
  expect(Math.abs(aspectCropImgBox.x - aspectGhostImgBox.x)).toBeLessThan(2);
  expect(Math.abs(aspectCropImgBox.y - aspectGhostImgBox.y)).toBeLessThan(2);
  expect(Math.abs(aspectCropImgBox.width - aspectGhostImgBox.width)).toBeLessThan(2);
  expect(Math.abs(aspectCropImgBox.height - aspectGhostImgBox.height)).toBeLessThan(2);
  const ratioCropRect = (await pic1.locator('.drawing-crop-box').boundingBox())!;
  expect(Math.abs(ratioCropRect.width - ratioCropRect.height)).toBeLessThanOrEqual(3);
  await page.getByRole('button', { name: 'Crop', exact: true }).click();

  // Toggle Crop mode via top primary button and drag black L/T crop handles while underlying image stays stationary
  await page.getByRole('button', { name: 'Crop', exact: true }).click();
  await expect(pic1).toHaveClass(/cropping/);
  await expect(pic1.locator('.drawing-crop-ghost')).toBeVisible();
  const rightCrop = pic1.locator('[data-drawing-crop-edge="right"]');
  await expect(rightCrop.locator('svg')).toBeVisible();
  const cropBox = (await rightCrop.boundingBox())!;
  await page.mouse.move(cropBox.x + cropBox.width / 2, cropBox.y + cropBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(cropBox.x - 40, cropBox.y + cropBox.height / 2);
  await page.mouse.up();
  const topCrop = pic1.locator('[data-drawing-crop-edge="top"]');
  const topCropBox = (await topCrop.boundingBox())!;
  await page.mouse.move(topCropBox.x + topCropBox.width / 2, topCropBox.y + topCropBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(topCropBox.x + topCropBox.width / 2, topCropBox.y + 20);
  await page.mouse.up();
  const draggedCropImgBox = (await pic1.locator('.drawing-picture-viewport img').boundingBox())!;
  const draggedGhostImgBox = (await pic1.locator('.drawing-crop-ghost img').boundingBox())!;
  expect(Math.abs(draggedCropImgBox.x - draggedGhostImgBox.x)).toBeLessThan(2);
  expect(Math.abs(draggedCropImgBox.y - draggedGhostImgBox.y)).toBeLessThan(2);
  expect(Math.abs(draggedCropImgBox.width - draggedGhostImgBox.width)).toBeLessThan(2);
  expect(Math.abs(draggedCropImgBox.height - draggedGhostImgBox.height)).toBeLessThan(2);
  await page.getByRole('button', { name: 'Crop', exact: true }).click();
  await expect(pic1).not.toHaveClass(/cropping/);
  const selFrameBox = (await pic1.locator('.drawing-selection-frame').boundingBox())!;
  const croppedViewportBox = (await pic1.locator('.drawing-picture-viewport').boundingBox())!;
  const outerPicBox = (await pic1.boundingBox())!;
  expect(Math.abs(selFrameBox.x - croppedViewportBox.x)).toBeLessThan(2);
  expect(Math.abs(selFrameBox.y - croppedViewportBox.y)).toBeLessThan(2);
  expect(Math.abs(selFrameBox.width - croppedViewportBox.width)).toBeLessThan(2);
  expect(Math.abs(selFrameBox.height - croppedViewportBox.height)).toBeLessThan(2);
  expect(selFrameBox.width).toBeLessThan(outerPicBox.width - 10);
  expect(selFrameBox.height).toBeLessThan(outerPicBox.height - 5);
  await pic1.focus();
  await expect(pic1).toHaveCSS('outline-style', 'none');
  await expect(pic1.locator('.drawing-selection-frame')).toHaveCSS('outline-style', 'solid');

  // Alt Text opens right-side Format Picture pane: Mark as decorative disables Description textarea, unchecking re-enables it
  await page.getByRole('button', { name: 'Alt Text', exact: true }).click();
  const picFormatPane = page.getByRole('complementary', { name: 'Format Picture' });
  await expect(picFormatPane).toBeVisible();
  const descBox = picFormatPane.getByLabel('Picture Alt Text Description', { exact: true });
  await expect(descBox).toBeFocused();
  const decorativeCheck = picFormatPane.getByLabel('Mark as decorative');
  await decorativeCheck.check();
  await expect(descBox).toBeDisabled();
  await decorativeCheck.uncheck();
  await expect(descBox).toBeEnabled();
  await picFormatPane.getByLabel('Picture Name', { exact: true }).fill('Hero Logo');
  await picFormatPane.getByLabel('Picture Name', { exact: true }).blur();
  await descBox.fill('Blue sample graphic');
  await descBox.blur();
  await picFormatPane.getByRole('button', { name: 'Close Format Picture', exact: true }).click();
  const renamedPic = page.locator('.drawing-object[aria-label="Hero Logo"]');
  await expect(renamedPic).toBeVisible();
  await expect(renamedPic.locator('img')).toHaveAttribute('alt', 'Blue sample graphic');

  // Reset Picture & Size via split chevron menu restores original 160x80 and clears opacity/border/adjustments/effects
  await page.getByRole('button', { name: 'Reset Picture options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Reset Picture & Size' }).click();
  await expect(renamedPic).toHaveCSS('opacity', '1');
  await expect(renamedPic.locator('.drawing-visual-surface')).toHaveCSS('opacity', '1');
  await expect(renamedPic.locator('.drawing-border-svg')).toHaveCount(0);
  await expect(renamedPic.locator('.drawing-picture-viewport img')).toHaveCSS('filter', 'none');
  await expect(widthInput).toHaveValue('160');

  // Arrange: Vertical split Bring Forward / Send Backward, icons on Snap to Grid / Snap to Shape / View Gridlines
  await page.getByRole('button', { name: 'Bring Forward', exact: true }).click();
  await page.getByRole('button', { name: 'Bring Forward options', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Bring to Front', exact: true })).toBeVisible();
  await page.keyboard.press('Escape');

  await expect(page.getByRole('button', { name: 'Group', exact: true })).toBeDisabled();
  await page.getByRole('button', { name: 'Align', exact: true }).click();
  for (const label of ['Align Left', 'Align Center', 'Align Right', 'Align Top', 'Align Middle', 'Align Bottom', 'Distribute Horizontally', 'Distribute Vertically']) {
    await expect(page.getByRole('menuitem', { name: label, exact: true })).toBeDisabled();
  }
  await expect(page.getByRole('menuitem', { name: 'Distribute Horizontally', exact: true }).locator('.ribbon-flyout-glyph svg')).toBeVisible();
  await expect(page.getByRole('menuitem', { name: 'Distribute Vertically', exact: true }).locator('.ribbon-flyout-glyph svg')).toBeVisible();
  for (const label of ['Snap to Grid', 'Snap to Shape', 'View Gridlines']) {
    const item = page.getByRole('menuitemcheckbox', { name: label, exact: true });
    await expect(item).toBeEnabled();
    await expect(item.locator('.ribbon-flyout-glyph svg')).toBeVisible();
  }
  await expect(page.getByRole('menuitemcheckbox', { name: 'View Gridlines', exact: true })).toHaveAttribute('aria-checked', 'true');
  await page.keyboard.press('Escape');

  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Rotate Right 90°' })).toBeVisible();
  await expect(page.getByRole('menuitem', { name: 'Flip Horizontal' })).toBeVisible();
  await page.getByRole('menuitem', { name: 'More Rotation Options...' }).click();
  const formatPane = page.getByRole('complementary', { name: 'Format Picture' });
  await expect(formatPane).toBeVisible();
  await expect(formatPane.getByRole('tab', { name: 'Size & Properties' })).toHaveAttribute('aria-selected', 'true');
  await formatPane.getByRole('button', { name: 'Close Format Picture' }).click();
  await expect(formatPane).toHaveCount(0);

  const rotateHandle = renamedPic.locator('[data-drawing-rotate="true"]');
  await expect(rotateHandle).toBeVisible();
  const rotBox = (await rotateHandle.boundingBox())!;
  await page.mouse.move(rotBox.x + rotBox.width / 2, rotBox.y + rotBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(rotBox.x + 80, rotBox.y + 60);
  await page.mouse.up();
  await expect(renamedPic).toHaveAttribute('style', /rotate\(\d+deg\)/);

  // Reset rotation before context menu & move tests
  await page.getByRole('button', { name: 'Reset Picture', exact: true }).click();

  // Context menu has icons, split Bring to Front / Send to Back submenus, Group submenu, opens right-side Format Picture pane, and Change Picture directly invokes filechooser
  await renamedPic.click({ button: 'right' });
  const picContext = page.getByRole('menu', { name: 'Picture context menu' });
  await expect(picContext).toBeVisible();
  await expect(picContext.getByRole('menuitem', { name: 'Cut', exact: true }).locator('.ribbon-flyout-glyph svg')).toBeVisible();
  await expect(picContext.getByRole('menuitem', { name: 'Change Picture', exact: true }).locator('.ribbon-flyout-glyph svg')).toBeVisible();
  await expect(picContext.getByRole('menuitem', { name: 'Save as Picture...', exact: true }).locator('.ribbon-flyout-glyph svg')).toBeVisible();
  const groupChevronBox = (await picContext.getByRole('menuitem', { name: 'Group', exact: true }).locator('.ribbon-submenu-chevron').boundingBox())!;
  const bringChevronBox = (await picContext.getByRole('menuitem', { name: 'Bring to Front options', exact: true }).locator('.ribbon-submenu-chevron').boundingBox())!;
  const sendChevronBox = (await picContext.getByRole('menuitem', { name: 'Send to Back options', exact: true }).locator('.ribbon-submenu-chevron').boundingBox())!;
  expect(Math.abs(groupChevronBox.x - bringChevronBox.x)).toBeLessThanOrEqual(1);
  expect(Math.abs(bringChevronBox.x - sendChevronBox.x)).toBeLessThanOrEqual(1);
  await picContext.getByRole('menuitem', { name: 'Bring to Front options', exact: true }).hover();
  const bringSubmenu = page.getByRole('menu', { name: 'Bring to Front submenu' });
  await expect(bringSubmenu.getByRole('menuitem', { name: 'Bring Forward', exact: true })).toBeVisible();
  await picContext.locator('.context-menu-split-main', { hasText: 'Bring to Front' }).hover();
  await expect(bringSubmenu).toHaveCount(0);
  await picContext.getByRole('menuitem', { name: 'Bring to Front options', exact: true }).click();
  await expect(bringSubmenu.getByRole('menuitem', { name: 'Bring Forward', exact: true })).toBeVisible();
  await picContext.getByRole('menuitem', { name: 'Format Picture...', exact: true }).click();
  await expect(formatPane).toBeVisible();
  await expect(formatPane.getByRole('tab', { name: 'Effects' })).toHaveAttribute('aria-selected', 'true');
  await expect(formatPane.locator('select')).toHaveCount(0);
  await expect(formatPane.locator('summary', { hasText: 'Bevel' })).toBeVisible();
  await expect(formatPane.locator('summary', { hasText: '3-D Format' })).toHaveCount(0);
  await expect(formatPane.getByRole('button', { name: 'Shadow Presets', exact: true })).toBeVisible();
  await expect(formatPane.getByRole('button', { name: 'Bevel Presets', exact: true })).toBeVisible();
  await formatPane.getByRole('button', { name: 'Shadow Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'Offset: Bottom Right', exact: true }).click();
  await formatPane.locator('summary', { hasText: 'Reflection' }).click();
  await formatPane.getByRole('button', { name: 'Reflection Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: /Tight Reflection/i }).first().click();
  await expect(renamedPic.locator('.picture-reflection-wrap')).toHaveCount(1);
  await formatPane.getByRole('button', { name: 'Reflection Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'No Reflection', exact: true }).click();
  await expect(renamedPic.locator('.picture-reflection-wrap')).toHaveCount(0);
  await formatPane.getByRole('button', { name: 'Shadow Presets', exact: true }).click();
  await page.getByRole('menuitemradio', { name: 'No Shadow', exact: true }).click();
  await formatPane.getByRole('button', { name: 'Shadow Presets', exact: true }).click();
  await expect(page.getByRole('menuitemradio', { name: 'No Shadow', exact: true })).toHaveAttribute('aria-checked', 'true');
  await page.keyboard.press('Escape');
  await formatPane.getByRole('tab', { name: 'Fill & Line' }).click();
  await formatPane.getByRole('radio', { name: 'Solid line' }).check();
  await expect(formatPane.locator('select[aria-label="Border Dash Type"]')).toHaveCount(0);
  await formatPane.getByRole('button', { name: 'Border Dash Type', exact: true }).click();
  const dashListbox = formatPane.getByRole('listbox', { name: 'Border Dash Type options' });
  await expect(dashListbox).toBeVisible();
  const dashOption = dashListbox.getByRole('option', { name: 'Dash', exact: true });
  await expect(dashOption.locator('svg')).toBeVisible();
  await expect(dashOption.locator('svg line')).toHaveAttribute('stroke-dasharray', '8 4');
  await dashOption.click();
  await expect(renamedPic.locator('.drawing-border-svg rect')).toHaveAttribute('stroke-dasharray', /\d/);
  await formatPane.getByRole('button', { name: 'Close Format Picture' }).click();

  await renamedPic.click({ button: 'right' });
  await expect(picContext).toBeVisible();
  const [contextChangeChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    picContext.getByRole('menuitem', { name: 'Change Picture', exact: true }).click(),
  ]);
  await contextChangeChooser.setFiles({
    name: 'replacement.png',
    mimeType: 'image/png',
    buffer: buildSamplePng(160, 80),
  });

  // Drag to move & keyboard nudge
  const beforeMove = (await renamedPic.boundingBox())!;
  await page.mouse.move(beforeMove.x + beforeMove.width / 2, beforeMove.y + beforeMove.height / 2);
  await page.mouse.down();
  await page.mouse.move(beforeMove.x + beforeMove.width / 2 + 30, beforeMove.y + beforeMove.height / 2 + 20);
  await page.mouse.up();
  const afterMove = (await renamedPic.boundingBox())!;
  expect(afterMove.x).toBeGreaterThan(beforeMove.x + 15);

  await renamedPic.focus();
  await page.keyboard.press('Shift+ArrowRight');
  const afterNudge = (await renamedPic.boundingBox())!;
  expect(afterNudge.x).toBeGreaterThan(afterMove.x + 5);

  // Escape deselects picture and restores grid focus so arrow keys move active cell caret
  await page.keyboard.press('Escape');
  await expect(formatTab).toHaveCount(0);
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name Box' })).toHaveValue('C2');

  // Insert sanitized SVG picture via Place in Cell at C2
  await openInsertTab(page);
  const svgPayload = Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><script>window.__xss=1</script><rect width="120" height="60" fill="#34d399"/></svg>',
    'utf8',
  );
  await page.getByRole('button', { name: 'Pictures', exact: true }).click();
  const [inCellChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('menuitem', { name: 'Place in Cell' }).click(),
  ]);
  await inCellChooser.setFiles({
    name: 'badge.svg',
    mimeType: 'image/svg+xml',
    buffer: svgPayload,
  });
  const inCellPic = page.locator('.drawing-in-cell[aria-label="Picture 1"]');
  await expect(inCellPic).toBeVisible();
  await expect(formatTab).toHaveCount(0);
  expect(await page.evaluate(() => (window as unknown as { __xss?: number }).__xss)).toBeUndefined();

  // Pop out the in-cell picture over cells via its cell corner button, then undo/redo
  await page.getByRole('button', { name: 'Place over Cells', exact: true }).click();
  await expect(page.locator('.drawing-object')).toHaveCount(2);
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.locator('.drawing-object')).toHaveCount(1);
  await expect(inCellPic).toBeVisible();
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(page.locator('.drawing-object')).toHaveCount(2);

  // Multi-select Hero Logo + Picture 1 via Control+Click, Align Left, Multi-Rotate, Group (Context Group submenu + Group Rotation as one object) -> Ungroup -> Regroup
  const secondPic = page.locator('.drawing-object[aria-label="Picture 1"]');
  await renamedPic.click();
  await expect(renamedPic).toHaveClass(/selected/);
  await secondPic.click({ modifiers: ['Control'] });
  await expect(renamedPic).toHaveClass(/selected/);
  await expect(secondPic).toHaveClass(/selected/);

  // Rotating an ungrouped multi-selection applies rotation to all selected pictures
  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Rotate Right 90°', exact: true }).click();
  await expect(renamedPic).toHaveAttribute('style', /rotate\(90deg\)/);
  await expect(secondPic).toHaveAttribute('style', /rotate\(90deg\)/);
  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Rotate Left 90°', exact: true }).click();

  await page.getByRole('button', { name: 'Align', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Align Left', exact: true })).toBeEnabled();
  await page.getByRole('menuitem', { name: 'Align Left', exact: true }).click();
  const alignedBox1 = (await renamedPic.boundingBox())!;
  const alignedBox2 = (await secondPic.boundingBox())!;
  expect(Math.abs(alignedBox1.x - alignedBox2.x)).toBeLessThan(2);

  // Context menu Group opens Group submenu on hover/click and closes when hovering away or leaving menu
  await renamedPic.click({ button: 'right' });
  await picContext.getByRole('menuitem', { name: 'Group', exact: true }).hover();
  const ctxGroupSub = page.getByRole('menu', { name: 'Group submenu' });
  await expect(ctxGroupSub.getByRole('menuitem', { name: 'Group', exact: true })).toBeEnabled();
  await picContext.locator('.context-menu-split-main', { hasText: 'Bring to Front' }).hover();
  await expect(ctxGroupSub).toHaveCount(0);
  await picContext.getByRole('menuitem', { name: 'Group', exact: true }).hover();
  await expect(ctxGroupSub.getByRole('menuitem', { name: 'Group', exact: true })).toBeEnabled();
  await page.mouse.move(10, 10);
  await expect(ctxGroupSub).toHaveCount(0);
  await picContext.getByRole('menuitem', { name: 'Group', exact: true }).click();
  await expect(ctxGroupSub.getByRole('menuitem', { name: 'Group', exact: true })).toBeEnabled();
  await ctxGroupSub.getByRole('menuitem', { name: 'Group', exact: true }).click();

  // Clicking cell deselects; clicking one grouped member selects both and shows group rotation frame
  const gridBox = (await page.locator('[role="grid"]').boundingBox())!;
  await page.mouse.click(gridBox.x + 60, gridBox.y + 38);
  await expect(renamedPic).not.toHaveClass(/selected/);
  await renamedPic.click();
  await expect(renamedPic).toHaveClass(/selected/);
  await expect(secondPic).toHaveClass(/selected/);
  await expect(page.locator('.drawing-group-frame')).toBeVisible();
  await expect(page.locator('[data-drawing-group-rotate="true"]')).toBeVisible();

  // Rotating the group moves member centers around group center AND rotates members
  const beforeGroupBox1 = (await renamedPic.boundingBox())!;
  await page.getByRole('button', { name: 'Rotate', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Rotate Right 90°', exact: true }).click();
  await expect(renamedPic).toHaveAttribute('style', /rotate\(90deg\)/);
  await expect(secondPic).toHaveAttribute('style', /rotate\(90deg\)/);
  const afterGroupBox1 = (await renamedPic.boundingBox())!;
  expect(Math.hypot(afterGroupBox1.x - beforeGroupBox1.x, afterGroupBox1.y - beforeGroupBox1.y)).toBeGreaterThan(2);

  const groupBtn = page.getByRole('button', { name: 'Group', exact: true });
  await groupBtn.click();
  await expect(page.getByRole('menuitem', { name: 'Ungroup', exact: true })).toBeEnabled();
  await page.getByRole('menuitem', { name: 'Ungroup', exact: true }).click();
  await groupBtn.click();
  await expect(page.getByRole('menuitem', { name: 'Regroup', exact: true })).toBeEnabled();
  await page.getByRole('menuitem', { name: 'Regroup', exact: true }).click();

  // Save .exlt to browser workspace and reopen to confirm lossless persistence
  await page.getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(saveDialog).toBeVisible();
  await saveDialog.getByRole('textbox').fill('PicturesWorkbook');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toContainText('PicturesWorkbook');

  await page.reload();
  await page.locator('[role="grid"]').waitFor({ state: 'visible' });
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await page.getByRole('button', { name: /PicturesWorkbook/i }).first().click();
  await expect(page.locator('.drawing-object[aria-label="Hero Logo"]')).toBeVisible();
  await expect(page.locator('.drawing-object[aria-label="Picture 1"]')).toBeVisible();
});
