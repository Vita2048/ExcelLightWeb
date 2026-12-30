import { expect, test } from '@playwright/test';

const appPath = '/ExcelLightWeb/';

test('Home Format menu matches Excel layout, supports Default Width..., Tab Color, Protect Sheet..., and Lock Cell', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  const formatBtn = page.getByRole('button', { name: 'Format', exact: true });
  await formatBtn.click();
  const formatMenu = page.getByRole('menu', { name: 'Format', exact: true });
  await expect(formatMenu).toBeVisible();
  await expect(formatMenu.locator('.ribbon-flyout-heading')).toHaveText([
    'Cell Size',
    'Visibility',
    'Organize Sheets',
    'Protection',
  ]);
  await expect(formatMenu.getByRole('menuitem')).toHaveText([
    'Row Height…',
    'AutoFit Row Height',
    'Column Width…',
    'AutoFit Column Width',
    'Default Width…',
    'Hide & Unhide',
    'Rename Sheet',
    'Move or Copy Sheet…',
    'Tab Color',
    'Protect Sheet…',
    'Format Cells…',
  ]);
  await expect(formatMenu.getByRole('menuitemcheckbox', { name: 'Lock Cell' })).toHaveAttribute('aria-checked', 'true');

  // 1. Default Width... opens dialog and commits atomically
  await formatMenu.getByRole('menuitem', { name: 'Default Width…', exact: true }).click();
  const widthDialog = page.getByRole('dialog', { name: 'Default Width' });
  await expect(widthDialog).toBeVisible();
  await widthDialog.getByRole('spinbutton').fill('120');
  await widthDialog.getByRole('button', { name: 'OK' }).click();
  await expect(widthDialog).toBeHidden();
  await expect(grid).toBeFocused();

  // 2. Tab Color submenu opens on hover, renders square swatches, sets sheet tab color, clears via No Color, and supports Undo
  await formatBtn.click();
  await formatMenu.getByRole('menuitem', { name: 'Tab Color', exact: true }).hover();
  const tabColorMenu = page.getByRole('menu', { name: 'Tab Color', exact: true });
  await expect(tabColorMenu).toBeVisible();
  const firstSwatchBox = await tabColorMenu.locator('.color-swatch').first().boundingBox();
  expect(firstSwatchBox).not.toBeNull();
  expect(Math.abs(firstSwatchBox!.width - firstSwatchBox!.height)).toBeLessThanOrEqual(2);
  await tabColorMenu.getByRole('button', { name: 'Color #FF0000' }).click();
  await expect(grid).toBeFocused();

  const sheetTab = page.locator('.sheet-tabs button[data-sheet-tab]').first();
  await expect(sheetTab).toHaveAttribute('data-tab-color', 'FF0000');

  // Undo clears tab color
  await page.keyboard.press('Control+z');
  await expect(sheetTab).not.toHaveAttribute('data-tab-color');

  // Redo restores, then No Color clears it
  await page.keyboard.press('Control+y');
  await expect(sheetTab).toHaveAttribute('data-tab-color', 'FF0000');
  await formatBtn.click();
  await formatMenu.getByRole('menuitem', { name: 'Tab Color', exact: true }).click();
  await tabColorMenu.getByRole('menuitem', { name: 'No Color', exact: true }).click();
  await expect(sheetTab).not.toHaveAttribute('data-tab-color');

  // 3. Lock Cell toggles checked state and keeps grid focus
  await formatBtn.click();
  await formatMenu.getByRole('menuitemcheckbox', { name: 'Lock Cell' }).click();
  await expect(grid).toBeFocused();
  await formatBtn.click();
  await expect(formatMenu.getByRole('menuitemcheckbox', { name: 'Lock Cell' })).toHaveAttribute('aria-checked', 'false');
  await page.keyboard.press('Escape');

  // 4. Protect Sheet... opens Protect Sheet dialog
  await formatBtn.click();
  await formatMenu.getByRole('menuitem', { name: 'Protect Sheet…', exact: true }).click();
  const protectDialog = page.getByRole('dialog', { name: 'Protect Sheet' });
  await expect(protectDialog).toBeVisible();
  await protectDialog.getByRole('button', { name: 'Cancel' }).click();

  // 5. Unhide Sheet listbox allows multi-select and unhides atomically with single Undo
  const newSheetBtn = page.getByRole('button', { name: 'New sheet' });
  await newSheetBtn.click();
  await newSheetBtn.click();
  await expect(page.locator('.sheet-tabs button[data-sheet-tab]')).toHaveCount(3);

  // Hide first two sheets via Format -> Hide & Unhide -> Hide Sheet
  const hideSheet = async () => {
    await formatBtn.click();
    await formatMenu.getByRole('menuitem', { name: 'Hide & Unhide', exact: true }).click();
    await page.getByRole('menu', { name: 'Hide & Unhide', exact: true }).getByRole('menuitem', { name: 'Hide Sheet', exact: true }).click();
  };
  await hideSheet();
  await hideSheet();
  await expect(page.locator('.sheet-tabs button[data-sheet-tab]')).toHaveCount(1);

  await formatBtn.click();
  await formatMenu.getByRole('menuitem', { name: 'Hide & Unhide', exact: true }).click();
  await page.getByRole('menu', { name: 'Hide & Unhide', exact: true }).getByRole('menuitem', { name: 'Unhide Sheet…', exact: true }).click();
  const unhideDialog = page.getByRole('dialog', { name: 'Unhide' });
  await expect(unhideDialog).toBeVisible();
  const listbox = unhideDialog.locator('select[multiple]');
  await expect(listbox).toBeVisible();
  const optionValues = await listbox.locator('option').evaluateAll(opts => opts.map(o => (o as HTMLOptionElement).value));
  expect(optionValues).toHaveLength(2);
  await listbox.selectOption(optionValues);
  await unhideDialog.getByRole('button', { name: 'OK' }).click();
  await expect(unhideDialog).toBeHidden();
  await expect(page.locator('.sheet-tabs button[data-sheet-tab]')).toHaveCount(3);

  // Single Undo re-hides both sheets
  await page.keyboard.press('Control+z');
  await expect(page.locator('.sheet-tabs button[data-sheet-tab]')).toHaveCount(1);

  // 6. More Colors... in Tab Color shows palette icon and opens Excel-style Colors dialog (Standard + Custom tabs)
  await formatBtn.click();
  await formatMenu.getByRole('menuitem', { name: 'Tab Color', exact: true }).click();
  const moreColorsBtn = tabColorMenu.getByRole('menuitem', { name: 'More Colors…', exact: true });
  await expect(moreColorsBtn.locator('svg')).toBeVisible();
  await moreColorsBtn.click();

  const colorsDialog = page.getByRole('dialog', { name: 'Tab Color' });
  await expect(colorsDialog).toBeVisible();
  const standardTab = colorsDialog.getByRole('tab', { name: 'Standard' });
  await expect(standardTab).toBeVisible();
  await expect(colorsDialog.getByRole('tab', { name: 'Custom' })).toBeVisible();
  const tabStyle = await standardTab.evaluate(el => {
    const cs = getComputedStyle(el);
    return {
      borderRadius: cs.borderRadius,
      borderBottomWidth: cs.borderBottomWidth,
      backgroundColor: cs.backgroundColor,
    };
  });
  expect(tabStyle.borderRadius).toBe('6px 6px 0px 0px');
  expect(tabStyle.borderBottomWidth).toBe('0px');
  expect(tabStyle.backgroundColor).toBe('rgb(50, 50, 50)');
  await expect(colorsDialog.getByLabel('Color preview')).toBeVisible();
  // Grayscale row must not overlap the preview column ("Current" label)
  const grayBox = await colorsDialog.getByRole('group', { name: 'Grayscale colors' }).boundingBox();
  const previewBox = await colorsDialog.getByLabel('Color preview').boundingBox();
  expect(grayBox).not.toBeNull();
  expect(previewBox).not.toBeNull();
  expect(grayBox!.x + grayBox!.width).toBeLessThanOrEqual(previewBox!.x);
  // Transparency slider is omitted for Tab Color
  await expect(colorsDialog.getByRole('slider', { name: 'Transparency' })).toHaveCount(0);
  // Switching between Standard and Custom must not resize the dialog
  const customBox = await colorsDialog.boundingBox();
  await colorsDialog.getByRole('tab', { name: 'Standard' }).click();
  await expect(colorsDialog.getByRole('group', { name: 'Standard color honeycomb' })).toBeVisible();
  const standardBox = await colorsDialog.boundingBox();
  expect(customBox).not.toBeNull();
  expect(standardBox).not.toBeNull();
  expect(Math.abs(customBox!.width - standardBox!.width)).toBeLessThanOrEqual(1);
  expect(Math.abs(customBox!.height - standardBox!.height)).toBeLessThanOrEqual(1);
  await colorsDialog.getByRole('tab', { name: 'Custom' }).click();
  await colorsDialog.getByRole('textbox', { name: 'Custom color hex' }).fill('#12AB34');
  await colorsDialog.getByRole('button', { name: 'Apply custom color' }).click();
  await expect(colorsDialog).toBeHidden();
  await expect(sheetTab).toHaveAttribute('data-tab-color', '12AB34');
});
