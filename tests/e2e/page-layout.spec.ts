import { expect, test } from '@playwright/test';

const appPath = '/ExcelLightWeb/';

test('Page Layout ribbon updates setup, keeps grid focus, and commits fixed-size Page Setup dialog', async ({ page }) => {
  await page.goto(appPath);

  const pageLayoutTab = page.getByRole('tab', { name: 'Page Layout', exact: true });
  await pageLayoutTab.click();
  await expect(page.locator('.ribbon-panel:not([hidden]) > fieldset > legend')).toHaveText([
    'Themes',
    'Page Setup',
    'Scale to Fit',
    'Sheet Options',
  ]);

  // Orientation flyout -> Landscape keeps focus on the worksheet grid.
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await page.getByRole('button', { name: 'Orientation', exact: true }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Landscape' }).click();
  await page.keyboard.press('ArrowDown');
  await expect(nameBox).toHaveValue('A2');

  // Scale to Fit width dropdown changes scale mode to Fit to 1 page wide and disables Scale input.
  await page.getByRole('button', { name: 'Fit to Width' }).click();
  await page.getByRole('menuitemcheckbox', { name: '1 page' }).click();
  await expect(page.getByLabel('Scale Percent')).toBeDisabled();

  // Reset Fit to Width -> Automatic re-enables Scale input.
  await page.getByRole('button', { name: 'Fit to Width' }).click();
  await page.getByRole('menuitemcheckbox', { name: 'Automatic' }).click();
  await expect(page.getByLabel('Scale Percent')).toBeEnabled();

  // More Pages... opens Page Setup dialog on Page tab.
  await page.getByRole('button', { name: 'Fit to Width' }).click();
  await page.getByRole('menuitem', { name: 'More Pages...' }).click();
  await expect(page.getByRole('dialog', { name: 'Page Setup' })).toBeVisible();
  await page.getByRole('dialog', { name: 'Page Setup' }).getByRole('button', { name: 'Cancel' }).click();

  // Scale Percent input accepts typing, Escape reverts and returns focus to grid, Enter commits and returns focus.
  const scaleInput = page.getByLabel('Scale Percent');
  await scaleInput.click();
  await expect(scaleInput).toBeFocused();
  await scaleInput.fill('80');
  await scaleInput.press('Escape');
  await expect(scaleInput).toHaveValue('100');
  await expect(page.getByRole('grid')).toBeFocused();

  await scaleInput.click();
  await scaleInput.fill('75');
  await scaleInput.press('Enter');
  await expect(scaleInput).toHaveValue('75');
  await expect(page.getByRole('grid')).toBeFocused();

  // Sheet Options Print Gridlines toggle commits cleanly and preserves arrow navigation.
  const printGridlines = page.locator('.sheet-options-col').first().getByLabel('Print');
  await printGridlines.check();
  await expect(printGridlines).toBeChecked();
  await page.keyboard.press('ArrowRight');
  await expect(nameBox).toHaveValue('B2');

  // Open Page Setup dialog via launcher and verify fixed window dimensions across all 4 tabs.
  await page.getByRole('button', { name: 'Page Setup', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Page Setup' });
  await expect(dialog).toBeVisible();
  const initialBox = await dialog.boundingBox();
  expect(initialBox).not.toBeNull();
  const tabpane = dialog.locator('.page-setup-tabpane');
  const expectNoVerticalScroll = async (tabName: string) => {
    const metrics = await tabpane.evaluate(el => ({
      scrollHeight: el.scrollHeight,
      clientHeight: el.clientHeight,
    }));
    expect(metrics.scrollHeight, `${tabName} tab should fit without vertical scrollbar`).toBeLessThanOrEqual(metrics.clientHeight);
  };
  await expectNoVerticalScroll('Page');

  await dialog.getByRole('tab', { name: 'Margins' }).click();
  const marginsBox = await dialog.boundingBox();
  expect(marginsBox!.width).toBeCloseTo(initialBox!.width, 1);
  expect(marginsBox!.height).toBeCloseTo(initialBox!.height, 1);
  await expectNoVerticalScroll('Margins');
  await dialog.getByLabel('Top margin').fill('1.2');

  await dialog.getByRole('tab', { name: 'Header/Footer' }).click();
  const hfBox = await dialog.boundingBox();
  expect(hfBox!.width).toBeCloseTo(initialBox!.width, 1);
  expect(hfBox!.height).toBeCloseTo(initialBox!.height, 1);
  await expectNoVerticalScroll('Header/Footer');

  // Edit via Custom Header... sub-dialog and confirm live preview updates.
  await dialog.getByRole('button', { name: 'Custom Header...' }).click();
  const customHeader = page.getByRole('dialog', { name: 'Custom Header' });
  await expect(customHeader).toBeVisible();
  await customHeader.getByRole('textbox', { name: 'center section' }).fill('Report &[Tab]');
  await customHeader.getByRole('button', { name: 'OK' }).click();
  await expect(customHeader).toBeHidden();
  await expect(dialog.getByLabel('Header preview')).toContainText('Report Sheet1');

  await dialog.getByRole('tab', { name: 'Sheet' }).click();
  const sheetBox = await dialog.boundingBox();
  expect(sheetBox!.width).toBeCloseTo(initialBox!.width, 1);
  expect(sheetBox!.height).toBeCloseTo(initialBox!.height, 1);
  await expectNoVerticalScroll('Sheet');
  const sheetPaddingBalance = await tabpane.evaluate(el => {
    const panel = el.querySelector<HTMLElement>('.page-setup-sheet-tab')!;
    const paneRect = el.getBoundingClientRect();
    const firstChild = panel.firstElementChild!.getBoundingClientRect();
    const lastChild = panel.lastElementChild!.getBoundingClientRect();
    return {
      topSpace: firstChild.top - paneRect.top,
      bottomSpace: paneRect.bottom - lastChild.bottom,
    };
  });
  expect(Math.abs(sheetPaddingBalance.bottomSpace - sheetPaddingBalance.topSpace)).toBeLessThanOrEqual(8);

  await dialog.getByRole('textbox', { name: 'Print area' }).fill('$A$1:$D$10');
  await dialog.getByRole('textbox', { name: 'Rows to repeat at top' }).fill('$1:$1');

  // Verify checkbox label aligns inline (input + text on same horizontal line).
  const gridlinesCheckbox = dialog.getByRole('checkbox', { name: 'Gridlines' });
  const cbBox = await gridlinesCheckbox.boundingBox();
  const labelBox = await gridlinesCheckbox.locator('xpath=..').boundingBox();
  expect(Math.abs((cbBox!.y + cbBox!.height / 2) - (labelBox!.y + labelBox!.height / 2))).toBeLessThan(6);

  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(dialog).toBeHidden();

  // Reopen and verify values persisted in the live workbook snapshot.
  await page.getByRole('button', { name: 'Print Titles', exact: true }).click();
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('textbox', { name: 'Print area' })).toHaveValue('$A$1:$D$10');
  await expect(dialog.getByRole('textbox', { name: 'Rows to repeat at top' })).toHaveValue('$1:$1');
  await dialog.getByRole('button', { name: 'Cancel' }).click();
  await expect(dialog).toBeHidden();
});
