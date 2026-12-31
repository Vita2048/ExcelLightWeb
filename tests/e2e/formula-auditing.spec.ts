import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';

async function go(page: Page, address: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
}

async function enter(page: Page, address: string, source: string) {
  await go(page, address);
  const editor = page.getByRole('textbox', { name: 'Formula bar' });
  await editor.fill(source);
  await editor.press('Enter');
}

function cell(page: Page, address: string, value: string) {
  return page.getByRole('gridcell', { name: address + ', ' + value, exact: true });
}

test('Formula Auditing ribbon controls, arrow tracing, and grid focus preservation', async ({ page }) => {
  await page.goto(path);
  await enter(page, 'A1', '10');
  await enter(page, 'B1', '=A1*2');
  await enter(page, 'C1', '=B1+5');
  await expect(cell(page, 'C1', '25')).toBeAttached();

  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  const group = page.locator('fieldset', { hasText: 'Formula Auditing' });
  await expect(group.getByRole('button', { name: 'Trace Precedents', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Trace Dependents', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Remove Arrows', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Show Formulas', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Error Checking', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Evaluate Formula', exact: true })).toBeVisible();
  await expect(group.getByRole('button', { name: 'Watch Window', exact: true })).toBeVisible();

  // Error Checking dropdown has Circular References disabled when there are no cycles
  await group.getByRole('button', { name: 'Error Checking options', exact: true }).click();
  const errMenu = page.getByRole('menu', { name: 'Error Checking options' });
  await expect(errMenu).toBeVisible();
  await expect(errMenu.getByRole('menuitem', { name: 'Error Checking...' })).toBeVisible();
  await expect(errMenu.getByRole('menuitem', { name: 'Trace Error' })).toBeVisible();
  await expect(errMenu.getByRole('menuitem', { name: 'Circular References' })).toBeDisabled();
  await page.keyboard.press('Escape');

  await go(page, 'C1');
  const canvas = page.locator('canvas.worksheet-canvas');
  const beforeTrace = await canvas.screenshot();

  // Clicking Trace Precedents draws arrows and keeps focus on the worksheet grid
  await group.getByRole('button', { name: 'Trace Precedents', exact: true }).click();
  const afterStep1 = await canvas.screenshot();
  expect(Buffer.compare(beforeTrace, afterStep1)).not.toBe(0);

  await page.keyboard.press('ArrowDown');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C2');

  // Trace second level from C1
  await go(page, 'C1');
  await group.getByRole('button', { name: 'Trace Precedents', exact: true }).click();
  const afterStep2 = await canvas.screenshot();
  expect(Buffer.compare(afterStep1, afterStep2)).not.toBe(0);

  // Remove Precedent Arrows peels back one level, then Remove Arrows clears all
  await group.getByRole('button', { name: 'Remove Arrows options', exact: true }).click();
  const removeMenu = page.getByRole('menu', { name: 'Remove Arrows options' });
  await removeMenu.getByRole('menuitem', { name: 'Remove Precedent Arrows' }).click();
  const afterPeel = await canvas.screenshot();
  expect(Buffer.compare(afterStep2, afterPeel)).not.toBe(0);

  await group.getByRole('button', { name: 'Remove Arrows', exact: true }).click();
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('D1');

  // Circular References warning dialog, automatic blue cycle arrows, status bar notice, and submenu navigation
  const beforeCycle = await canvas.screenshot();
  await enter(page, 'E1', '=F1+1');
  await enter(page, 'F1', '=E1+1');
  const circDialog = page.getByRole('dialog', { name: 'Circular Reference Warning' });
  await expect(circDialog).toBeVisible();
  await expect(circDialog).toContainText('one or more circular references');
  await circDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(circDialog).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'E1, 0', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'F1, 0', exact: true })).toBeAttached();
  await expect(page.locator('.status-bar')).toContainText('Circular References:');
  const afterCycle = await canvas.screenshot();
  expect(Buffer.compare(beforeCycle, afterCycle)).not.toBe(0);
  await go(page, 'A1');
  await group.getByRole('button', { name: 'Error Checking options', exact: true }).click();
  const circItem = page.getByRole('menu', { name: 'Error Checking options' }).getByRole('menuitem', { name: 'Circular References' });
  await expect(circItem).toBeEnabled();
  await circItem.click();
  const circSubmenu = page.getByRole('menu', { name: 'Circular References' });
  await expect(circSubmenu.getByRole('menuitem', { name: 'Sheet1!E1' })).toBeVisible();
  await circSubmenu.getByRole('menuitem', { name: 'Sheet1!F1' }).click();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('F1');

  // Removing the circular reference clears the status warning and the blue cycle arrows automatically
  await enter(page, 'F1', '10');
  await expect(page.locator('.status-bar')).not.toContainText('Circular References:');
  const afterFixed = await canvas.screenshot();
  expect(Buffer.compare(afterCycle, afterFixed)).not.toBe(0);
  // Clicking Remove Arrows after automatic cleanup leaves the canvas identical (no leftover blue arrows).
  await group.getByRole('button', { name: 'Remove Arrows', exact: true }).click();
  const afterRemoveClick = await canvas.screenshot();
  expect(Buffer.compare(afterFixed, afterRemoveClick)).toBe(0);
});

test('Evaluate Formula supports step-by-step evaluation, Step In, Step Out, and Restart', async ({ page }) => {
  await page.goto(path);
  await enter(page, 'A1', '10');
  await enter(page, 'B1', '=A1*3');
  await enter(page, 'C1', '=B1+7');
  await expect(cell(page, 'C1', '37')).toBeAttached();

  await go(page, 'C1');
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Evaluate Formula', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Evaluate Formula' });
  await expect(dialog).toBeVisible();
  await expect(dialog.locator('.eval-formula-ref')).toHaveText('Sheet1!$C$1');
  const box = dialog.locator('.eval-formula-box');
  await expect(box.locator('u')).toHaveText('B1');

  // Step Into B1
  await dialog.getByRole('button', { name: 'Step In', exact: true }).click();
  await expect(dialog.locator('.eval-formula-ref')).toHaveText('Sheet1!$B$1');
  await expect(box.locator('u')).toHaveText('A1');

  // Evaluate A1 -> 10
  await dialog.getByRole('button', { name: 'Evaluate', exact: true }).click();
  await expect(box.locator('em')).toHaveText('10');

  // Step Out -> substitutes 30 into parent C1
  await dialog.getByRole('button', { name: 'Step Out', exact: true }).click();
  await expect(dialog.locator('.eval-formula-ref')).toHaveText('Sheet1!$C$1');
  await expect(box.locator('em')).toHaveText('30');
  await expect(box.locator('u')).toHaveText('30+7');

  // Final Evaluate -> 37 and button becomes Restart
  await dialog.getByRole('button', { name: 'Evaluate', exact: true }).click();
  await expect(box).toHaveText('37');
  await expect(box.locator('em')).toHaveText('37');

  const restartBtn = dialog.getByRole('button', { name: 'Restart', exact: true });
  await expect(restartBtn).toBeVisible();
  await restartBtn.click();
  await expect(box.locator('u')).toHaveText('B1');

  await dialog.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(dialog).toHaveCount(0);
});

test('Error Checking steps through errors, traces errors, and opens Evaluate Formula', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();

  // Clean sheet reports complete
  await page.getByRole('button', { name: 'Error Checking', exact: true }).click();
  const cleanDialog = page.getByRole('dialog', { name: 'Error Checking' });
  await expect(cleanDialog).toContainText('The error check is complete for the entire sheet.');
  await cleanDialog.getByRole('button', { name: 'Close', exact: true }).click();

  // Populate two error cells
  await enter(page, 'A1', '=1/0');
  await enter(page, 'B1', '=A1+5');
  await expect(cell(page, 'B1', '#DIV/0!')).toBeAttached();

  await go(page, 'C5');
  await page.getByRole('button', { name: 'Error Checking', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Error Checking' });
  await expect(dialog).toContainText('Error in cell Sheet1!$A$1');
  await expect(dialog).toContainText('1 of 2');
  await expect(dialog).toContainText('#DIV/0!');

  await dialog.getByRole('button', { name: 'Next', exact: true }).click();
  await expect(dialog).toContainText('Error in cell Sheet1!$B$1');
  await expect(dialog).toContainText('2 of 2');

  // Verify no button text overflows in the Excel-style Error Checking layout
  const overflowCount = await dialog.locator('button').evaluateAll(buttons =>
    buttons.filter(btn => btn.scrollWidth > btn.clientWidth + 1).length,
  );
  expect(overflowCount).toBe(0);

  await dialog.getByRole('button', { name: 'Show Calculation Steps', exact: true }).click();
  await expect(page.getByRole('dialog', { name: 'Error Checking' })).toHaveCount(0);
  const evalDialog = page.getByRole('dialog', { name: 'Evaluate Formula' });
  await expect(evalDialog).toBeVisible();
  await expect(evalDialog.locator('.eval-formula-ref')).toHaveText('Sheet1!$B$1');
  await evalDialog.getByRole('button', { name: 'Close', exact: true }).click();
});

test('Watch Window floats, moves by header drag, resizes, updates live, and closes', async ({ page }) => {
  await page.goto(path);
  await enter(page, 'A1', '4');
  await enter(page, 'B1', '=A1*10');
  await expect(cell(page, 'B1', '40')).toBeAttached();

  await page.getByRole('button', { name: 'New sheet' }).click();
  await go(page, 'C3');

  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Watch Window', exact: true }).click();

  const pane = page.getByRole('region', { name: 'Watch Window' });
  await expect(pane).toBeVisible();
  const initialBox = (await pane.boundingBox())!;

  // Move floating Watch Window via its header
  const header = pane.locator('.watch-window-header');
  const headerBox = (await header.boundingBox())!;
  await page.mouse.move(headerBox.x + headerBox.width / 2, headerBox.y + headerBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(headerBox.x + headerBox.width / 2 - 40, headerBox.y + headerBox.height / 2 - 60);
  await page.mouse.up();
  const movedBox = (await pane.boundingBox())!;
  expect(movedBox.x).toBeLessThan(initialBox.x);
  expect(movedBox.y).toBeLessThan(initialBox.y);

  // Resize via bottom-right corner handle
  const se = pane.locator('.watch-window-resize-se');
  const seBox = (await se.boundingBox())!;
  await page.mouse.move(seBox.x + seBox.width / 2, seBox.y + seBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(seBox.x + seBox.width / 2 + 60, seBox.y + seBox.height / 2 + 45);
  await page.mouse.up();
  const resizedBox = (await pane.boundingBox())!;
  expect(resizedBox.width).toBeGreaterThan(movedBox.width);
  expect(resizedBox.height).toBeGreaterThan(movedBox.height);

  await pane.getByRole('button', { name: 'Add Watch...', exact: true }).click();

  const addDialog = page.getByRole('dialog', { name: 'Add Watch' });
  await expect(addDialog).toBeVisible();
  await addDialog.getByRole('textbox').fill('Sheet1!B1');
  await addDialog.getByRole('button', { name: 'Add', exact: true }).click();
  await expect(addDialog).toHaveCount(0);

  const watchRow = pane.locator('tbody tr', { hasText: 'Sheet1' });
  await expect(watchRow).toContainText('B1');
  await expect(watchRow).toContainText('40');
  await expect(watchRow).toContainText('=A1*10');

  // Edit Sheet1!A1 while on Sheet1 and verify Watch Window updates live
  await page.getByRole('button', { name: 'Sheet1', exact: true }).click();
  await enter(page, 'A1', '9');
  await expect(watchRow).toContainText('90');

  // Switch back to Sheet2 and double-click the Watch Window row to jump to Sheet1!B1
  await page.getByRole('button', { name: 'Sheet2', exact: true }).click();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C3');
  await watchRow.dblclick();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');
  await expect(page.getByRole('button', { name: 'Sheet1', exact: true })).toHaveAttribute('aria-current', 'true');

  // Select, Delete Watch, test Ctrl/Shift/Ctrl+A multi-select, and close Watch Window
  await watchRow.click();
  await pane.getByRole('button', { name: 'Delete Watch', exact: true }).click();
  await expect(pane.locator('tbody')).toContainText('Click Add Watch...');

  // Add a 3-cell range watch (Sheet1!A1:A3) and test Ctrl+Click, Shift+Click, and Ctrl+A
  await pane.getByRole('button', { name: 'Add Watch...', exact: true }).click();
  const multiAdd = page.getByRole('dialog', { name: 'Add Watch' });
  await multiAdd.getByRole('textbox').fill('Sheet1!A1:A3');
  await multiAdd.getByRole('button', { name: 'Add', exact: true }).click();

  const watchRows = pane.locator('tbody tr');
  await expect(watchRows).toHaveCount(3);
  await watchRows.nth(0).click();
  await expect(watchRows.nth(0)).toHaveAttribute('aria-selected', 'true');
  await watchRows.nth(2).click({ modifiers: ['ControlOrMeta'] });
  await expect(watchRows.nth(0)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(2)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(1)).toHaveAttribute('aria-selected', 'false');

  await watchRows.nth(0).click();
  await watchRows.nth(2).click({ modifiers: ['Shift'] });
  await expect(watchRows.nth(0)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(1)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(2)).toHaveAttribute('aria-selected', 'true');

  await watchRows.nth(1).click();
  await expect(watchRows.nth(0)).toHaveAttribute('aria-selected', 'false');
  await watchRows.nth(1).press('ControlOrMeta+a');
  await expect(watchRows.nth(0)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(1)).toHaveAttribute('aria-selected', 'true');
  await expect(watchRows.nth(2)).toHaveAttribute('aria-selected', 'true');

  await pane.getByRole('button', { name: 'Delete Watch', exact: true }).click();
  await expect(pane.locator('tbody')).toContainText('Click Add Watch...');

  await pane.getByRole('button', { name: 'Close Watch Window', exact: true }).click();
  await expect(pane).toHaveCount(0);
});

test('in-cell error smart-tag menu ignores errors and Options resets ignored errors and persists settings', async ({ page }) => {
  await page.goto(path);
  await enter(page, 'C3', '=UnknownFunc(1)');
  await expect(cell(page, 'C3', '#NAME?')).toBeAttached();

  await go(page, 'C3');
  const smartTag = page.getByRole('button', { name: 'Error checking options', exact: true });
  await expect(smartTag).toBeVisible();
  await smartTag.click();

  const menu = page.getByRole('menu', { name: 'Error checking options' });
  await expect(menu).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Invalid Name Error' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Help on this Error' })).toHaveCount(0);
  await expect(menu.getByRole('menuitem', { name: 'Show Calculation Steps' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Ignore Error' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Edit in Formula Bar' })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Error Checking Options...' })).toBeVisible();

  // Ignore Error hides smart-tag
  await menu.getByRole('menuitem', { name: 'Ignore Error' }).click();
  await expect(smartTag).toHaveCount(0);

  // Open Error Checking -> reports complete because C3 is ignored -> open Options...
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Error Checking', exact: true }).click();
  const ecDialog = page.getByRole('dialog', { name: 'Error Checking' });
  await expect(ecDialog).toContainText('The error check is complete for the entire sheet.');
  await ecDialog.getByRole('button', { name: 'Options...', exact: true }).click();

  const options = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await expect(options).toBeVisible();
  await expect(options.getByRole('listbox', { name: 'Options categories' }).getByRole('option')).toHaveText(['General', 'Formulas', 'Advanced']);
  await expect(options.getByRole('option', { name: 'Formulas', exact: true })).toHaveAttribute('aria-selected', 'true');
  await options.getByRole('button', { name: 'Reset Ignored Errors', exact: true }).click();

  // Toggle background error checking off and back on, then verify smart-tag returns after OK
  const bgCheck = options.getByLabel('Enable background error checking');
  await expect(bgCheck).toBeChecked();
  await bgCheck.uncheck();
  await expect(options.getByRole('button', { name: 'Indicate errors using this color' })).toBeDisabled();
  await bgCheck.check();
  await options.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(smartTag).toBeVisible();

  // Edit in Formula Bar brings focus to Formula Bar with caret at the end of its content
  await smartTag.click();
  await page.getByRole('menu', { name: 'Error checking options' }).getByRole('menuitem', { name: 'Edit in Formula Bar' }).click();
  const formulaBar = page.getByRole('textbox', { name: 'Formula bar' });
  await expect(formulaBar).toBeFocused();
  const caret = await formulaBar.evaluate(el => {
    const input = el as HTMLTextAreaElement;
    return { start: input.selectionStart, end: input.selectionEnd, len: input.value.length };
  });
  expect(caret.len).toBe('=UnknownFunc(1)'.length);
  expect(caret.start).toBe(caret.len);
  expect(caret.end).toBe(caret.len);
});
