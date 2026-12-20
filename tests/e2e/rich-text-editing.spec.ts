import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';

async function go(page: Page, address: string) {
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill(address);
  await nameBox.press('Enter');
  return page.getByRole('grid');
}

function cell(page: Page, address: string, value: string) {
  return page.getByRole('gridcell', { name: address + ', ' + value, exact: true });
}

async function selectFormulaRange(page: Page, start: number, end: number) {
  const formula = page.getByRole('textbox', { name: 'Formula bar' });
  await formula.click();
  await formula.evaluate((node, range) => {
    const input = node as HTMLTextAreaElement;
    input.focus();
    input.setSelectionRange(range.start, range.end);
    input.dispatchEvent(new Event('select', { bubbles: true }));
  }, { start, end });
}

test('bolds a formula-bar selection, commits it, and Escape restores the previous cell', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await grid.pressSequentially('Hello');
  await page.getByRole('textbox', { name: 'Edit A1' }).press('Enter');
  await expect(cell(page, 'A1', 'Hello')).toBeAttached();
  // Enter moves the active cell down. Return to A1 before editing its formula bar.
  await go(page, 'A1');

  await selectFormulaRange(page, 1, 4);
  await page.keyboard.press('Control+b');
  const formula = page.getByRole('textbox', { name: 'Formula bar' });
  await expect(formula).toBeFocused();
  await expect(formula).toHaveValue('Hello');
  await expect(page.locator('[data-cell-editor="formula"][data-rich-editor="true"]')).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Bold', exact: true })).toHaveAttribute('aria-pressed', 'true');
  await formula.press('Enter');
  await expect(cell(page, 'A1', 'Hello')).toBeAttached();

  await go(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('Hello');
  await expect(page.locator('[data-rich-editor="true"]')).toHaveCount(0);
  await grid.press('F2');
  const inline = page.locator('[data-cell-editor="inline"][data-rich-editor="true"]');
  await expect(inline.locator('span').nth(1)).toHaveText('ell');
  await expect(inline.locator('span').nth(1)).toHaveCSS('font-weight', '700');
  await page.keyboard.press('Escape');
  await expect(grid).toBeFocused();
  await expect(cell(page, 'A1', 'Hello')).toBeAttached();

  await grid.press('F2');
  await expect(inline).toBeFocused();
  await inline.evaluate(node => {
    const target = node.querySelectorAll('span')[1]?.firstChild;
    if (!target) return;
    const range = document.createRange();
    range.setStart(target, 0);
    range.setEnd(target, target.textContent?.length ?? 0);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
  });
  await page.keyboard.press('Control+i');
  await expect(inline.locator('span').nth(1)).toHaveCSS('font-style', 'italic');
  await page.keyboard.press('Escape');
  await expect(grid).toBeFocused();
  await go(page, 'A1');
  await grid.press('F2');
  await expect(inline.locator('span').nth(1)).toHaveCSS('font-style', 'normal');
});

test('Format Cells strikethrough applies to the selected characters without leaving the editor', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await grid.pressSequentially('Hello');
  const inline = page.getByRole('textbox', { name: 'Edit A1' });
  await inline.evaluate(node => {
    const input = node as HTMLTextAreaElement;
    input.setSelectionRange(0, 5);
    input.dispatchEvent(new Event('select', { bubbles: true }));
  });
  await page.keyboard.press('Control+1');
  const dialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('checkbox', { name: 'Strikethrough' }).check();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  const rich = page.locator('[data-cell-editor="inline"][data-rich-editor="true"]');
  await expect(rich).toBeFocused();
  await expect(rich.locator('span').first()).toHaveCSS('text-decoration-line', /line-through/);
  await page.keyboard.press('Enter');
  await expect(cell(page, 'A1', 'Hello')).toBeAttached();
  await go(page, 'A1');
  await grid.press('F2');
  await expect(rich.locator('span').first()).toHaveCSS('text-decoration-line', /line-through/);
});

test('double-clicking a word in the cell editor opens the font mini toolbar for that word', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await grid.pressSequentially('Alpha Beta');
  await page.getByRole('textbox', { name: 'Edit A1' }).press('Enter');
  await go(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('Alpha Beta');
  await grid.press('F2');
  const inline = page.getByRole('textbox', { name: 'Edit A1' });
  await inline.evaluate(node => {
    const input = node as HTMLTextAreaElement;
    const start = input.value.indexOf('Beta');
    input.focus();
    input.setSelectionRange(start, start + 4);
    input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
  });
  const toolbar = page.getByRole('toolbar', { name: 'Cell text formatting' });
  await expect(toolbar).toBeVisible();
  await toolbar.getByRole('button', { name: 'Bold', exact: true }).click();
  const rich = page.locator('[data-cell-editor="inline"][data-rich-editor="true"]');
  await expect(rich).toBeFocused();
  await expect(rich.locator('span', { hasText: 'Beta' })).toHaveCSS('font-weight', '700');
  await expect(rich.locator('span', { hasText: 'Alpha' })).toHaveCSS('font-weight', '400');
  await expect(page.locator('[data-cell-editor="formula"][data-rich-editor="true"]')).toHaveCount(0);
  await page.keyboard.press('Enter');
  await go(page, 'A1');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('Alpha Beta');
  await grid.press('F2');
  await expect(rich.locator('span', { hasText: 'Beta' })).toHaveCSS('font-weight', '700');
  await expect(rich.locator('span', { hasText: 'Alpha' })).toHaveCSS('font-weight', '400');
});

test('cell mini toolbar aligns the cell horizontally and vertically while editing and keeps the edit', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Row Height…' }).click();
  const heightDialog = page.getByRole('dialog', { name: 'Row Height', exact: true });
  await heightDialog.getByRole('spinbutton', { name: 'Size in pixels' }).fill('100');
  await heightDialog.getByRole('button', { name: 'OK' }).click();
  await go(page, 'A1');
  await grid.pressSequentially('Alpha Beta');
  await page.getByRole('textbox', { name: 'Edit A1' }).press('Enter');
  await go(page, 'A1');
  await grid.press('F2');
  const inline = page.getByRole('textbox', { name: 'Edit A1' });
  await inline.evaluate(node => {
    const input = node as HTMLTextAreaElement;
    const start = input.value.indexOf('Beta');
    input.focus();
    input.setSelectionRange(start, start + 4);
    input.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
  });
  const toolbar = page.getByRole('toolbar', { name: 'Cell text formatting' });
  const wrap = page.locator('.inline-cell-editor-wrap');
  await toolbar.getByRole('button', { name: 'Center', exact: true }).click();
  await expect(inline).toHaveCSS('text-align', 'center');
  await expect(toolbar.getByRole('button', { name: 'Center', exact: true })).toHaveAttribute('aria-pressed', 'true');

  // Switch to rich-text mode by bolding "Beta", then verify immediate vertical alignment movement and symmetry.
  await toolbar.getByRole('button', { name: 'Bold', exact: true }).click();
  const rich = page.locator('[data-cell-editor="inline"][data-rich-editor="true"]');
  await expect(rich).toBeVisible();

  await toolbar.getByRole('button', { name: 'Top Align' }).click();
  await expect(toolbar.getByRole('button', { name: 'Top Align' })).toHaveAttribute('aria-pressed', 'true');
  const topWrap = (await wrap.boundingBox())!;
  const topRich = (await rich.boundingBox())!;
  expect(topRich.y - topWrap.y).toBeLessThan(8);

  await toolbar.getByRole('button', { name: 'Middle Align' }).click();
  await expect(toolbar.getByRole('button', { name: 'Middle Align' })).toHaveAttribute('aria-pressed', 'true');
  const midWrap = (await wrap.boundingBox())!;
  const midRich = (await rich.boundingBox())!;
  expect(Math.abs((midRich.y - midWrap.y) - ((midWrap.y + midWrap.height) - (midRich.y + midRich.height)))).toBeLessThanOrEqual(2);
  expect(midRich.y).toBeGreaterThan(topRich.y + 10);

  await toolbar.getByRole('button', { name: 'Bottom Align' }).click();
  await expect(toolbar.getByRole('button', { name: 'Bottom Align' })).toHaveAttribute('aria-pressed', 'true');
  const botWrap = (await wrap.boundingBox())!;
  const botRich = (await rich.boundingBox())!;
  expect((botWrap.y + botWrap.height) - (botRich.y + botRich.height)).toBeLessThan(8);
  expect(botRich.y).toBeGreaterThan(midRich.y + 10);

  await page.keyboard.press('Enter');
  await go(page, 'A1');
  await grid.press('F2');
  await expect(page.getByRole('toolbar', { name: 'Cell text formatting' })).toHaveCount(0);
});

test('F2 editing applies ribbon and toolbar alignment to the open editor immediately', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await grid.pressSequentially('Alpha');
  await page.getByRole('textbox', { name: 'Edit A1' }).press('Enter');
  await go(page, 'A1');
  await grid.press('F2');
  const inline = page.getByRole('textbox', { name: 'Edit A1' });
  await page.getByRole('button', { name: 'Center', exact: true }).first().click();
  await expect(inline).toBeVisible();
  await expect(inline).toHaveCSS('text-align', 'center');
});

test('Format Cells commits both a font run edit and a cell-level alignment change without stale-basis error', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await grid.pressSequentially('Hello');
  const inline = page.getByRole('textbox', { name: 'Edit A1' });
  await inline.evaluate(node => {
    const input = node as HTMLTextAreaElement;
    input.setSelectionRange(0, 5);
    input.dispatchEvent(new Event('select', { bubbles: true }));
  });
  await page.keyboard.press('Control+1');
  const dialog = page.getByRole('dialog', { name: 'Format Cells' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('checkbox', { name: 'Strikethrough' }).check();
  await dialog.getByRole('tab', { name: 'Alignment' }).click();
  await dialog.getByRole('combobox', { name: 'Horizontal alignment' }).selectOption('center');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await expect(page.getByText('The workbook changed. Open the command again.')).toHaveCount(0);
  await expect(cell(page, 'A1', 'Hello')).toBeAttached();
  await go(page, 'A1');
  await grid.press('F2');
  const rich = page.locator('[data-cell-editor="inline"][data-rich-editor="true"]');
  await expect(rich.locator('span').first()).toHaveCSS('text-decoration-line', /line-through/);
  await expect(rich).toHaveCSS('text-align', 'center');
});
