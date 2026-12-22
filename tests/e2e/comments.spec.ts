import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';
test.describe.configure({ timeout: 60_000 });

async function go(page: Page, address: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
}

async function cellCenter(page: Page, row: number, col: number) {
  const grid = page.getByRole('grid');
  const header = Number(await grid.getAttribute('data-row-header'));
  const box = (await grid.boundingBox())!;
  return {
    x: box.x + header + (col - 0.5) * 96,
    y: box.y + 24 + (row - 0.5) * 26,
  };
}

test('sets User name in File → Account, persists across reload, and uses it as comment author', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  await expect(backstage).toBeVisible();

  await backstage.getByRole('button', { name: 'Account', exact: true }).click();
  await expect(backstage.getByRole('heading', { name: 'Account' })).toBeVisible();
  await expect(backstage.getByRole('heading', { name: 'User Information' })).toBeVisible();
  const userNameInput = backstage.getByLabel('User name');
  await expect(userNameInput).toHaveAttribute('placeholder', 'Your name');
  await userNameInput.fill('Vítězslav Vacek');

  await backstage.getByRole('button', { name: /Back/ }).click();
  await expect(backstage).toHaveCount(0);

  await page.reload();
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Account', exact: true }).click();
  await expect(page.getByLabel('User name')).toHaveValue('Vítězslav Vacek');
  await page.getByRole('button', { name: /Back/ }).click();

  // Insert comment via Review → Comments → New Comment
  await go(page, 'B2');
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'New Comment', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Comment at row 2, column 2' });
  await expect(dialog).toBeVisible();
  await expect(dialog).toHaveCSS('background-color', 'rgb(255, 255, 225)');
  await expect(dialog.locator('.comment-author')).toHaveText('Vítězslav Vacek:');
  await expect(page.locator('.comment-connector-svg line')).toHaveCount(1);
  await expect(page.locator('.comment-connector-svg polygon')).toHaveCount(1);

  const textarea = dialog.getByLabel('Comment text');
  await expect(textarea).toBeFocused();
  await textarea.fill('My comment');

  // Click away to commit the comment; hidden comment disappears until hovered or shown.
  const e6 = await cellCenter(page, 6, 5);
  await page.mouse.click(e6.x, e6.y);
  await expect(dialog).toHaveCount(0);

  // Hovering B2 displays the classic yellow hover preview.
  const b2 = await cellCenter(page, 2, 2);
  await page.mouse.move(b2.x, b2.y);
  const preview = page.getByRole('note', { name: 'Comment at row 2, column 2' });
  await expect(preview).toBeVisible();
  await expect(preview).toContainText('Vítězslav Vacek:');
  await expect(preview).toContainText('My comment');

  // Move away hides preview.
  await page.mouse.move(e6.x, e6.y);
  await expect(preview).toHaveCount(0);
});

test('supports context menu, Review ribbon actions, Shift+F2, drag/resize, Undo/Redo, and Clear Comments', async ({ page }) => {
  await page.goto(path);

  // Right-click A1 shows Insert Comment
  const a1 = await cellCenter(page, 1, 1);
  await page.mouse.click(a1.x, a1.y, { button: 'right' });
  const menu = page.getByRole('group', { name: 'Structure commands' });
  await expect(menu.getByRole('button', { name: 'Insert Comment', exact: true })).toBeVisible();
  await menu.getByRole('button', { name: 'Insert Comment', exact: true }).click();

  const a1Edit = page.getByRole('dialog', { name: 'Comment at row 1, column 1' });
  await a1Edit.getByLabel('Comment text').fill('First comment');
  const e6 = await cellCenter(page, 6, 5);
  await page.mouse.click(e6.x, e6.y);
  await expect(a1Edit).toHaveCount(0);

  // Right-click A1 now shows Edit Comment, Delete Comment, Show/Hide Comment
  await page.mouse.click(a1.x, a1.y, { button: 'right' });
  await expect(menu.getByRole('button', { name: 'Edit Comment', exact: true })).toBeVisible();
  await expect(menu.getByRole('button', { name: 'Delete Comment', exact: true })).toBeVisible();
  await expect(menu.getByRole('button', { name: 'Show/Hide Comment', exact: true })).toBeVisible();

  // Pin A1 comment visible via context menu Show/Hide Comment
  await menu.getByRole('button', { name: 'Show/Hide Comment', exact: true }).click();
  const a1Note = page.getByRole('note', { name: 'Comment at row 1, column 1' });
  await expect(a1Note).toBeVisible();

  // Resize pinned comment via SE handle
  const seHandle = a1Note.locator('.comment-handle-se');
  const handleBox = (await seHandle.boundingBox())!;
  const beforeBox = (await a1Note.boundingBox())!;
  await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(handleBox.x + handleBox.width / 2 + 40, handleBox.y + handleBox.height / 2 + 25);
  await page.mouse.up();
  const afterBox = (await a1Note.boundingBox())!;
  expect(afterBox.width).toBeGreaterThan(beforeBox.width + 20);
  expect(afterBox.height).toBeGreaterThan(beforeBox.height + 10);

  // Insert second comment on C5 via Shift+F2 (away from A1's pinned comment box)
  await go(page, 'C5');
  await page.getByRole('grid').press('Shift+F2');
  const c5Edit = page.getByRole('dialog', { name: 'Comment at row 5, column 3' });
  await c5Edit.getByLabel('Comment text').fill('Second comment');
  const f1 = await cellCenter(page, 1, 6);
  await page.mouse.click(f1.x, f1.y);
  await expect(c5Edit).toHaveCount(0);

  // Review → Show/Hide Comment is disabled on empty cell, enabled on commented cell, and selectively toggles
  await go(page, 'D5');
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  const showHideBtn = page.getByRole('button', { name: 'Show/Hide Comment', exact: true });
  await expect(showHideBtn).toBeDisabled();
  await go(page, 'A1');
  await expect(showHideBtn).toBeEnabled();

  // Review → Show All Comments shows both A1 and C5; deactivating hides ALL comments (including pinned A1)
  const showAllBtn = page.getByRole('button', { name: 'Show All Comments', exact: true });
  const c5Note = page.getByRole('note', { name: 'Comment at row 5, column 3' });
  await showAllBtn.click();
  await expect(showAllBtn).toHaveAttribute('aria-pressed', 'true');
  await expect(a1Note).toBeVisible();
  await expect(c5Note).toBeVisible();

  // Clicking ribbon button keeps grid focused so arrow keys immediately move the caret
  const grid = page.getByRole('grid');
  await expect(grid).toBeFocused();
  await grid.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');

  await showAllBtn.click();
  await expect(showAllBtn).toHaveAttribute('aria-pressed', 'false');
  await expect(a1Note).toHaveCount(0);
  await expect(c5Note).toHaveCount(0);
  await expect(grid).toBeFocused();

  // Show/Hide Comment selectively pins A1 without showing C5
  await go(page, 'A1');
  await showHideBtn.click();
  await expect(a1Note).toBeVisible();
  await expect(c5Note).toHaveCount(0);
  await expect(grid).toBeFocused();

  // From Show All ON, Show/Hide Comment on A1 turns Show All OFF and hides A1 while keeping C5 visible
  await showAllBtn.click();
  await expect(showAllBtn).toHaveAttribute('aria-pressed', 'true');
  await showHideBtn.click();
  await expect(showAllBtn).toHaveAttribute('aria-pressed', 'false');
  await expect(a1Note).toHaveCount(0);
  await expect(c5Note).toBeVisible();

  // Re-pin A1 and hide C5 for remaining checks
  await showHideBtn.click();
  await go(page, 'C5');
  await showHideBtn.click();
  await expect(a1Note).toBeVisible();
  await expect(c5Note).toHaveCount(0);

  // Previous / Next navigation reveals target comment while keeping grid focus for arrow keys
  await go(page, 'A1');
  await page.getByRole('button', { name: 'Next', exact: true }).click();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C5');
  await expect(c5Note).toBeVisible();
  await expect(grid).toBeFocused();
  await grid.press('ArrowDown');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C6');

  await page.getByRole('button', { name: 'Previous', exact: true }).click();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('C5');
  await expect(grid).toBeFocused();

  // Clear Comments via Home → Clear → Clear Comments (with grid focus kept across Home → Bold too)
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Bold', exact: true }).click();
  await expect(grid).toBeFocused();
  await grid.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');

  await go(page, 'A1');
  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear Comments', exact: true }).click();
  await expect(a1Note).toHaveCount(0);

  // Undo restores A1 comment
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(a1Note).toBeVisible();

  // Delete via Review → Comments → Delete keeps grid focus
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Delete', exact: true }).click();
  await expect(a1Note).toHaveCount(0);
  await expect(grid).toBeFocused();
});

test('draws the red comment indicator and connector arrow left of an AutoFilter dropdown button', async ({ page }) => {
  await page.goto(path);

  // Populate A1:A2 and enable AutoFilter on the block
  await go(page, 'A1');
  await page.keyboard.type('OrderID');
  await page.keyboard.press('Enter');
  await page.keyboard.type('ORD-1001');
  await page.keyboard.press('Enter');
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Filter', exact: true }).click();

  const filterBtn = page.getByRole('button', { name: 'Filter OrderID' });
  await expect(filterBtn).toBeVisible();

  // Add a comment on A1
  await go(page, 'A1');
  await page.getByRole('grid').press('Shift+F2');
  const edit = page.getByRole('dialog', { name: 'Comment at row 1, column 1' });
  await edit.getByLabel('Comment text').fill('Header note');
  const e6 = await cellCenter(page, 6, 5);
  await page.mouse.click(e6.x, e6.y);
  await expect(edit).toHaveCount(0);

  // Verify a red comment indicator pixel is visible just left of the filter button on the grid canvas
  const filterBox = (await filterBtn.boundingBox())!;
  const grid = page.getByRole('grid');
  const gridBox = (await grid.boundingBox())!;
  const hasRedLeftOfFilter = await page.evaluate(({ x, y, h }) => {
    const canvas = document.querySelector('.worksheet-canvas') as HTMLCanvasElement | null;
    if (!canvas) return false;
    const ctx = canvas.getContext('2d');
    if (!ctx) return false;
    const canvasRect = canvas.getBoundingClientRect();
    const ratio = canvas.width / canvasRect.width;
    const leftEdgeX = Math.round((x - canvasRect.left) * ratio);
    const topEdgeY = Math.round((y - canvasRect.top) * ratio);
    const scanLeft = Math.max(0, leftEdgeX - Math.round(10 * ratio));
    const scanHeight = Math.max(1, Math.min(Math.round(8 * ratio), Math.round(h * ratio)));
    const data = ctx.getImageData(scanLeft, topEdgeY, Math.max(1, leftEdgeX - scanLeft), scanHeight).data;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i]! > 220 && data[i + 1]! < 40 && data[i + 2]! < 40 && data[i + 3]! > 200) {
        return true;
      }
    }
    return false;
  }, { x: filterBox.x, y: filterBox.y, h: filterBox.height });
  expect(hasRedLeftOfFilter).toBe(true);

  // Hover A1 (left of the filter button) and verify connector arrow points left of the filter button
  await page.mouse.move(filterBox.x - 16, filterBox.y + filterBox.height / 2);
  const preview = page.getByRole('note', { name: 'Comment at row 1, column 1' });
  await expect(preview).toBeVisible();
  const arrowX = await page.locator('.comment-connector-svg line').evaluate(line => Number(line.getAttribute('x2')));
  expect(arrowX).toBeLessThan(filterBox.x - gridBox.x);
});
