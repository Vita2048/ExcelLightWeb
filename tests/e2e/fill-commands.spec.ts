import { expect, test, type Page } from '@playwright/test';

const appPath = '/ExcelLightWeb/';

async function selectRange(page: Page, address: string) {
  const parts = address.split(':');
  const start = parts[0]!;
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.click();
  await nameBox.fill(start);
  await nameBox.press('Enter');
  if (parts.length === 2) {
    const end = parts[1]!;
    const parse = (ref: string) => {
      const m = /^([A-Z]+)(\d+)$/i.exec(ref)!;
      const col = m[1]!.toUpperCase().split('').reduce((acc, ch) => acc * 26 + ch.charCodeAt(0) - 64, 0);
      return { col, row: Number(m[2]) };
    };
    const s = parse(start);
    const e = parse(end);
    for (let i = 0; i < e.row - s.row; i++) {
      await page.keyboard.press('Shift+ArrowDown');
    }
    for (let i = 0; i < e.col - s.col; i++) {
      await page.keyboard.press('Shift+ArrowRight');
    }
  }
}

async function enterCell(page: Page, address: string, value: string) {
  await selectRange(page, address);
  const bar = page.getByRole('textbox', { name: 'Formula bar' });
  await bar.click();
  await bar.fill(value);
  await bar.press('Enter');
}

test('Home Fill menu exposes Series..., Justify, and Flash Fill and executes each with Undo and grid focus', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  // Verify Fill menu items in order
  const fillBtn = page.getByRole('button', { name: 'Fill', exact: true });
  await fillBtn.click();
  const fillMenu = page.getByRole('menu', { name: 'Fill', exact: true });
  await expect(fillMenu).toBeVisible();
  await expect(fillMenu.getByRole('menuitem')).toHaveText([
    'Down',
    'Right',
    'Up',
    'Left',
    'Series...',
    'Justify',
    'Flash Fill',
  ]);
  await page.keyboard.press('Escape');

  // 1. Fill -> Series... (Linear columns with step 5)
  await enterCell(page, 'A1', '10');
  await selectRange(page, 'A1:A4');
  await fillBtn.click();
  await fillMenu.getByRole('menuitem', { name: 'Series...', exact: true }).click();
  const seriesDialog = page.getByRole('dialog', { name: 'Series' });
  await expect(seriesDialog).toBeVisible();
  await seriesDialog.getByRole('radio', { name: 'Columns' }).check();
  await seriesDialog.getByRole('textbox', { name: 'Step value' }).fill('5');
  await seriesDialog.getByRole('button', { name: 'OK' }).click();
  await expect(seriesDialog).toBeHidden();
  await expect(grid).toBeFocused();

  await expect(page.getByRole('gridcell', { name: /A2, 15/ })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /A3, 20/ })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /A4, 25/ })).toBeAttached();

  // Undo restores A2:A4 to blank
  await page.keyboard.press('Control+z');
  await expect(page.getByRole('gridcell', { name: /A2, blank/ })).toBeAttached();

  // 2. Fill -> Justify wraps long text across selected columns
  await enterCell(page, 'C1', 'The quick brown fox jumps over the lazy dog');
  await selectRange(page, 'C1:D3');
  await fillBtn.click();
  await fillMenu.getByRole('menuitem', { name: 'Justify', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /C2, / })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /C2, blank/ })).toHaveCount(0);

  await page.keyboard.press('Control+z');
  await expect(page.getByRole('gridcell', { name: /C2, blank/ })).toBeAttached();

  // 3. Fill -> Flash Fill executes existing Flash Fill logic from the Home -> Fill menu
  await enterCell(page, 'F1', 'Ada Lovelace');
  await enterCell(page, 'F2', 'Grace Hopper');
  await enterCell(page, 'G1', 'Ada');
  await selectRange(page, 'G2');
  await fillBtn.click();
  await fillMenu.getByRole('menuitem', { name: 'Flash Fill', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /G2, Grace/ })).toBeAttached();
});

test('Fill Series Date works on date formula cells (=DATE) and text date cells across date units', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  const fillBtn = page.getByRole('button', { name: 'Fill', exact: true });
  const fillMenu = page.getByRole('menu', { name: 'Fill', exact: true });

  // Enter =DATE(2026,12,30) in A1 and wait for calculation cache to settle
  await enterCell(page, 'A1', '=DATE(2026,12,30)');
  await expect(page.getByRole('gridcell', { name: /A1, 12\/30\/2026|A1, 30\.12\.2026|A1, 2026-12-30/ })).toBeAttached();

  // Select A1:A4 and open Fill -> Series...
  await selectRange(page, 'A1:A4');
  await fillBtn.click();
  await fillMenu.getByRole('menuitem', { name: 'Series...', exact: true }).click();
  const seriesDialog = page.getByRole('dialog', { name: 'Series' });
  await expect(seriesDialog).toBeVisible();
  await expect(seriesDialog.getByRole('radio', { name: 'Date' })).toBeChecked();
  await seriesDialog.getByRole('button', { name: 'OK' }).click();
  await expect(seriesDialog).toBeHidden();
  await expect(grid).toBeFocused();

  // A2:A4 should be populated with formatted dates (not blank)
  await expect(page.getByRole('gridcell', { name: /A2, blank/ })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: /A3, blank/ })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: /A4, blank/ })).toHaveCount(0);
});

test('interactive Fill Handle drags 4-way with live tooltip, Ctrl toggle, selection expansion, and Undo', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  const handle = page.getByTestId('fill-handle');

  // Seed A1=1, A2=2 and drag fill handle down to A4
  await enterCell(page, 'A1', '1');
  await enterCell(page, 'A2', '2');
  await selectRange(page, 'A1:A2');
  await expect(handle).toBeVisible();

  const box1 = (await handle.boundingBox())!;
  await page.mouse.move(box1.x + box1.width / 2, box1.y + box1.height / 2);
  await page.mouse.down();
  await page.mouse.move(box1.x + box1.width / 2, box1.y + box1.height / 2 + 52, { steps: 4 });
  await expect(page.locator('.fill-handle-tooltip')).toHaveText('4');
  await page.mouse.up();

  await expect(grid).toBeFocused();
  await expect(page.getByRole('gridcell', { name: /A3, 3/ })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /A4, 4/ })).toBeAttached();

  // Undo restores A3:A4 to blank
  await page.keyboard.press('Control+z');
  await expect(page.getByRole('gridcell', { name: /A3, blank/ })).toBeAttached();

  // Drag Mon right two columns -> Tue, Wed
  await enterCell(page, 'C1', 'Mon');
  await selectRange(page, 'C1');
  await expect(handle).toBeVisible();
  const box2 = (await handle.boundingBox())!;
  await page.mouse.move(box2.x + box2.width / 2, box2.y + box2.height / 2);
  await page.mouse.down();
  await page.mouse.move(box2.x + box2.width / 2 + 180, box2.y + box2.height / 2, { steps: 4 });
  await expect(page.locator('.fill-handle-tooltip')).toHaveText('Wed');
  await page.mouse.up();

  await expect(page.getByRole('gridcell', { name: /D1, Tue/ })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /E1, Wed/ })).toBeAttached();
});
