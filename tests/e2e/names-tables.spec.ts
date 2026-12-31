import { expect, test, type Page } from '@playwright/test';

const path = '/ExcelLightWeb/';
test.describe.configure({ timeout: 60_000 });

async function go(page: Page, address: string, value?: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
  if (value !== undefined) {
    const formula = page.getByRole('textbox', { name: 'Formula bar' });
    await formula.fill(value);
    await formula.press('Enter');
  }
}

test('uses the desktop table dialog, ribbon and contextual tab memory', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  const tableButton = page.getByRole('button', { name: 'Table', exact: true });
  await expect(tableButton).toHaveClass(/ribbon-large/);
  await tableButton.click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await expect(create.getByRole('heading', { name: 'Create Table' })).toBeVisible();
  await expect(create.getByRole('textbox', { name: 'Name', exact: true })).toHaveValue('Table_1');
  await expect(create.getByText('Workbook', { exact: true })).toBeVisible();
  await expect(create.getByRole('textbox', { name: 'Comment' })).toBeVisible();
  await expect(create.getByRole('textbox', { name: 'Range', exact: true })).toHaveValue("='Sheet1'!$A$1");
  const headersCheckbox = create.getByRole('checkbox', { name: 'My table has headers' });
  await expect(headersCheckbox).not.toBeChecked();
  const checkboxBox = await headersCheckbox.boundingBox();
  const headersTextBox = await create.locator('.table-headers-check span').boundingBox();
  if (!checkboxBox || !headersTextBox) throw new Error('The table header checkbox layout is not visible.');
  expect(Math.abs((checkboxBox.y + checkboxBox.height / 2) - (headersTextBox.y + headersTextBox.height / 2)))
    .toBeLessThan(1);
  expect(headersTextBox.x).toBeGreaterThan(checkboxBox.x + checkboxBox.width);
  await expect(create.locator('.dialog-actions button')).toHaveText(['OK', 'Cancel']);
  const rangeButton = create.getByRole('button', { name: 'Select range from worksheet' });
  await expect(rangeButton).toHaveText('...');
  await rangeButton.click();
  const picker = page.locator('.range-picker-floating-panel');
  await expect(picker.getByText('Select a worksheet range')).toBeVisible();
  await expect(create).toBeHidden();
  await go(page, 'B2');
  await expect(picker.getByRole('textbox', { name: 'Selected worksheet range' })).toHaveValue("='Sheet1'!$B$2");
  await page.getByRole('grid').press('Escape');
  await expect(picker).toBeHidden();
  await expect(create.getByRole('textbox', { name: 'Range', exact: true })).toHaveValue("='Sheet1'!$A$1");
  await create.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'A1');

  const design = page.getByRole('tab', { name: 'Table Design', exact: true });
  await expect(design).toHaveAttribute('aria-selected', 'true');
  await expect(page.getByRole('textbox', { name: 'Table Name' })).toHaveValue('Table_1');
  await expect(page.getByRole('button', { name: 'Resize Table', exact: true })).toBeVisible();
  await expect(page.getByRole('checkbox', { name: 'Header Row' })).toBeChecked();
  await expect(page.getByRole('checkbox', { name: 'Filter Button' })).toBeEnabled();
  await expect(page.getByRole('checkbox', { name: 'Banded Rows' })).toBeChecked();
  await expect(page.getByRole('checkbox', { name: 'Banded Columns' })).not.toBeChecked();
  await expect(page.getByRole('button', { name: /TableStyleMedium2/i })).toHaveClass(/selected/);
  await expect(page.getByRole('button', { name: 'More Table Styles', exact: true })).toBeVisible();
  await page.getByRole('checkbox', { name: 'Header Row' }).click();
  await go(page, 'A2');
  await expect(page.getByRole('checkbox', { name: 'Header Row' })).not.toBeChecked();
  await expect(page.getByRole('checkbox', { name: 'Filter Button' })).toBeDisabled();
  await page.getByRole('checkbox', { name: 'Header Row' }).click();
  await go(page, 'A1');
  await expect(page.getByRole('checkbox', { name: 'Header Row' })).toBeChecked();

  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await go(page, 'C3');
  await expect(page.getByRole('tab', { name: 'Table Design' })).toHaveCount(0);
  await go(page, 'A1');
  await expect(page.getByRole('tab', { name: 'Home', exact: true })).toHaveAttribute('aria-selected', 'true');
  await design.click();
  await go(page, 'C3');
  await go(page, 'A1');
  await expect(design).toHaveAttribute('aria-selected', 'true');

  const handle = page.getByRole('button', { name: 'Resize table Table_1' });
  const handleBox = await handle.boundingBox();
  if (!handleBox) throw new Error('The table resize handle is not visible.');
  await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(handleBox.x + 100, handleBox.y + handleBox.height / 2);
  await expect(page.getByRole('gridcell', { name: 'B1, blank' })).toBeAttached();
  const dashed = await page.locator('.worksheet-canvas').evaluate((element: HTMLCanvasElement) => {
    const ratio = window.devicePixelRatio || 1;
    const data = element.getContext('2d')!.getImageData(0, Math.round(76 * ratio), element.width, 4).data;
    let accent = 0;
    for (let index = 0; index < data.length; index += 4) {
      const red = data[index] ?? 0;
      const green = data[index + 1] ?? 0;
      const blue = data[index + 2] ?? 0;
      const alpha = data[index + 3] ?? 0;
      if (alpha > 200 && red > 70 && red < 130 && green > 180 && blue > 230) accent++;
    }
    return accent;
  });
  expect(dashed).toBeGreaterThan(8);
  await page.mouse.up();
  await expect(page.getByRole('gridcell', { name: 'B1, Column2' })).toBeAttached();
  await page.getByRole('checkbox', { name: 'Total Row' }).check();
  await go(page, 'A3');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('Total');
  await go(page, 'B3');
  await expect(page.getByRole('button', { name: 'Table total function options' })).toBeVisible();
  await page.getByRole('button', { name: 'Table total function options' }).click();
  await expect(page.getByRole('menuitemcheckbox', { name: 'Sum' })).toHaveAttribute('aria-checked', 'true');
  await page.getByRole('menuitemcheckbox', { name: 'Average' }).click();
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=SUBTOTAL(101,B2:B2)');
});

test('uses the desktop New Name and Name Manager dialogs', async ({ page }) => {
  await page.goto(path);
  await go(page, 'A1', '5');
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  const define = page.getByRole('button', { name: 'Define Name', exact: true });
  await expect(define).not.toHaveClass(/ribbon-large/);
  await expect(page.getByRole('button', { name: 'Name Manager', exact: true })).toHaveClass(/ribbon-large/);
  await define.click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  const named = page.getByRole('dialog', { name: 'New Name' });
  await expect(named.getByRole('combobox', { name: 'Scope' })).toHaveValue('');
  await expect(named.getByRole('combobox', { name: 'Scope' }).locator('option')).toHaveText(['Workbook', 'Sheet1']);
  await expect(named.locator('.dialog-actions button')).toHaveText(['OK', 'Cancel']);
  await named.getByRole('textbox', { name: 'Name', exact: true }).fill('A1');
  await named.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(named.getByRole('alert')).toContainText('Invalid workbook name');
  await named.getByRole('textbox', { name: 'Name', exact: true }).fill('TaxRate');
  await named.getByRole('textbox', { name: 'Comment' }).fill('Local rate');
  await named.getByRole('textbox', { name: 'Refers to' }).fill("='Sheet1'!$A$1");
  await named.getByRole('button', { name: 'OK', exact: true }).click();

  await go(page, 'C3');
  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  const manager = page.getByRole('dialog', { name: 'Name Manager' });
  const filterBtn = manager.getByRole('button', { name: /^Filter/ });
  await expect(filterBtn).toBeVisible();
  await filterBtn.click();
  const filterMenu = manager.getByRole('menu', { name: 'Filter names' });
  await expect(filterMenu.locator('[role="menuitem"], [role="menuitemcheckbox"]')).toHaveText([
    'Clear Filter',
    'Names Scoped to Worksheet',
    'Names Scoped to Workbook',
    'Names with Errors',
    'Names without Errors',
    'Defined Names',
    'Table Names',
  ]);
  await expect(filterMenu.getByRole('menuitem', { name: 'Clear Filter' })).toBeDisabled();
  await filterMenu.getByRole('menuitemcheckbox', { name: 'Table Names' }).click();
  await expect(manager.getByRole('row', { name: /TaxRate/ })).toHaveCount(0);
  await filterBtn.click();
  await filterMenu.getByRole('menuitem', { name: 'Clear Filter' }).click();
  await expect(manager.getByRole('row', { name: /TaxRate/ })).toHaveCount(1);
  await expect(manager.locator('.dialog-actions button')).toHaveText(['Close']);
  await expect(manager.getByRole('button', { name: 'Select range from worksheet' })).toHaveText('...');
  await manager.getByRole('button', { name: 'Select range from worksheet' }).click();
  await expect(manager).toBeHidden();
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('TaxRate');
  await expect(page.getByRole('gridcell', { name: 'A1, 5' })).toHaveAttribute('aria-selected', 'true');
  await page.getByRole('grid').press('Escape');
  await expect(manager).toBeVisible();
  const row = manager.getByRole('row', { name: /TaxRate, named range/ });
  await expect(row).toContainText('Workbook');
  await expect(row).toContainText('Local rate');
  await manager.getByRole('button', { name: 'New...' }).click();
  const another = page.getByRole('dialog', { name: 'New Name' });
  await expect(manager).toBeHidden();
  await another.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(manager).toBeVisible();
  await row.click();
  await manager.getByRole('button', { name: 'Edit...' }).click();
  const edit = page.getByRole('dialog', { name: 'Edit Name' });
  await expect(edit.getByRole('textbox', { name: 'Name', exact: true })).toHaveValue('TaxRate');
  await expect(edit.getByRole('textbox', { name: 'Refers to' })).toBeEnabled();
  await expect(edit.getByRole('textbox', { name: 'Comment' })).toBeEnabled();
  await edit.getByRole('button', { name: 'Cancel', exact: true }).click();
  await manager.getByRole('button', { name: 'Delete', exact: true }).click();
  await expect(manager.getByRole('row', { name: /TaxRate/ })).toHaveCount(0);
  await manager.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.getByRole('grid')).toBeFocused();
});

test('edits a table name and comment without changing its size, and still edits a named range', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  await page.getByRole('dialog', { name: 'Create Table' }).getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'E1', '5');
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  const named = page.getByRole('dialog', { name: 'New Name' });
  await named.getByRole('textbox', { name: 'Name', exact: true }).fill('TaxRate');
  await named.getByRole('textbox', { name: 'Refers to' }).fill("='Sheet1'!$E$1");
  await named.getByRole('button', { name: 'OK', exact: true }).click();

  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  const manager = page.getByRole('dialog', { name: 'Name Manager' });
  const tableRow = manager.getByRole('row', { name: /Table_1, table/ });
  await tableRow.click();
  const refers = manager.getByRole('textbox', { name: 'Refers to' });
  await expect(refers).toBeDisabled();
  await expect(refers).toHaveValue("='Sheet1'!$A$1:$A$2");
  await expect(manager.getByRole('button', { name: 'Apply refers to' })).toBeDisabled();
  await expect(manager.getByRole('button', { name: 'Cancel refers to edit' })).toBeDisabled();
  await expect(manager.getByRole('button', { name: 'Select range from worksheet' })).toBeDisabled();

  await manager.getByRole('button', { name: 'Edit...' }).click();
  const editTable = page.getByRole('dialog', { name: 'Edit Table' });
  await expect(editTable.getByRole('textbox', { name: 'Name', exact: true })).toBeEnabled();
  await expect(editTable.getByRole('textbox', { name: 'Comment' })).toBeEnabled();
  await expect(editTable.getByRole('textbox', { name: 'Range', exact: true })).toBeDisabled();
  await expect(editTable.getByRole('button', { name: 'Select range from worksheet' })).toBeDisabled();
  await editTable.getByRole('textbox', { name: 'Name', exact: true }).fill('Orders');
  await editTable.getByRole('textbox', { name: 'Comment' }).fill('Kept');
  await editTable.getByRole('button', { name: 'OK', exact: true }).click();

  const orders = manager.getByRole('row', { name: /Orders, table/ });
  await expect(orders).toContainText('Kept');
  await expect(orders).toContainText("='Sheet1'!$A$1:$A$2");
  await expect(manager.getByRole('textbox', { name: 'Refers to' })).toBeDisabled();
  await expect(manager.getByRole('textbox', { name: 'Refers to' })).toHaveValue("='Sheet1'!$A$1:$A$2");

  await manager.getByRole('row', { name: /TaxRate, named range/ }).click();
  await expect(manager.getByRole('textbox', { name: 'Refers to' })).toBeEnabled();
  await manager.getByRole('textbox', { name: 'Refers to' }).fill("='Sheet1'!$F$1");
  await manager.getByRole('button', { name: 'Apply refers to' }).click();
  const rate = manager.getByRole('row', { name: /TaxRate, named range/ });
  await expect(rate).toContainText("='Sheet1'!$F$1");

  await manager.getByRole('button', { name: 'Edit...' }).click();
  const editName = page.getByRole('dialog', { name: 'Edit Name' });
  await expect(editName.getByRole('textbox', { name: 'Refers to' })).toBeEnabled();
  await editName.getByRole('textbox', { name: 'Name', exact: true }).fill('Rate');
  await editName.getByRole('textbox', { name: 'Comment' }).fill('Updated');
  await editName.getByRole('textbox', { name: 'Refers to' }).fill("='Sheet1'!$E$1");
  await editName.getByRole('button', { name: 'OK', exact: true }).click();
  const renamed = manager.getByRole('row', { name: /Rate, named range/ });
  await expect(renamed).toContainText('Updated');
  await expect(renamed).toContainText("='Sheet1'!$E$1");
  await expect(manager.getByRole('textbox', { name: 'Refers to' })).toBeEnabled();
  await expect(manager.getByRole('textbox', { name: 'Refers to' })).toHaveValue("='Sheet1'!$E$1");
});

test('keeps the grid still when Table Design closes and shrinks a table that has a total row', async ({ page }) => {
  await page.goto(path);
  await go(page, 'A1', 'Kind');
  await go(page, 'B1', 'Amount');
  await go(page, 'A2', 'a');
  await go(page, 'B2', '10');
  await go(page, 'A3', 'b');
  await go(page, 'B3', '4');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await create.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$A$1:$B$3");
  await create.getByRole('checkbox', { name: 'My table has headers' }).check();
  await create.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'A1');
  await expect(page.getByRole('tab', { name: 'Table Design', exact: true })).toHaveAttribute('aria-selected', 'true');

  await page.evaluate(() => {
    const ribbon = document.querySelector('.ribbon');
    const scroller = document.querySelector('.worksheet-scroll');
    if (!(ribbon instanceof HTMLElement) || !(scroller instanceof HTMLElement)) throw new Error('Worksheet layout is missing.');
    const samples: { ribbon: number; top: number; scroll: number }[] = [];
    let frame = 0;
    const tick = () => {
      samples.push({
        ribbon: ribbon.getBoundingClientRect().height,
        top: scroller.getBoundingClientRect().top,
        scroll: scroller.scrollTop,
      });
      frame = requestAnimationFrame(tick);
    };
    frame = requestAnimationFrame(tick);
    Object.assign(window, {
      __stopLayoutWatch: () => {
        cancelAnimationFrame(frame);
        return samples;
      },
    });
  });
  await go(page, 'D5');
  await expect(page.getByRole('tab', { name: 'Table Design' })).toHaveCount(0);
  await page.evaluate(() => new Promise<void>(resolve => {
    requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
  }));
  const samples = await page.evaluate(() =>
    (window as unknown as { __stopLayoutWatch: () => { ribbon: number; top: number; scroll: number }[] }).__stopLayoutWatch());
  expect(samples.length).toBeGreaterThan(2);
  const span = (values: number[]) => Math.max(...values) - Math.min(...values);
  expect(span(samples.map(sample => sample.ribbon))).toBeLessThan(2);
  expect(span(samples.map(sample => sample.top))).toBeLessThan(2);
  expect(span(samples.map(sample => sample.scroll))).toBe(0);

  await go(page, 'A1');
  await page.getByRole('checkbox', { name: 'Total Row' }).check();
  await expect(page.getByRole('gridcell', { name: 'A4, Total' })).toBeAttached();
  const handle = page.getByRole('button', { name: 'Resize table Table_1' });
  const handleBox = await handle.boundingBox();
  if (!handleBox) throw new Error('The table resize handle is not visible.');
  const originX = handleBox.x + handleBox.width / 2;
  const originY = handleBox.y + handleBox.height / 2;
  await page.mouse.move(originX, originY);
  await page.mouse.down();
  await page.mouse.move(originX, originY - 36);
  await page.mouse.up();
  await expect(page.getByRole('gridcell', { name: 'A2, a' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, Total' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, b' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B4, 4' })).toBeAttached();
  await go(page, 'B3');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=SUBTOTAL(109,B2:B2)');

  const grown = await page.getByRole('button', { name: 'Resize table Table_1' }).boundingBox();
  if (!grown) throw new Error('The table resize handle is not visible.');
  const growX = grown.x + grown.width / 2;
  const growY = grown.y + grown.height / 2;
  await page.mouse.move(growX, growY);
  await page.mouse.down();
  await page.mouse.move(growX, growY + 30);
  await page.mouse.up();
  await expect(page.getByRole('gridcell', { name: 'A3, b' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B3, 4' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, Total' })).toBeAttached();
  await go(page, 'B4');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=SUBTOTAL(109,B2:B3)');
});

test('keeps table filter buttons clear of both frozen dividers', async ({ page }) => {
  await page.goto(path);
  await go(page, 'A1', 'Team');
  await go(page, 'B1', 'Priority');
  await go(page, 'A2', 'Platform');
  await go(page, 'B2', 'P1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await create.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$A$1:$B$2");
  await create.getByRole('checkbox', { name: 'My table has headers' }).check();
  await create.getByRole('button', { name: 'OK', exact: true }).click();

  await go(page, 'B2');
  await page.getByRole('tab', { name: 'View', exact: true }).click();
  await page.getByRole('button', { name: 'Freeze Panes', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Freeze Panes', exact: true }).click();
  await expect(page.locator('.edit-status')).toContainText('Froze panes.');

  const grid = page.getByRole('grid');
  const header = Number(await grid.getAttribute('data-row-header'));
  const gridBox = await grid.boundingBox();
  const teamBox = await page.getByRole('button', { name: 'Filter Team', exact: true }).boundingBox();
  const priorityBox = await page.getByRole('button', { name: 'Filter Priority', exact: true }).boundingBox();
  if (!gridBox || !teamBox || !priorityBox) throw new Error('The table filter buttons or grid are not visible.');
  // The first column and top row are frozen. Their buttons must leave room for the 2px split lines.
  expect(teamBox.x + teamBox.width).toBeLessThanOrEqual(gridBox.x + header + 96 - 1.5);
  expect(teamBox.y + teamBox.height).toBeLessThanOrEqual(gridBox.y + 50.5);
  expect(priorityBox.y + priorityBox.height).toBeLessThanOrEqual(gridBox.y + 50.5);
});

test('supports Create from Selection, Apply Names, Use in Formula, and Paste Name/List', async ({ page }) => {
  await page.goto(path);
  await go(page, 'A1', 'Region');
  await go(page, 'B1', 'I');
  await go(page, 'C1', 'II');
  await go(page, 'A2', 'North');
  await go(page, 'B2', '10');
  await go(page, 'C2', '20');
  await go(page, 'A3', 'South');
  await go(page, 'B3', '30');
  await go(page, 'C3', '40');

  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Use in Formula', exact: true })).toBeDisabled();

  // Select A1:C3 and run Create from Selection
  await go(page, 'A1');
  const grid = page.getByRole('grid');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');
  await page.getByRole('button', { name: 'Create from Selection', exact: true }).click();

  const createDlg = page.getByRole('dialog', { name: 'Create Names from Selection' });
  await expect(createDlg.getByRole('checkbox', { name: 'Top row' })).toBeChecked();
  await expect(createDlg.getByRole('checkbox', { name: 'Left column' })).toBeChecked();
  await expect(createDlg.getByRole('checkbox', { name: 'Bottom row' })).not.toBeChecked();
  await expect(createDlg.getByRole('checkbox', { name: 'Right column' })).not.toBeChecked();
  const topBox = await createDlg.getByRole('checkbox', { name: 'Top row' }).boundingBox();
  const topLabelBox = await createDlg.locator('label.defined-name-check', { hasText: 'Top row' }).locator('span').boundingBox();
  if (!topBox || !topLabelBox) throw new Error('Create from Selection checkbox layout is not visible.');
  expect(Math.abs((topBox.y + topBox.height / 2) - (topLabelBox.y + topLabelBox.height / 2))).toBeLessThan(4);
  expect(topLabelBox.x).toBeGreaterThan(topBox.x + topBox.width);
  await createDlg.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(page.getByRole('button', { name: 'Use in Formula', exact: true })).toBeEnabled();

  // Write formulas and apply names
  await go(page, 'D2', '=SUM(B2:C2)');
  await go(page, 'E4', '=B2+C3');
  await expect(page.getByRole('gridcell', { name: 'D2, 30' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'E4, 50' })).toBeAttached();

  await go(page, 'D2');
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Apply Names...' }).click();
  const applyDlg = page.getByRole('dialog', { name: 'Apply Names' });
  const ignoreBox = await applyDlg.getByRole('checkbox', { name: 'Ignore Relative/Absolute' }).boundingBox();
  const ignoreLabelBox = await applyDlg.locator('label.defined-name-check', { hasText: 'Ignore Relative/Absolute' }).locator('span').boundingBox();
  if (!ignoreBox || !ignoreLabelBox) throw new Error('Apply Names checkbox layout is not visible.');
  expect(Math.abs((ignoreBox.y + ignoreBox.height / 2) - (ignoreLabelBox.y + ignoreLabelBox.height / 2))).toBeLessThan(4);
  expect(ignoreLabelBox.x).toBeGreaterThan(ignoreBox.x + ignoreBox.width);
  await applyDlg.getByRole('button', { name: 'Options >>' }).click();
  await expect(applyDlg.getByRole('radio', { name: 'Row column' })).toBeChecked();
  await applyDlg.getByRole('button', { name: 'OK', exact: true }).click();

  await go(page, 'D2');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=SUM(North)');
  await expect(page.getByRole('gridcell', { name: 'D2, 30' })).toBeAttached();
  await go(page, 'E4');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=North I+South II');
  await expect(page.getByRole('gridcell', { name: 'E4, 50' })).toBeAttached();

  // Use in Formula from idle cell edits inside the cell (inline editor)
  await go(page, 'F2');
  await page.getByRole('button', { name: 'Use in Formula', exact: true }).click();
  await page.getByRole('menuitem', { name: 'I', exact: true }).click();
  const inlineEditor = page.locator('.inline-cell-input');
  await expect(inlineEditor).toBeVisible();
  await expect(inlineEditor).toBeFocused();
  await expect(inlineEditor).toHaveValue('=I');
  await inlineEditor.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'F2, 10' })).toBeAttached();

  // Typing =SUM( in cell, clicking B2, Shift+Click C2 -> North, Ctrl+Click B3 + Shift+Click C3 -> ,South
  await go(page, 'E5');
  await grid.press('F2');
  await page.locator('.inline-cell-input').fill('=SUM(');
  const gridBox = (await grid.boundingBox())!;
  const rowHeader = Number(await grid.getAttribute('data-row-header'));
  const cellCenter = (row: number, col: number) => ({
    x: gridBox.x + rowHeader + (col - 0.5) * 96,
    y: gridBox.y + 24 + (row - 0.5) * 26,
  });
  const b2 = cellCenter(2, 2);
  const c2 = cellCenter(2, 3);
  const b3 = cellCenter(3, 2);
  const c3 = cellCenter(3, 3);
  await page.mouse.click(b2.x, b2.y);
  await expect(page.locator('.inline-cell-input')).toHaveValue('=SUM(B2');
  await page.keyboard.down('Shift');
  await page.mouse.click(c2.x, c2.y);
  await page.keyboard.up('Shift');
  await expect(page.locator('.inline-cell-input')).toHaveValue('=SUM(North');
  await page.keyboard.down('Control');
  await page.mouse.click(b3.x, b3.y);
  await page.keyboard.up('Control');
  await expect(page.locator('.inline-cell-input')).toHaveValue('=SUM(North,B3');
  await page.keyboard.down('Shift');
  await page.mouse.click(c3.x, c3.y);
  await page.keyboard.up('Shift');
  await expect(page.locator('.inline-cell-input')).toHaveValue('=SUM(North,South');
  await page.locator('.inline-cell-input').press(')');
  await page.locator('.inline-cell-input').press('Enter');
  await expect(page.getByRole('gridcell', { name: 'E5, 100' })).toBeAttached();

  // Use in Formula mid-formula without prematurely committing
  await go(page, 'D3');
  const formulaBar = page.getByRole('textbox', { name: 'Formula bar' });
  await formulaBar.click();
  await formulaBar.fill('=SUM(');
  await page.getByRole('button', { name: 'Use in Formula', exact: true }).click();
  await page.getByRole('menuitem', { name: 'South', exact: true }).click();
  await expect(formulaBar).toHaveValue('=SUM(South');
  await formulaBar.press(')');
  await formulaBar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'D3, 70' })).toBeAttached();

  // Paste Name -> Paste List and Undo atomically
  await go(page, 'A6');
  await page.getByRole('button', { name: 'Use in Formula', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Paste Names...' }).click();
  const pasteDlg = page.getByRole('dialog', { name: 'Paste Name' });
  await pasteDlg.getByRole('button', { name: 'Paste List', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A6, I' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: "B6, ='Sheet1'!$B$2:$B$3" })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A10, South' })).toBeAttached();

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A6, blank' })).toBeAttached();

  // Name Manager multi-select with Shift and Ctrl + bulk delete + Undo
  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  const manager = page.getByRole('dialog', { name: 'Name Manager' });
  await manager.getByRole('row', { name: /^I, named range/ }).click();
  await manager.getByRole('row', { name: /^North, named range/ }).click({ modifiers: ['Shift'] });
  await expect(manager.getByRole('button', { name: 'Edit...' })).toBeDisabled();
  await expect(manager.getByRole('button', { name: 'Delete', exact: true })).toBeEnabled();
  await manager.getByRole('button', { name: 'Delete', exact: true }).click();
  await expect(manager.getByRole('row', { name: /^I, named range/ })).toHaveCount(0);
  await expect(manager.getByRole('row', { name: /^II, named range/ })).toHaveCount(0);
  await expect(manager.getByRole('row', { name: /^North, named range/ })).toHaveCount(0);
  await expect(manager.getByRole('row', { name: /^South, named range/ })).toHaveCount(1);
  await manager.getByRole('button', { name: 'Close', exact: true }).click();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  await expect(manager.getByRole('row', { name: /^North, named range/ })).toHaveCount(1);
  await manager.getByRole('button', { name: 'Close', exact: true }).click();

  // Create a worksheet-scoped defined name and verify Name Manager Scope column and Filter
  await go(page, 'B2');
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  const newName = page.getByRole('dialog', { name: 'New Name' });
  await newName.getByRole('textbox', { name: 'Name', exact: true }).fill('LocalCell');
  await newName.getByRole('combobox', { name: 'Scope' }).selectOption({ label: 'Sheet1' });
  await newName.getByRole('button', { name: 'OK', exact: true }).click();

  await page.getByRole('button', { name: 'Name Manager', exact: true }).click();
  const localRow = manager.getByRole('row', { name: /LocalCell, named range/ });
  await expect(localRow).toContainText('Sheet1');
  await manager.getByRole('button', { name: /^Filter/ }).click();
  await manager.getByRole('menuitemcheckbox', { name: 'Names Scoped to Worksheet' }).click();
  await expect(localRow).toHaveCount(1);
  await expect(manager.getByRole('row', { name: /^North, named range/ })).toHaveCount(0);
  await manager.getByRole('button', { name: /^Filter/ }).click();
  await manager.getByRole('menuitem', { name: 'Clear Filter' }).click();
  await manager.getByRole('button', { name: 'Close', exact: true }).click();

  // Conflict dialog buttons in Create Names from Selection fit without clipping
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowDown');
  await grid.press('Shift+ArrowDown');
  await page.getByRole('button', { name: 'Create from Selection', exact: true }).click();
  await createDlg.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(createDlg.getByText(/Replace existing definition/)).toBeVisible();
  const dlgBox = await createDlg.boundingBox();
  const cancelBtnBox = await createDlg.getByRole('button', { name: 'Cancel', exact: true }).boundingBox();
  if (!dlgBox || !cancelBtnBox) throw new Error('Conflict dialog bounding box missing.');
  expect(cancelBtnBox.x + cancelBtnBox.width).toBeLessThanOrEqual(dlgBox.x + dlgBox.width);
  await createDlg.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Selecting a complete table column in =SUM( auto-uses Table[Column]
  await go(page, 'H1', 'Item');
  await go(page, 'I1', 'Qty');
  await go(page, 'H2', 'Pen');
  await go(page, 'I2', '4');
  await go(page, 'H3', 'Book');
  await go(page, 'I3', '6');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const tblDlg = page.getByRole('dialog', { name: 'Create Table' });
  await tblDlg.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$H$1:$I$3");
  await tblDlg.getByRole('checkbox', { name: 'My table has headers' }).check();
  await tblDlg.getByRole('button', { name: 'OK', exact: true }).click();

  await go(page, 'I5');
  await grid.press('F2');
  await page.locator('.inline-cell-input').fill('=SUM(');
  const i2 = cellCenter(2, 9);
  const i3 = cellCenter(3, 9);
  await page.mouse.click(i2.x, i2.y);
  await page.keyboard.down('Shift');
  await page.mouse.click(i3.x, i3.y);
  await page.keyboard.up('Shift');
  await expect(page.locator('.inline-cell-input')).toHaveValue('=SUM(Table_1[Qty]');
  await page.locator('.inline-cell-input').press(')');
  await page.locator('.inline-cell-input').press('Enter');
  await expect(page.getByRole('gridcell', { name: 'I5, 10' })).toBeAttached();
});

test('Name Box creates defined names, lists them in dropdown, and restores address on invalid entry', async ({ page }) => {
  await page.goto(path);
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await go(page, 'B2', '42');
  await go(page, 'B2');
  await nameBox.fill('Test');
  await nameBox.press('Enter');
  await expect(nameBox).toHaveValue('Test');
  await expect(page.getByRole('grid')).toBeFocused();

  await go(page, 'A1');
  await expect(nameBox).toHaveValue('A1');

  await page.getByRole('button', { name: 'Show defined names' }).click();
  const listbox = page.getByRole('listbox', { name: 'Defined names' });
  await expect(listbox).toBeVisible();
  await listbox.getByRole('option', { name: 'Test', exact: true }).click();
  await expect(listbox).toBeHidden();
  await expect(nameBox).toHaveValue('Test');
  await expect(page.getByRole('gridcell', { name: 'B2, 42' })).toHaveAttribute('aria-selected', 'true');

  // Invalid Name Box entries restore the current selection and report in the status bar
  await go(page, 'C3');
  await nameBox.fill('Sheet9!A1');
  await nameBox.press('Enter');
  await expect(nameBox).toHaveValue('C3');
  await expect(page.getByRole('grid')).toBeFocused();
  await expect(page.locator('.status-bar')).toContainText('valid reference');

  await nameBox.fill('invalid name');
  await nameBox.press('Enter');
  await expect(nameBox).toHaveValue('C3');
});
