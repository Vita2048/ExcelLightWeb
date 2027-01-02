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

async function enter(page: Page, rows: readonly (readonly [string, string])[]) {
  for (const [address, value] of rows) await go(page, address, value);
}

async function extend(page: Page, address: string, down: number, right: number) {
  await go(page, address);
  for (let index = 0; index < right; index++) await page.getByRole('grid').press('Shift+ArrowRight');
  for (let index = 0; index < down; index++) await page.getByRole('grid').press('Shift+ArrowDown');
}

test('filters records from the Data tab funnels, updates statistics and SUBTOTAL, then clears and undoes', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Name'], ['B1', 'Amount'], ['C1', 'Dept'],
    ['A2', 'aaa'], ['B2', '10'], ['C2', 'Ops'],
    ['A3', 'bbb'], ['B3', '20'], ['C3', 'Sales'],
    ['A4', 'ccc'], ['B4', '30'], ['C4', 'Ops'],
    ['A6', 'Total'], ['B6', '=SUBTOTAL(109,B2:B4)'],
  ]);
  await expect(page.getByRole('gridcell', { name: 'B6, 60' })).toBeAttached();
  await go(page, 'A1');

  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await expect(page.locator('.ribbon-panel:not([hidden]) legend')).toHaveText(['Sort & Filter', 'Data Tools', 'Forecast', 'Outline']);
  await expect(page.getByRole('button', { name: 'A to Z', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Z to A', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Sort', exact: true })).toHaveClass(/ribbon-large/);
  const toggle = page.getByRole('button', { name: 'Filter', exact: true });
  await expect(toggle).toHaveClass(/ribbon-large/);
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');
  await expect(page.getByRole('button', { name: 'Clear filter' })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Reapply filter' })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Filter Name' })).toHaveCount(0);

  await toggle.click();
  await expect(toggle).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('.edit-status')).toContainText('Filter applied to A1:C4. Choose values from a header funnel.');
  for (const header of ['Name', 'Amount', 'Dept']) {
    await expect(page.getByRole('button', { name: 'Filter ' + header, exact: true })).toBeVisible();
  }

  await page.getByRole('button', { name: 'Filter Dept', exact: true }).click();
  const dropdown = page.getByRole('dialog', { name: 'Filter Dept', exact: true });
  await expect(dropdown.getByRole('button', { name: 'Sort A to Z' })).toBeVisible();
  await expect(dropdown.getByRole('button', { name: 'Sort Z to A' })).toBeVisible();
  await expect(dropdown.getByRole('button', { name: 'Clear Filter From "Dept"' })).toBeDisabled();
  await expect(dropdown.getByRole('searchbox', { name: 'Search filter values' })).toBeFocused();
  await expect(dropdown.getByRole('checkbox', { name: '(Select All)' })).toBeChecked();
  await expect(dropdown.getByRole('checkbox', { name: 'Ops' })).toBeChecked();
  await expect(dropdown.getByRole('checkbox', { name: 'Sales' })).toBeChecked();
  await dropdown.getByRole('checkbox', { name: 'Sales' }).click();
  await dropdown.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dropdown).toBeHidden();

  await expect(page.locator('.edit-status')).toContainText('Filtered Dept. 2 of 3 records');
  await expect(page.getByRole('gridcell', { name: 'A2, aaa' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, bbb' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A4, ccc' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B6, 40' })).toBeAttached();
  await expect(page.getByRole('button', { name: 'Clear filter' })).toBeEnabled();
  await expect(page.getByRole('button', { name: 'Reapply filter' })).toBeEnabled();
  await expect(page.getByRole('button', { name: 'Filter Dept', exact: true })).toHaveClass(/filter-active/);

  await extend(page, 'B2', 2, 0);
  const stats = page.getByLabel('Selection statistics');
  await expect(stats).toContainText('Sum: 40');
  await expect(stats).toContainText('Average: 20');
  await expect(stats).toContainText('Count: 2');

  await page.getByRole('button', { name: 'Reapply filter' }).click();
  await expect(page.locator('.edit-status')).toContainText('Filter reapplied. 2 of 3 records');

  await page.getByRole('button', { name: 'Clear filter' }).click();
  await expect(page.locator('.edit-status')).toContainText('Filter cleared. Manually hidden rows stay hidden.');
  await expect(page.getByRole('gridcell', { name: 'A3, bbb' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B6, 60' })).toBeAttached();

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A3, bbb' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'B6, 40' })).toBeAttached();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A3, bbb' })).toBeAttached();
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');
});

test('uses the desktop Sort dialog, its options, the sort warning and the Home Sort & Filter menu', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Name'], ['B1', 'Score'],
    ['A2', 'a'], ['B2', '1'],
    ['A3', 'b'], ['B3', '2'],
  ]);
  await extend(page, 'A1', 2, 1);
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  const menu = page.getByRole('button', { name: 'Sort & Filter', exact: true });
  await expect(menu).toHaveClass(/ribbon-large/);
  await menu.click();
  const flyout = page.getByRole('menu', { name: 'Sort & Filter', exact: true });
  await expect(flyout.getByRole('menuitem')).toHaveText(['Sort A to Z', 'Sort Z to A', 'Custom Sort...', 'Filter', 'Clear', 'Reapply']);
  await expect(flyout.getByRole('menuitem', { name: 'Clear', exact: true })).toBeDisabled();
  await expect(flyout.getByRole('menuitem', { name: 'Reapply', exact: true })).toBeDisabled();
  await flyout.getByRole('menuitem', { name: 'Custom Sort...' }).click();

  const sort = page.getByRole('dialog', { name: 'Sort', exact: true });
  await expect(sort.getByText('Column', { exact: true })).toBeVisible();
  await expect(sort.getByText('Sort On', { exact: true })).toBeVisible();
  await expect(sort.getByText('Order', { exact: true })).toBeVisible();
  await expect(sort.getByRole('button', { name: 'Options...' })).toBeVisible();
  await expect(sort.getByRole('checkbox', { name: 'My data has headers' })).toBeChecked();
  await expect(sort.getByRole('combobox', { name: 'Sort column' })).toHaveValue('1');
  await expect(sort.getByRole('combobox', { name: 'Sort column' }).locator('option')).toHaveText(['Name', 'Score']);
  await expect(sort.getByRole('combobox', { name: 'Sort on' })).toHaveValue('values');
  await expect(sort.getByRole('combobox', { name: 'Sort on' }).locator('option'))
    .toHaveText(['Cell Values', 'Cell Color', 'Font Color', 'Conditional Formatting Icon']);
  await expect(sort.getByRole('combobox', { name: 'Sort order' })).toHaveValue('asc');
  await expect(sort.getByRole('combobox', { name: 'Sort order' }).locator('option')).toHaveText(['A to Z', 'Z to A', 'Custom List...']);
  await expect(sort.getByRole('button', { name: /Custom list/i })).toHaveCount(0);

  await sort.getByRole('button', { name: 'Options...' }).click();
  await expect(sort).toBeHidden();
  const options = page.getByRole('dialog', { name: 'Sort Options', exact: true });
  await expect(options.getByText('Orientation', { exact: true })).toBeVisible();
  await expect(options.getByRole('radio', { name: 'Sort top to bottom' })).toBeChecked();
  await expect(options.getByRole('checkbox', { name: 'Case sensitive' })).not.toBeChecked();
  await options.getByRole('checkbox', { name: 'Case sensitive' }).check();
  await options.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(options).toBeHidden();
  await expect(sort).toBeVisible();
  await sort.getByRole('combobox', { name: 'Sort order' }).selectOption('desc');
  await sort.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(sort).toBeHidden();
  await expect(page.locator('.edit-status')).toContainText('Sorted A1:B3 by column A, largest to smallest. Records moved together.');
  await expect(page.getByRole('gridcell', { name: 'A2, b' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B2, 2' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, a' })).toBeAttached();

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'A2, a' })).toBeAttached();
  await page.getByRole('button', { name: 'Sort & Filter', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Sort A to Z' }).click();
  await expect(page.getByRole('gridcell', { name: 'A2, a' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, b' })).toBeAttached();

  await page.getByRole('button', { name: 'Sort & Filter', exact: true }).click();
  const filterItem = page.getByRole('menuitem', { name: 'Filter', exact: true });
  await filterItem.click();
  await expect(page.locator('.edit-status')).toContainText('Filter applied to A1:B3. Choose values from a header funnel.');
  await page.getByRole('button', { name: 'Sort & Filter', exact: true }).click();
  await expect(page.getByRole('menuitem', { name: 'Reapply', exact: true })).toBeEnabled();
  await expect(page.getByRole('menuitem', { name: 'Clear', exact: true })).toBeDisabled();
  await page.getByRole('menuitem', { name: 'Filter', exact: true }).click();
});

test('sorts next to surrounding data with the desktop Sort Warning and honors table filter buttons', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'x'], ['B1', 'keep'],
    ['A2', 'b'], ['B2', '2'],
    ['A3', 'a'], ['B3', '1'],
    ['D2', 'n'], ['E2', 'u'],
    ['D3', 'p'], ['E3', 'v'],
    ['D4', 'q'],
  ]);
  await extend(page, 'A1', 2, 0);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'A to Z', exact: true }).click();
  const warning = page.getByRole('dialog', { name: 'Sort Warning', exact: true });
  await expect(warning).toBeVisible();
  await expect(warning.getByText('There is data next to A1:A3. Choose which data to sort.')).toBeVisible();
  await expect(warning.getByRole('radio', { name: 'Expand the selection' })).toBeChecked();
  await expect(warning.getByText('Sort range: A1:B3')).toBeVisible();
  await warning.getByRole('radio', { name: 'Continue with the current selection' }).check();
  await expect(warning.getByText('Sort range: A1:A3. Adjacent columns will stay in place.')).toBeVisible();
  await warning.getByRole('button', { name: 'Sort', exact: true }).click();
  await expect(warning).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'A1, a' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A2, b' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, x' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B1, keep' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B2, 2' })).toBeAttached();

  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await create.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$A$1:$B$3");
  await create.getByRole('checkbox', { name: 'My table has headers' }).check();
  await create.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'A1');
  await expect(page.getByRole('checkbox', { name: 'Filter Button' })).toBeChecked();
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  const toggle = page.getByRole('button', { name: 'Filter', exact: true });
  await expect(toggle).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByRole('button', { name: 'Filter a', exact: true })).toBeVisible();
  await toggle.click();
  await page.getByRole('tab', { name: 'Table Design', exact: true }).click();
  await expect(page.getByRole('checkbox', { name: 'Filter Button' })).not.toBeChecked();
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');
  await expect(page.getByRole('button', { name: 'Filter a', exact: true })).toHaveCount(0);
  await toggle.click();
  await expect(toggle).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByRole('button', { name: 'Filter a', exact: true })).toBeVisible();

  // Outside the table the table's filter leaves the toggle off, and pressing it filters the selected cells.
  await extend(page, 'D2', 1, 1);
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');
  await expect(page.getByRole('button', { name: 'Filter a', exact: true })).toBeVisible();
  await toggle.click();
  await expect(page.locator('.edit-status')).toContainText('Filter applied to D2:E3. Choose values from a header funnel.');
  await expect(toggle).toHaveAttribute('aria-pressed', 'true');

  await toggle.click();
  await expect(page.locator('.edit-status')).toContainText('Filter removed. Manually hidden rows stay hidden.');
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');

  // A single non-empty cell filters the data block around it.
  await go(page, 'D3');
  await toggle.click();
  await expect(page.locator('.edit-status')).toContainText('Filter applied to D2:E4. Choose values from a header funnel.');
  await expect(toggle).toHaveAttribute('aria-pressed', 'true');
  await toggle.click();

  await go(page, 'D5');
  await toggle.click();
  await expect(page.locator('.edit-status')).toContainText('Select a range with data before turning on the filter.');
  await expect(toggle).toHaveAttribute('aria-pressed', 'false');
});

test('opens the Sort dialog with the sort already applied to the table', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Name'], ['B1', 'Score'],
    ['A2', 'bbb'], ['B2', '1'],
    ['A3', 'aaa'], ['B3', '2'],
  ]);
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await create.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$A$1:$B$3");
  await create.getByRole('checkbox', { name: 'My table has headers' }).check();
  await create.getByRole('button', { name: 'OK', exact: true }).click();
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Filter Score', exact: true }).click();
  await page.getByRole('dialog', { name: 'Filter Score', exact: true })
    .getByRole('button', { name: 'Sort Largest to Smallest' }).click();
  await expect(page.getByRole('gridcell', { name: 'A2, aaa' })).toBeAttached();

  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Sort & Filter', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Custom Sort...' }).click();
  const sort = page.getByRole('dialog', { name: 'Sort', exact: true });
  await expect(sort.getByRole('combobox', { name: 'Sort column' })).toHaveValue('2');
  await expect(sort.getByRole('combobox', { name: 'Sort order' })).toHaveValue('desc');
  await expect(sort.getByRole('checkbox', { name: 'My data has headers' })).toBeChecked();
  await sort.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(sort).toBeHidden();
});

test('filters a column to (Blanks) only', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Ticket'], ['B1', 'Reply hrs'],
    ['A2', 'T-1'], ['B2', '2.5'],
    ['A3', 'T-2'],
    ['A4', 'T-3'], ['B4', '4.0'],
  ]);
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Filter', exact: true }).click();
  await expect(page.locator('.edit-status')).toContainText('Filter applied to A1:B4.');

  await page.getByRole('button', { name: 'Filter Reply hrs', exact: true }).click();
  const dropdown = page.getByRole('dialog', { name: 'Filter Reply hrs', exact: true });
  const ok = dropdown.getByRole('button', { name: 'OK', exact: true });
  await dropdown.getByRole('checkbox', { name: '(Select All)' }).uncheck();
  await expect(ok).toBeDisabled();
  await dropdown.getByRole('checkbox', { name: '(Blanks)' }).check();
  await expect(ok).toBeEnabled();
  await ok.click();
  await expect(dropdown).toBeHidden();

  await expect(page.locator('.edit-status')).toContainText('Filtered Reply hrs. 1 of 3 records');
  await expect(page.getByRole('gridcell', { name: 'A2, T-1' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A3, T-2' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, T-3' })).toHaveCount(0);

  await page.getByRole('button', { name: 'Clear filter' }).click();
  await expect(page.getByRole('gridcell', { name: 'A2, T-1' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, T-2' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, T-3' })).toBeAttached();
});

test('performs multi-level sorting and conditional Number Filters with live SUBTOTAL updates', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Dept'], ['B1', 'Score'],
    ['A2', 'Sales'], ['B2', '10'],
    ['A3', 'Ops'], ['B3', '30'],
    ['A4', 'Ops'], ['B4', '20'],
    ['A5', 'Sales'], ['B5', '40'],
    ['A7', 'Total'], ['B7', '=SUBTOTAL(109,B2:B5)'],
  ]);

  // Multi-level sort: Dept A->Z, then Score Largest to Smallest.
  await extend(page, 'A1', 4, 1);
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const sort = page.getByRole('dialog', { name: 'Sort', exact: true });
  await sort.getByRole('button', { name: 'Add Level' }).click();
  await sort.getByRole('combobox', { name: 'Sort column 2' }).selectOption('2');
  await sort.getByRole('combobox', { name: 'Sort order 2' }).selectOption('desc');
  await sort.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(sort).toBeHidden();

  await expect(page.locator('.edit-status')).toContainText('Sorted A1:B5 by 2 levels.');
  await expect(page.getByRole('gridcell', { name: 'A2, Ops' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B2, 30' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B3, 20' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, Sales' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B4, 40' })).toBeAttached();

  // Filter Score > 25 via Number Filters -> Greater Than...
  await go(page, 'A1');
  await page.getByRole('button', { name: 'Filter', exact: true }).click();
  await page.getByRole('button', { name: 'Filter Score', exact: true }).click();
  const dropdown = page.getByRole('dialog', { name: 'Filter Score', exact: true });
  await dropdown.getByRole('button', { name: /Number Filters/ }).click();
  await dropdown.getByRole('menuitem', { name: 'Greater Than...' }).click();
  const custom = page.getByRole('dialog', { name: 'Custom AutoFilter', exact: true });
  await custom.getByRole('textbox', { name: 'First value' }).fill('25');
  await custom.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(custom).toBeHidden();

  await expect(page.locator('.edit-status')).toContainText('Filtered Score. 2 of 4 records');
  await expect(page.getByRole('gridcell', { name: 'B7, 70' })).toBeAttached();

  // Switch Score filter to Above Average (mean of 10, 20, 30, 40 = 25 -> 30 and 40 -> sum 70)
  await page.getByRole('button', { name: 'Filter Score', exact: true }).click();
  const reopened = page.getByRole('dialog', { name: 'Filter Score', exact: true });
  await reopened.getByRole('button', { name: /Number Filters/ }).click();
  await reopened.getByRole('menuitem', { name: 'Above Average' }).click();
  await expect(page.getByRole('gridcell', { name: 'B7, 70' })).toBeAttached();
});

test('retains multi-level table sort state when reopening Sort dialog and shows sort arrows on all sorted columns', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Region'], ['B1', 'Units'],
    ['A2', 'West'], ['B2', '10'],
    ['A3', 'East'], ['B3', '50'],
    ['A4', 'East'], ['B4', '20'],
  ]);
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Table', exact: true }).click();
  const create = page.getByRole('dialog', { name: 'Create Table' });
  await create.getByRole('textbox', { name: 'Range', exact: true }).fill("='Sheet1'!$A$1:$B$4");
  await create.getByRole('checkbox', { name: 'My table has headers' }).check();
  await create.getByRole('button', { name: 'OK', exact: true }).click();

  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const sort = page.getByRole('dialog', { name: 'Sort', exact: true });
  await sort.getByRole('button', { name: 'Add Level' }).click();
  await sort.getByRole('combobox', { name: 'Sort column 2' }).selectOption('2');
  await sort.getByRole('combobox', { name: 'Sort order 2' }).selectOption('desc');
  await sort.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(sort).toBeHidden();

  // Both sorted table header funnel buttons must show their respective sort direction arrows.
  await expect(page.getByRole('button', { name: 'Filter Region', exact: true })).toHaveAttribute('data-sort', 'asc');
  await expect(page.getByRole('button', { name: 'Filter Units', exact: true })).toHaveAttribute('data-sort', 'desc');

  // Reopening Sort dialog preserves both levels.
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const reopenedSort = page.getByRole('dialog', { name: 'Sort', exact: true });
  await expect(reopenedSort.getByRole('combobox', { name: 'Sort column', exact: true })).toHaveValue('1');
  await expect(reopenedSort.getByRole('combobox', { name: 'Sort order', exact: true })).toHaveValue('asc');
  await expect(reopenedSort.getByRole('combobox', { name: 'Sort column 2', exact: true })).toHaveValue('2');
  await expect(reopenedSort.getByRole('combobox', { name: 'Sort order 2', exact: true })).toHaveValue('desc');

  // Deleting all levels in Sort dialog and clicking OK clears header sort arrows.
  await reopenedSort.getByRole('button', { name: 'Delete Level' }).click();
  await reopenedSort.getByRole('button', { name: 'Delete Level' }).click();
  await expect(reopenedSort.getByRole('button', { name: 'Delete Level' })).toBeDisabled();
  await reopenedSort.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(reopenedSort).toBeHidden();
  await expect(page.getByRole('button', { name: 'Filter Region', exact: true })).not.toHaveAttribute('data-sort', /.+/);
  await expect(page.getByRole('button', { name: 'Filter Units', exact: true })).not.toHaveAttribute('data-sort', /.+/);
});

test('supports NEW LIST in Custom Lists, disables predefined lists, and remembers non-table sort after moving away and back', async ({ page }) => {
  await page.goto(path);
  await enter(page, [
    ['A1', 'Priority'], ['B1', 'Item'],
    ['A2', 'Low'], ['B2', '2'],
    ['A3', 'High'], ['B3', '1'],
    ['A4', 'Medium'], ['B4', '3'],
  ]);

  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const sort = page.getByRole('dialog', { name: 'Sort', exact: true });

  // Open Custom Lists from Order dropdown.
  await sort.getByRole('combobox', { name: 'Sort order', exact: true }).selectOption('custom');
  const lists = page.getByRole('dialog', { name: 'Custom Lists', exact: true });
  await expect(lists).toBeVisible();
  await expect(lists.getByLabel('Import list from cells:')).toHaveCount(0);
  const entries = lists.getByRole('textbox', { name: 'List entries' });
  await expect(entries).toBeEnabled();

  // Selecting a predefined list disables editing the entries textarea and Add button.
  await lists.getByRole('option', { name: 'Sun, Mon, Tue, Wed, Thu, Fri, Sat' }).click();
  await expect(entries).toBeDisabled();
  await expect(lists.getByRole('button', { name: 'Add', exact: true })).toBeDisabled();

  // Switching back to NEW LIST lets the user create and save a custom list.
  await lists.getByRole('option', { name: 'NEW LIST' }).click();
  await expect(entries).toBeEnabled();
  await entries.fill('High\nMedium\nLow');
  await lists.getByRole('button', { name: 'Add', exact: true }).click();
  await lists.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(lists).toBeHidden();

  await sort.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(sort).toBeHidden();
  await expect(page.getByRole('gridcell', { name: 'A2, High' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, Medium' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A4, Low' })).toBeAttached();

  // Move caret completely outside the sorted block, then move back and reopen Sort dialog.
  await go(page, 'E8');
  await go(page, 'B3');
  await page.getByRole('button', { name: 'Sort', exact: true }).click();
  const reopened = page.getByRole('dialog', { name: 'Sort', exact: true });
  await expect(reopened.getByRole('combobox', { name: 'Sort column', exact: true })).toHaveValue('1');
  await expect(reopened.getByRole('combobox', { name: 'Sort order', exact: true })).toHaveValue('custom-asc');
  await reopened.getByRole('button', { name: 'Cancel', exact: true }).click();
});
