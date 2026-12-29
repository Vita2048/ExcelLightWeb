import { expect, test, type Page } from '@playwright/test';
import { fileURLToPath } from 'node:url';

const appPath = '/ExcelLightWeb/';
const nativeFixture = fileURLToPath(new URL('../../docs/showcase/Showcase.exlt', import.meta.url));
test.describe.configure({ timeout: 60_000 });

test.beforeEach(async ({ page }) => {
  page.on('dialog', dialog => { void dialog.accept(); });
});

test.afterEach(async ({ page }) => {
  if (!page.isClosed()) await page.close({ runBeforeUnload: false });
});

async function disableFileSystemPickers(page: Page) {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
}

async function openFileBackstage(page: Page) {
  await page.getByRole('tab', { name: 'File' }).click();
  await expect(page.getByRole('dialog', { name: 'File Home' })).toBeVisible();
}

async function openShowcase(page: Page) {
  await openFileBackstage(page);
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser).setFiles(nativeFixture);
  await expect(page.locator('.workbook-title')).toHaveText('Showcase');
  await expect(page.getByRole('dialog', { name: 'File Home' })).toHaveCount(0);
}

async function setActiveWorkspaceLeaseExpired(page: Page): Promise<number> {
  return page.evaluate(async () => {
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      const request = indexedDB.open('excellight-workspace', 2);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    const transaction = db.transaction('locks', 'readwrite');
    const done = new Promise<void>((resolve, reject) => {
      transaction.oncomplete = () => resolve();
      transaction.onabort = transaction.onerror = () => reject(transaction.error);
    });
    const locks = transaction.objectStore('locks');
    const request = locks.getAll();
    let count = 0;
    request.onsuccess = () => {
      const current = request.result as { id: string; owner: string; expiresAt: number }[];
      count = current.length;
      for (const lock of current) locks.put({ ...lock, expiresAt: Date.now() - 1 });
    };
    await done;
    db.close();
    return count;
  });
}

async function seedVersionOneDatabase(page: Page, settings: Record<string, unknown>) {
  await page.evaluate(async oldSettings => {
    const name = 'excellight-workspace';
    await new Promise<void>((resolve, reject) => {
      const remove = indexedDB.deleteDatabase(name);
      remove.onblocked = () => reject(new Error('Old workspace database stayed open.'));
      remove.onerror = () => reject(new Error('Could not reset the old workspace database: ' +
        (remove.error ? remove.error.name + ': ' + remove.error.message : 'IndexedDB supplied no error detail.')));
      remove.onsuccess = () => {
        const create = indexedDB.open(name, 1);
        create.onupgradeneeded = () => {
          const db = create.result;
          db.createObjectStore('workspaces', { keyPath: 'id' });
          db.createObjectStore('settings', { keyPath: 'id' });
          db.createObjectStore('recovery', { keyPath: 'id' });
          db.createObjectStore('locks', { keyPath: 'id' });
        };
        create.onerror = () => reject(create.error);
        create.onsuccess = () => {
          const db = create.result;
          const transaction = db.transaction(['settings', 'workspaces'], 'readwrite');
          transaction.objectStore('settings').put({ id: 'user', ...oldSettings });
          transaction.objectStore('workspaces').put({
            id: 'retained', name: 'Retained v1 workspace', package: new Uint8Array([1, 2, 3]).buffer,
            source: 'native', createdAt: 1, updatedAt: 1, lastUsedAt: 1,
          });
          transaction.oncomplete = () => { db.close(); resolve(); };
          transaction.onabort = transaction.onerror = () => reject(transaction.error);
        };
      };
    });
  }, settings);
}

async function seedVersionOneAndReload(page: Page, settings: Record<string, unknown>) {
  // Use a same-origin 404 page so the app cannot open and hold its database while seeding.
  await page.goto(appPath + 'test-only-seed');
  await seedVersionOneDatabase(page, settings);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
}

async function readLocalCalculationMode(page: Page): Promise<string> {
  return page.evaluate(async () => new Promise<string>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const request = db.transaction('preferences', 'readonly').objectStore('preferences').get('user');
      request.onsuccess = () => { resolve(request.result.nativeCalculation); db.close(); };
      request.onerror = () => { reject(request.error); db.close(); };
    };
  }));
}

async function readLocalWorkbook(page: Page, name: string): Promise<boolean> {
  return page.evaluate(async expectedName => new Promise<boolean>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const request = db.transaction('workspaces', 'readonly').objectStore('workspaces').getAll();
      request.onsuccess = () => {
        resolve(request.result.some((record: { name: string; package: Blob | ArrayBuffer }) =>
          record.name === expectedName && (record.package instanceof Blob ? record.package.size : record.package.byteLength) > 0));
        db.close();
      };
      request.onerror = () => { reject(request.error); db.close(); };
    };
  }), name);
}

async function readLocalProvenance(page: Page, name: string): Promise<{ source: string; sourceFileName?: string } | undefined> {
  return page.evaluate(async expectedName => new Promise<{ source: string; sourceFileName?: string } | undefined>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const request = db.transaction('workspaces', 'readonly').objectStore('workspaces').getAll();
      request.onsuccess = () => {
        const record = request.result.find((item: { name: string }) => item.name === expectedName);
        resolve(record && { source: record.source, ...(record.sourceFileName && { sourceFileName: record.sourceFileName }) });
        db.close();
      };
      request.onerror = () => { reject(request.error); db.close(); };
    };
  }), name);
}

async function seedImportedSourceProvenance(page: Page, name: string, sourceFileName: string) {
  await page.evaluate(async ({ expectedName, importedFileName }) => new Promise<void>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const transaction = db.transaction('workspaces', 'readwrite');
      const store = transaction.objectStore('workspaces');
      const request = store.getAll();
      request.onsuccess = () => {
        const record = request.result.find((item: { name: string }) => item.name === expectedName);
        if (!record) { transaction.abort(); return; }
        store.put({ ...record, source: 'xlsx', sourceFileName: importedFileName });
      };
      transaction.oncomplete = () => { db.close(); resolve(); };
      transaction.onabort = transaction.onerror = () => { db.close(); reject(transaction.error ?? new Error('Workspace provenance update failed.')); };
    };
  }), { expectedName: name, importedFileName: sourceFileName });
}

async function readLocalRecoveryCount(page: Page): Promise<number> {
  return page.evaluate(async () => new Promise<number>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const request = db.transaction('recovery', 'readonly').objectStore('recovery').count();
      request.onsuccess = () => { resolve(request.result); db.close(); };
      request.onerror = () => { reject(request.error); db.close(); };
    };
  }));
}

test('uses the desktop File backstage and persists the Formulas calculation choice', async ({ page }) => {
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  const quickAccess = page.getByRole('group', { name: 'Quick Access' });
  await expect(quickAccess.getByRole('button')).toHaveCount(3);
  await expect(quickAccess.getByRole('button').nth(0)).toHaveAccessibleName('Save');
  await expect(quickAccess.getByRole('button').nth(1)).toHaveAccessibleName('Undo');
  await expect(quickAccess.getByRole('button').nth(2)).toHaveAccessibleName('Redo');
  await openFileBackstage(page);
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  await expect(backstage.locator('.file-backstage-nav')).toHaveCSS('width', '200px');
  await expect(page.getByRole('heading', { name: 'Home' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'New' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Recent' })).toBeVisible();
  await expect(backstage.locator('.file-home-page')).toHaveCSS('padding-left', '32px');
  await expect(backstage.getByRole('button', { name: 'Blank workbook' })).toBeVisible();
  await expect(backstage.getByRole('button', { name: 'Example: Support SLA Dashboard' })).toBeVisible();
  await expect(backstage.getByRole('button', { name: 'Example: Sales Dashboard' })).toBeVisible();
  await expect(backstage.getByRole('button', { name: 'Example: Helios Grid Command Center' })).toBeVisible();
  await expect(backstage.locator('.file-new-gallery')).toHaveCSS('display', 'flex');
  await expect(backstage.locator('.file-template-preview')).toHaveCount(4);
  await expect(page.getByText('No recent workbooks')).toBeVisible();
  await expect(backstage.locator('.file-backstage-nav button')).toHaveText([
    '‹ Back', 'Home', 'New', 'Open', 'Save', 'Save As', 'Print', 'Export', 'Close', 'Account', 'Options', /^Offline/,
  ]);

  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const options = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await expect(options).toBeVisible();
  expect((await options.boundingBox())?.width).toBe(680);
  await expect(options.locator('.options-categories')).toHaveCount(0);
  await expect(options.getByRole('listbox', { name: 'Options categories' }).getByRole('option')).toHaveText(['General', 'Formulas', 'Advanced']);
  await expect(options.getByRole('tab', { name: 'General' })).toHaveCount(0);
  await expect(options.getByLabel('Office Theme')).toHaveCount(0);
  await expect(options.getByRole('option', { name: 'General', exact: true })).toHaveAttribute('aria-selected', 'true');
  await expect(options.getByText('General options for working with Excel-Lite.')).toBeVisible();
  await expect(options.getByRole('heading', { name: 'When creating new workbooks' })).toBeVisible();
  await expect(options.getByLabel('Use this as the default font:')).toHaveValue('Segoe UI');
  await expect(options.getByLabel('Font size:')).toHaveValue('11');
  await expect(options.getByLabel('Default view for new sheets:')).toHaveValue('normal');
  await expect(options.getByLabel('Include this many sheets:')).toHaveValue('1');
  const generalHeight = (await options.boundingBox())?.height;
  const generalOption = options.getByRole('option', { name: 'General', exact: true });
  await expect(generalOption).toHaveCSS('border-top-width', '0px');
  await expect(generalOption).not.toHaveCSS('background-color', 'rgba(0, 0, 0, 0)');
  await options.getByRole('option', { name: 'Formulas', exact: true }).click();
  expect((await options.boundingBox())?.height).toBe(generalHeight);
  await expect(options.getByRole('heading', { name: 'Calculation options' })).toBeVisible();
  await expect(options.getByRole('heading', { name: 'Error Checking' })).toBeVisible();
  await expect(options.locator('.python-option-group input[name="python-calculation"]').first()).toBeEnabled();
  await expect(options.getByText(/Automatic runs Python cells when a workbook opens/u)).toBeVisible();
  await expect(options.locator('input[name="native-calculation"][value="automatic"]')).toBeChecked();
  await expect(options.locator('input[name="python-calculation"][value="automatic"]')).toBeChecked();
  await options.locator('input[name="native-calculation"][value="manual"]').check();
  await options.locator('input[name="python-calculation"][value="automatic"]').check();
  await options.getByRole('button', { name: 'OK' }).click();
  await expect(options).not.toBeVisible();
  await expect.poll(() => readLocalCalculationMode(page)).toBe('manual');
  await page.reload();
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  await page.getByRole('option', { name: 'Formulas', exact: true }).click();
  await expect(page.locator('input[name="native-calculation"][value="manual"]')).toBeChecked();
  await expect(page.locator('input[name="python-calculation"][value="automatic"]')).toBeChecked();
});

test('Options General settings persist and apply to new workbooks and sheets', async ({ page }) => {
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const options = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await expect(options).toBeVisible();
  await expect(options.locator('.options-pane-banner svg')).toBeVisible();
  await expect(options.getByLabel('Use this as the default font:')).toHaveValue('Segoe UI');
  await expect(options.getByLabel('Font size:')).toHaveValue('11');
  await expect(options.getByLabel('Default view for new sheets:')).toHaveValue('normal');
  await expect(options.getByLabel('Include this many sheets:')).toHaveValue('1');

  await options.getByLabel('Use this as the default font:').selectOption('Arial');
  await options.getByLabel('Font size:').selectOption('14');
  await options.getByLabel('Default view for new sheets:').selectOption('pageBreakPreview');
  await options.getByLabel('Include this many sheets:').fill('3');
  await options.getByRole('button', { name: 'OK' }).click();
  await expect(options).not.toBeVisible();
  await expect.poll(() => page.evaluate(async () => new Promise<number | undefined>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace');
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const request = db.transaction('preferences', 'readonly').objectStore('preferences').get('user');
      request.onsuccess = () => { resolve(request.result?.defaultSheetCount); db.close(); };
      request.onerror = () => { reject(request.error); db.close(); };
    };
  }))).toBe(3);

  await page.reload();
  await expect(page.getByRole('grid')).toBeVisible();
  await expect(page.locator('[data-sheet-tab]')).toHaveText(['Sheet1', 'Sheet2', 'Sheet3']);
  await expect(page.getByRole('button', { name: 'Page Break Preview' })).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByRole('combobox', { name: 'Font family' })).toHaveValue('Arial');
  await expect(page.getByRole('combobox', { name: 'Font size' })).toHaveValue('14');

  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const reopened = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await expect(reopened.getByLabel('Use this as the default font:')).toHaveValue('Arial');
  await expect(reopened.getByLabel('Font size:')).toHaveValue('14');
  await expect(reopened.getByLabel('Default view for new sheets:')).toHaveValue('pageBreakPreview');
  await expect(reopened.getByLabel('Include this many sheets:')).toHaveValue('3');
  await reopened.getByLabel('Default view for new sheets:').selectOption('pageLayout');
  await reopened.getByRole('button', { name: 'OK' }).click();

  await page.getByRole('button', { name: 'New', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Page Layout' })).toHaveAttribute('aria-pressed', 'true');
  await page.getByRole('button', { name: 'New sheet' }).click();
  await expect(page.locator('[data-sheet-tab]')).toHaveText(['Sheet1', 'Sheet4', 'Sheet2', 'Sheet3']);
  await expect(page.getByRole('button', { name: 'Page Layout' })).toHaveAttribute('aria-pressed', 'true');
});

test('Options Advanced settings apply editing, display, and per-worksheet options', async ({ page }) => {
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await expect(page.getByRole('button', { name: 'Save', exact: true })).toBeEnabled();
  await page.getByRole('button', { name: 'New sheet', exact: true }).click();
  await expect(page.locator('[data-sheet-tab]')).toHaveText(['Sheet1', 'Sheet2']);
  await page.locator('[data-sheet-tab]', { hasText: 'Sheet1' }).click();

  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const options = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await expect(options).toBeVisible();
  const generalHeight = (await options.boundingBox())?.height;
  await options.getByRole('option', { name: 'Advanced', exact: true }).click();
  expect((await options.boundingBox())?.width).toBe(680);
  expect((await options.boundingBox())?.height).toBe(generalHeight);
  await expect(options.locator('.options-pane-banner svg')).toBeVisible();
  await expect(options.getByText('Advanced options for working with Excel-Lite.')).toBeVisible();
  await expect(options.getByRole('heading', { name: 'Editing options' })).toBeVisible();
  await expect(options.getByRole('heading', { name: 'Display', exact: true })).toBeVisible();

  // Configure Editing options: move Right, auto decimal 2 places
  await options.getByLabel('Direction:').selectOption('right');
  await options.getByLabel('Automatically insert a decimal point').check();
  await options.getByLabel('Places:').fill('2');

  // Configure Display: ruler units Millimeters, hide formula bar, recent workbooks 0
  await options.getByLabel('Ruler units').selectOption('mm');
  await options.getByLabel('Show formula bar').uncheck();
  await options.getByLabel('Show this number of Recent Workbooks:').fill('0');

  // Verify Use system separators and Gridline color match Error Checking combo UI
  await expect(options.getByLabel('Use system separators')).toBeChecked();
  await expect(options.getByLabel('Decimal separator:')).toBeDisabled();
  await expect(options.getByLabel('Thousands separator:')).toBeDisabled();
  await expect(options.locator('.options-error-row .appearance-combo')).toBeVisible();
  await expect(options.locator('.options-error-row .color-swatch-bar')).toHaveCSS('background-color', 'rgb(56, 56, 56)');
  await options.getByLabel('Use system separators').uncheck();
  await options.getByLabel('Decimal separator:').fill(',');
  await options.getByLabel('Thousands separator:').fill('.');

  // Configure Display options for Sheet1: Show formulas ON, headers OFF
  await options.getByLabel('Show row and column headers').uncheck();
  await options.getByLabel('Show formulas in cells instead of their calculated results').check();

  // Switch dropdown to Sheet2 and verify Sheet2 still has defaults
  await options.locator('.options-sheet-trigger').click();
  const menu = options.getByRole('listbox', { name: 'Choose worksheet' });
  await expect(menu.locator('.options-sheet-menu-workbook')).toContainText('Book1');
  await menu.getByRole('option', { name: 'Sheet2' }).click();
  await expect(options.getByLabel('Show row and column headers')).toBeChecked();
  await expect(options.getByLabel('Show formulas in cells instead of their calculated results')).not.toBeChecked();

  await options.getByRole('button', { name: 'OK' }).click();
  await expect(options).not.toBeVisible();
  await page.getByRole('button', { name: /Back/u }).click();

  // Formula bar is hidden
  await expect(page.locator('.formula-bar')).toHaveCount(0);

  // Typing 123 inserts 1.23 and Enter moves selection Right (A1 -> B1)
  const grid = page.getByRole('grid');
  await grid.click({ position: { x: 20, y: 12 } });
  await page.keyboard.type('123');
  await page.keyboard.press('Enter');
  await expect(grid).toHaveAttribute('aria-activedescendant', /-B1$/u);
  await expect(page.locator('[role="gridcell"][id$="-A1"]')).toHaveAttribute('aria-label', /1,23/u);

  // Switch to Sheet2: Sheet2 has its own defaults (Show formulas OFF, Headings ON)
  await page.locator('[data-sheet-tab]', { hasText: 'Sheet2' }).click();
  await page.getByRole('tab', { name: 'View', exact: true }).click();
  await expect(page.getByRole('checkbox', { name: 'Headings' })).toBeChecked();
  await expect(page.getByRole('checkbox', { name: 'Show Formulas' })).not.toBeChecked();
  await page.locator('[role="tabpanel"]').getByRole('button', { name: 'Page Layout' }).click();
  await expect(page.locator('.page-layout-view')).toHaveAttribute('data-unit', 'mm');

  // Switch back to Sheet1: headings remain OFF and Show Formulas stays ON
  await page.locator('[data-sheet-tab]', { hasText: 'Sheet1' }).click();
  await expect(page.getByRole('checkbox', { name: 'Headings' })).not.toBeChecked();
  await expect(page.getByRole('checkbox', { name: 'Show Formulas' })).toBeChecked();

  // Verify persistence across reload
  await page.reload();
  await expect(page.getByRole('grid')).toBeVisible();
  const recovery = page.getByRole('dialog', { name: 'Recover your workbook?' });
  try {
    await recovery.waitFor({ state: 'visible', timeout: 5000 });
    await recovery.getByRole('button', { name: 'Discard' }).click();
    await expect(recovery).not.toBeVisible();
  } catch {
    // Recovery snapshot may not have flushed before reload.
  }
  await expect(page.locator('.formula-bar')).toHaveCount(0);
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  await page.getByRole('option', { name: 'Advanced', exact: true }).click();
  await expect(page.getByLabel('Direction:')).toHaveValue('right');
  await expect(page.getByLabel('Automatically insert a decimal point')).toBeChecked();
  await expect(page.getByLabel('Places:')).toHaveValue('2');
  await expect(page.getByLabel('Show this number of Recent Workbooks:')).toHaveValue('0');
  await expect(page.getByLabel('Ruler units')).toHaveValue('mm');
  await expect(page.getByLabel('Show formula bar')).not.toBeChecked();
  await expect(page.getByLabel('Use system separators')).not.toBeChecked();
  await expect(page.getByLabel('Decimal separator:')).toHaveValue(',');
  await expect(page.getByLabel('Thousands separator:')).toHaveValue('.');
});

test('Options Advanced General opens Custom Lists dialog and imports a list from cells', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await grid.waitFor({ state: 'visible' });

  await grid.click({ position: { x: 20, y: 12 } });
  await page.keyboard.type('First');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Second');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Third');
  await page.keyboard.press('Enter');

  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  const options = page.getByRole('dialog', { name: 'Excel-Lite Options' });
  await options.getByRole('option', { name: 'Advanced', exact: true }).click();
  await options.getByRole('button', { name: 'Edit Custom Lists...', exact: true }).click();

  const lists = page.getByRole('dialog', { name: 'Custom Lists', exact: true });
  await expect(lists).toBeVisible();
  await expect(lists.getByText('Press Enter to separate list entries.')).toBeVisible();
  await lists.getByRole('button', { name: 'Select cells to import', exact: true }).click();
  const picker = page.locator('.range-picker-floating-panel');
  await expect(picker).toBeVisible();
  const gridBox = (await grid.boundingBox())!;
  await page.mouse.move(gridBox.x + 80, gridBox.y + 34);
  await page.mouse.down();
  await page.mouse.move(gridBox.x + 80, gridBox.y + 78);
  await page.mouse.up();
  await picker.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(lists).toBeVisible();
  await expect(lists.getByLabel('Import list from cells:')).toHaveValue(/\$A\$1:\$A\$3/u);
  await lists.getByRole('button', { name: 'Import', exact: true }).click();

  await expect(lists.getByRole('option', { name: 'First, Second, Third' })).toBeVisible();
  await expect(lists.getByRole('textbox', { name: 'List entries' })).toHaveValue('First\nSecond\nThird');
  await lists.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(lists).not.toBeVisible();
  await options.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(options).not.toBeVisible();
});

test('Quick Access Save names the browser copy and Recent can remove it without touching disk', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const quickAccess = page.getByRole('group', { name: 'Quick Access' });
  const save = quickAccess.getByRole('button', { name: 'Save', exact: true });
  await expect(save).toBeEnabled();
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.type('Quick Access save');
  await page.keyboard.press('Enter');
  await save.click();
  const nameDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(nameDialog).toBeVisible();
  await expect(nameDialog.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('Book1');
  await nameDialog.getByRole('textbox', { name: 'Workbook name' }).fill('Forecast');
  await nameDialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Forecast');
  await expect(page.getByRole('button', { name: 'Sheet1', exact: true })).toBeVisible();
  await expect(page.locator('.status-bar [role="status"]')).toContainText('Saved to this browser');
  await expect.poll(() => readLocalWorkbook(page, 'Forecast')).toBe(true);
  await openFileBackstage(page);
  const remove = page.getByRole('button', { name: 'Remove Forecast from this browser' });
  await expect(remove).toBeDisabled();
  await page.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');
  await expect(remove).toBeEnabled();
  await remove.click();
  const removal = page.getByRole('dialog', { name: 'Remove Forecast from this browser?' });
  await expect(removal.getByText(/does not delete an \.exlt file in Downloads/)).toBeVisible();
  await removal.getByRole('button', { name: 'Remove', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Open recent Forecast' })).toHaveCount(0);
  await expect.poll(() => readLocalWorkbook(page, 'Forecast')).toBe(false);
});

test('opens a native workbook, saves locally, lists Recent and exports without marking later edits saved', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await openShowcase(page);
  const grid = page.getByRole('grid');
  await grid.focus();
  await expect(grid).toBeFocused();
  await page.keyboard.type('Saved in browser');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'A1, Saved in browser' })).toBeAttached();
  await openFileBackstage(page);
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Showcase');
  await expect(page.locator('.status-bar [role="status"]')).toContainText('Saved to this browser');

  await openFileBackstage(page);
  await expect(page.getByRole('button', { name: 'Open recent Showcase' })).toBeVisible();
  await page.getByRole('button', { name: 'New', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Open recent Showcase' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Showcase');
  await expect(page.getByRole('gridcell', { name: 'A1, Saved in browser' })).toHaveAttribute('aria-label', 'A1, Saved in browser');

  await page.getByRole('grid').focus();
  await page.keyboard.type('Newer edit');
  await page.keyboard.press('Enter');
  await openFileBackstage(page);
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('button', { name: /ExcelLight Package \(\.exlt\)/ }).click();
  expect((await download).suggestedFilename()).toMatch(/\.exlt$/i);
  await expect(page.locator('.workbook-title')).toHaveText('Showcase *');
  await expect(page.locator('.status-bar .edit-status')).toContainText('Export download started');
});

test('flushes an editor before New and honors Save, Don’t Save and Cancel', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.type('Draft text');
  await page.getByRole('tab', { name: 'File' }).click();
  await page.getByRole('button', { name: 'Blank workbook' }).click();
  const prompt = page.getByRole('dialog', { name: 'Save changes to Book1?' });
  await expect(prompt).toBeVisible();
  await prompt.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('gridcell', { name: 'A1, Draft text' })).toHaveAttribute('aria-label', 'A1, Draft text');
  await page.getByRole('button', { name: 'New', exact: true }).click();
  await page.getByRole('dialog', { name: 'Save changes to Book1?' }).getByRole('button', { name: 'Save', exact: true }).click();
  const localSave = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(localSave).toBeVisible();
  await localSave.getByRole('textbox', { name: 'Workbook name' }).fill('Draft workbook');
  await localSave.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');
  await expect.poll(() => readLocalWorkbook(page, 'Draft workbook')).toBe(true);

  await grid.focus();
  await page.keyboard.type('Discard me');
  await page.keyboard.press('Enter');
  await page.getByRole('tab', { name: 'File' }).click();
  await page.getByRole('button', { name: 'New', exact: true }).click();
  await page.getByRole('dialog', { name: 'Save changes to Book1?' }).getByRole('button', { name: "Don't Save" }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');
  await expect(page.getByRole('gridcell', { name: 'A1, blank' })).toHaveAttribute('aria-label', 'A1, blank');
});

test('cancels local Save As without changing the draft and saves a named Recent copy', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.type('Save As draft');
  await page.keyboard.press('Enter');

  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Save As', exact: true }).click();
  const saveAs = page.getByRole('dialog', { name: 'Save As' });
  await expect(saveAs).toBeVisible();
  await saveAs.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(saveAs).not.toBeVisible();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('gridcell', { name: 'A1, Save As draft' })).toHaveAttribute('aria-label', 'A1, Save As draft');

  await page.getByRole('button', { name: 'Save As', exact: true }).click();
  const saveAsAgain = page.getByRole('dialog', { name: 'Save As' });
  await saveAsAgain.getByRole('textbox', { name: 'Workbook name' }).fill('Quarterly');
  await saveAsAgain.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Quarterly');
  await expect.poll(() => readLocalWorkbook(page, 'Quarterly')).toBe(true);
  await openFileBackstage(page);
  await expect(page.getByRole('button', { name: 'Open recent Quarterly' })).toBeVisible();
});

test('creates an unsaved, independent Support SLA workbook and Save As stores that copy', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Example: Support SLA Dashboard' }).click();

  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('button', { name: 'Dashboard', exact: true })).toHaveAttribute('aria-current', 'true');
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('B3');
  await nameBox.press('Enter');
  await expect(page.locator('[role="gridcell"][id$="-B3"]')).toHaveAttribute('aria-label', /Support ticket SLA/u);
  await nameBox.fill('B6');
  await nameBox.press('Enter');
  await expect(page.locator('[role="gridcell"][id$="-B6"]')).toHaveAttribute('aria-label', /610/u);

  await openFileBackstage(page);
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  await expect(backstage.getByText('No recent workbooks')).toBeVisible();
  await expect(backstage.locator('[role="status"]')).toHaveCount(0);
  await expect(backstage.getByText('New workbook from Support SLA Dashboard.')).toHaveCount(0);
  await backstage.getByRole('button', { name: 'Save As', exact: true }).click();
  const saveAs = page.getByRole('dialog', { name: 'Save As' });
  await expect(saveAs.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('Book1');
  await saveAs.getByRole('textbox', { name: 'Workbook name' }).fill('Support SLA Copy');
  await saveAs.getByRole('button', { name: 'Save', exact: true }).click();

  await expect(page.locator('.workbook-title')).toHaveText('Support SLA Copy');
  await expect.poll(() => readLocalWorkbook(page, 'Support SLA Copy')).toBe(true);
  await openFileBackstage(page);
  await expect(page.getByRole('button', { name: 'Open recent Support SLA Copy' })).toBeVisible();
});

test('Save on a Support SLA template uses the normal first-save naming flow', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Example: Support SLA Dashboard' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');

  await openFileBackstage(page);
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Save', exact: true }).click();
  const saveDialog = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(saveDialog.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('Book1');
  await saveDialog.getByRole('textbox', { name: 'Workbook name' }).fill('Support SLA Saved');
  await saveDialog.getByRole('button', { name: 'Save', exact: true }).click();

  await expect(page.locator('.workbook-title')).toHaveText('Support SLA Saved');
  await expect.poll(() => readLocalWorkbook(page, 'Support SLA Saved')).toBe(true);
});

test('creates an unsaved, independent Sales Dashboard workbook and Save As stores that copy', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Example: Sales Dashboard' }).click();

  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('button', { name: 'Dashboard', exact: true })).toHaveAttribute('aria-current', 'true');
  await expect(page.getByRole('button', { name: 'Orders', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Pivot', exact: true })).toBeVisible();
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('A1');
  await nameBox.press('Enter');
  await expect(page.locator('[role="gridcell"][id$="-A1"]')).toHaveAttribute('aria-label', /Sales Dashboard/u);
  await nameBox.fill('C5');
  await nameBox.press('Enter');
  await expect(page.locator('[role="gridcell"][id$="-C5"]')).toHaveAttribute('aria-label', /150/u);
  await nameBox.fill('A19');
  await nameBox.press('Enter');
  await expect(page.locator('[role="gridcell"][id$="-A19"]')).not.toHaveAttribute('aria-label', /#SPILL!/u);
  await expect(page.locator('[role="gridcell"][id$="-A19"]')).toHaveAttribute('aria-label', /SO-1090/u);
  await expect(page.locator('[role="gridcell"][id$="-B19"]')).toHaveAttribute('aria-label', /Developer Laptop 14/u);
  await expect(page.locator('[role="gridcell"][id$="-D19"]')).toHaveAttribute('aria-label', /€6,966\.00/u);

  await openFileBackstage(page);
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  await backstage.getByRole('button', { name: 'Save As', exact: true }).click();
  const saveAs = page.getByRole('dialog', { name: 'Save As' });
  await expect(saveAs.getByRole('textbox', { name: 'Workbook name' })).toHaveValue('Book1');
  await saveAs.getByRole('textbox', { name: 'Workbook name' }).fill('Sales Dashboard Copy');
  await saveAs.getByRole('button', { name: 'Save', exact: true }).click();

  await expect(page.locator('.workbook-title')).toHaveText('Sales Dashboard Copy');
  await expect.poll(() => readLocalWorkbook(page, 'Sales Dashboard Copy')).toBe(true);
  await openFileBackstage(page);
  await expect(page.getByRole('button', { name: 'Open recent Sales Dashboard Copy' })).toBeVisible();
});

test('hides the blue Home status after native Save As is cancelled', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showSaveFilePicker', {
      configurable: true,
      value: async () => { throw new DOMException('User cancelled the picker.', 'AbortError'); },
    });
  });
  await page.goto(appPath);
  await expect(page.getByRole('grid')).toBeVisible();
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Save As', exact: true }).click();
  await expect(page.getByText('Save As cancelled.', { exact: true })).toHaveCount(0);
  await expect(page.getByRole('dialog', { name: 'File Home' }).locator('[role="status"]')).toHaveCount(0);
  await expect(page.locator('.status-bar [role="status"]')).not.toContainText('Save As cancelled.');
});

test('keeps imported-source provenance when a Recent workbook is locally saved', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  await openShowcase(page);
  await seedImportedSourceProvenance(page, 'Showcase', 'annual-report.xlsx');
  await openFileBackstage(page);
  await page.getByRole('button', { name: 'Open recent Showcase' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Showcase');
  await page.getByRole('grid').focus();
  await page.keyboard.type('Edited imported source');
  await page.keyboard.press('Enter');
  await openFileBackstage(page);
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Save', exact: true }).click();
  await expect.poll(() => readLocalProvenance(page, 'Showcase')).toEqual({ source: 'xlsx', sourceFileName: 'annual-report.xlsx' });
});

test('offers explicit reload recovery for an unsaved native snapshot', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.type('Recovered value');
  await page.keyboard.press('Enter');
  await expect.poll(() => readLocalRecoveryCount(page)).toBe(1);
  await openFileBackstage(page);
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  await expect(backstage.locator('[role="status"]')).toHaveCount(0);
  await page.getByRole('button', { name: /Back/ }).click();
  await expect(page.locator('.status-bar [role="status"]')).toContainText('Local recovery copy updated.');
  await page.reload();
  const recovery = page.getByRole('dialog', { name: 'Recover your workbook?' });
  await expect.poll(() => readLocalRecoveryCount(page)).toBe(1);
  await expect(recovery).toBeVisible();
  await recovery.getByRole('button', { name: 'Recover' }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('gridcell', { name: 'A1, Recovered value' })).toHaveAttribute('aria-label', 'A1, Recovered value');
});

test('does not open the same Recent workbook in two tabs and releases it through Close', async ({ page }) => {
  await page.context().addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
  await page.goto(appPath);
  await openShowcase(page);
  const second = await page.context().newPage();
  await second.goto(appPath);
  await openFileBackstage(second);
  await second.getByRole('button', { name: 'Remove Showcase from this browser' }).click();
  const removal = second.getByRole('dialog', { name: 'Remove Showcase from this browser?' });
  await removal.getByRole('button', { name: 'Remove', exact: true }).click();
  await expect(second.getByRole('dialog', { name: 'Workbook already open' })).toBeVisible();
  await second.getByRole('dialog', { name: 'Workbook already open' }).getByRole('button', { name: 'Close', exact: true }).click();
  await expect(second.getByRole('button', { name: 'Open recent Showcase' })).toBeVisible();
  await second.getByRole('button', { name: 'Open recent Showcase' }).click();
  await expect(second.getByRole('dialog', { name: 'Workbook already open' })).toBeVisible();
  await expect(second.locator('.workbook-title')).toHaveText('Book1');
  await second.getByRole('dialog', { name: 'Workbook already open' }).getByRole('button', { name: 'Close', exact: true }).click();
  await page.bringToFront();
  await page.getByRole('tab', { name: 'File' }).click();
  await page.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1');
  await second.bringToFront();
  await second.getByRole('button', { name: 'Open recent Showcase' }).click();
  await expect(second.locator('.workbook-title')).toHaveText('Showcase');
});

test('reclaims an expired workspace lease when returning to a single app tab', async ({ page }) => {
  await page.goto(appPath);
  await page.getByRole('grid').waitFor();
  await expect.poll(() => setActiveWorkspaceLeaseExpired(page)).toBe(1);
  await page.waitForTimeout(5_500);
  await expect(page.getByRole('dialog', { name: 'Workbook open in another tab' })).toHaveCount(0);
  await expect(page.getByRole('grid')).toBeVisible();
});

test('an IndexedDB transaction failure preserves the dirty workbook and its values', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await grid.focus();
  await page.keyboard.type('Keep after quota failure');
  await page.keyboard.press('Enter');
  await page.evaluate(() => {
    const original = IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put = function (value: unknown, key?: IDBValidKey) {
      if (this.name === 'workspaces') {
        this.transaction.abort();
        throw new DOMException('Quota exceeded.', 'QuotaExceededError');
      }
      return original.call(this, value, key);
    };
  });
  await openFileBackstage(page);
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Save', exact: true }).click();
  const firstSave = page.getByRole('dialog', { name: 'Save to this browser' });
  await expect(firstSave).toBeVisible();
  await firstSave.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.getByRole('dialog', { name: 'Save failed' })).toBeVisible();
  await page.getByRole('dialog', { name: 'Save failed' }).getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.locator('.workbook-title')).toHaveText('Book1 *');
  await expect(page.getByRole('gridcell', { name: 'A1, Keep after quota failure' })).toHaveAttribute('aria-label', 'A1, Keep after quota failure');
});

test('migrates v1 local settings and retains workspaces', async ({ page }) => {
  await seedVersionOneAndReload(page, { manual: true, pythonAutomatic: false, findHistory: ['reopened'] });
  await openFileBackstage(page);
  await expect(page.getByRole('button', { name: 'Open recent Retained v1 workspace' })).toBeVisible();
  await page.getByRole('button', { name: 'Options', exact: true }).click();
  await page.getByRole('option', { name: 'Formulas', exact: true }).click();
  await expect(page.locator('input[name="native-calculation"][value="manual"]')).toBeChecked();
  await expect(page.locator('input[name="python-calculation"][value="manual"]')).toBeChecked();
});

test('aborts an invalid settings migration without deleting existing local data', async ({ page }) => {
  await seedVersionOneAndReload(page, { manual: 'invalid' });
  await openFileBackstage(page);
  await expect(page.getByText(/Local calculation preference is invalid/)).toBeVisible();
  const retained = await page.evaluate(async () => new Promise<{ version: number; workspace: string; manual: unknown }>((resolve, reject) => {
    const open = indexedDB.open('excellight-workspace', 1);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const transaction = db.transaction(['settings', 'workspaces'], 'readonly');
      const settings = transaction.objectStore('settings').get('user');
      const workspace = transaction.objectStore('workspaces').get('retained');
      let manual: unknown;
      let name = '';
      settings.onsuccess = () => { manual = settings.result.manual; };
      workspace.onsuccess = () => { name = workspace.result.name; };
      transaction.oncomplete = () => { resolve({ version: db.version, workspace: name, manual }); db.close(); };
      transaction.onerror = () => { reject(transaction.error); db.close(); };
    };
  }));
  expect(retained).toEqual({ version: 1, workspace: 'Retained v1 workspace', manual: 'invalid' });
});
