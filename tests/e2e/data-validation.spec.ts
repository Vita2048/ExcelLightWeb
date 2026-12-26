import { expect, test, type Page } from '@playwright/test';
import axe from 'axe-core';

test.describe.configure({ timeout: 60_000 });

const path = '/ExcelLightWeb/';

async function go(page: Page, address: string) {
  const box = page.getByRole('textbox', { name: 'Name box' });
  await box.fill(address);
  await box.press('Enter');
}

async function openDataValidationMenu(page: Page) {
  await page.getByRole('tab', { name: 'Data' }).click();
  await page.getByRole('button', { name: 'Data Validation options', exact: true }).click();
}

async function sampleRedPixelsInCell(page: Page, column: number, row: number) {
  return page.locator('.worksheet-canvas').evaluate((node: HTMLCanvasElement, point) => {
    const header = Number(node.parentElement?.querySelector('.worksheet-scroll')?.getAttribute('data-row-header') ?? 0);
    const ratio = devicePixelRatio;
    const x0 = Math.floor((header + (point.column - 1) * 96 + 1) * ratio);
    const y0 = Math.floor((26 + (point.row - 1) * 26 + 1) * ratio);
    const w = Math.floor(94 * ratio);
    const h = Math.floor(24 * ratio);
    const data = node.getContext('2d')!.getImageData(x0, y0, w, h).data;
    let red = 0;
    for (let i = 0; i < data.length; i += 4) {
      if (data[i]! > 170 && data[i + 1]! < 95 && data[i + 2]! < 95) {
        red++;
      }
    }
    return red;
  }, { column, row });
}

test('configures List validation via Data → Data Tools, picks via dropdown & Alt+Down, shows Input Message & Stop alert, and passes axe', async ({ page }) => {
  await page.context().addInitScript(axe.source);
  await page.goto(path);
  await expect(page.getByRole('grid')).toBeVisible();

  await go(page, 'B2');
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Data Validation...' }).click();

  const dialog = page.getByRole('dialog', { name: 'Data Validation' });
  await expect(dialog).toBeVisible();

  // Configure List source in Settings tab
  await dialog.getByLabel('Allow:').selectOption('list');
  await dialog.getByLabel('Source:').fill('North,South,East');

  // Configure Input Message tab
  await dialog.getByRole('tab', { name: 'Input Message' }).click();
  await dialog.getByLabel('Title:').fill('Region');
  await dialog.getByLabel('Input message:').fill('Pick a sales region');

  // Configure Error Alert tab
  await dialog.getByRole('tab', { name: 'Error Alert' }).click();
  await dialog.getByLabel('Style:').selectOption('stop');
  await dialog.getByLabel('Title:').fill('Invalid Region');
  await dialog.getByLabel('Error message:').fill('Choose North, South, or East.');

  // Run axe on open Data Validation dialog
  const axeResult = await page.evaluate(async () => {
    const win = window as unknown as { axe: { run: (ctx: unknown) => Promise<{ violations: { id: string; impact?: string }[] }> } };
    return win.axe.run(document.querySelector('.data-validation-dialog'));
  });
  expect(axeResult.violations).toEqual([]);

  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(dialog).toBeHidden();

  // Verify Input Message floating tooltip on selected cell B2
  const tooltip = page.locator('.validation-input-tooltip');
  await expect(tooltip).toBeVisible();
  await expect(tooltip).toContainText('Region');
  await expect(tooltip).toContainText('Pick a sales region');

  // Open in-cell dropdown via click and choose "South"
  await page.getByRole('button', { name: 'Open validation list' }).click();
  const listbox = page.getByRole('listbox', { name: 'Validation list options' });
  await expect(listbox).toBeVisible();
  await listbox.getByRole('option', { name: 'South' }).click();
  await expect(page.getByRole('gridcell', { name: 'B2, South' })).toBeAttached();

  // Open in-cell dropdown via Alt+Down and navigate with keyboard
  await page.getByRole('grid').focus();
  await page.keyboard.press('Alt+ArrowDown');
  await expect(listbox).toBeVisible();
  await page.keyboard.press('ArrowDown'); // East
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B2, East' })).toBeAttached();

  // Enter invalid value "West" -> triggers Stop alertdialog
  await page.getByRole('grid').focus();
  await page.keyboard.press('F2');
  const inlineEditor = page.locator('[data-cell-editor="inline"]');
  await inlineEditor.fill('West');
  await inlineEditor.press('Enter');

  const alertDialog = page.getByRole('alertdialog', { name: 'Invalid Region' });
  await expect(alertDialog).toBeVisible();
  await expect(alertDialog).toContainText('Choose North, South, or East.');
  await alertDialog.getByRole('button', { name: 'Retry' }).click();
  await expect(alertDialog).toBeHidden();
  await expect(inlineEditor).toBeVisible();

  // Re-submit invalid -> Cancel discards edit and preserves "East"
  await inlineEditor.press('Enter');
  await expect(alertDialog).toBeVisible();
  await alertDialog.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.getByRole('gridcell', { name: 'B2, East' })).toBeAttached();
});

test('supports Warning override, Circle Invalid Data, Clear Validation Circles, and dialog Clear All', async ({ page }) => {
  await page.goto(path);
  await go(page, 'C3');

  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Data Validation...' }).click();
  const dialog = page.getByRole('dialog', { name: 'Data Validation' });
  await dialog.getByLabel('Allow:').selectOption('whole');
  await dialog.getByLabel('Data:').selectOption('between');
  await dialog.getByLabel('Minimum:').fill('1');
  await dialog.getByLabel('Maximum:').fill('10');
  await dialog.getByRole('tab', { name: 'Error Alert' }).click();
  await dialog.getByLabel('Style:').selectOption('warning');
  await dialog.getByRole('button', { name: 'OK' }).click();

  // Type 99 and accept Warning via "Yes"
  await page.getByRole('grid').focus();
  await page.keyboard.type('99');
  await page.keyboard.press('Enter');

  const warningDialog = page.getByRole('alertdialog', { name: 'Warning' });
  await expect(warningDialog).toBeVisible();
  await expect(warningDialog).toContainText('Continue?');
  await warningDialog.getByRole('button', { name: 'Yes' }).click();
  await expect(page.getByRole('gridcell', { name: 'C3, 99' })).toBeAttached();

  // Circle Invalid Data draws red oval around C3
  const beforeCircles = await sampleRedPixelsInCell(page, 3, 3);
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Circle Invalid Data' }).click();
  await expect(page.getByRole('gridcell', { name: 'C3, 99' })).toHaveAttribute('aria-description', /Invalid data/);
  const withCircles = await sampleRedPixelsInCell(page, 3, 3);
  expect(withCircles).toBeGreaterThan(beforeCircles + 15);

  // Clear Validation Circles removes the red oval
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Clear Validation Circles' }).click();
  const afterClear = await sampleRedPixelsInCell(page, 3, 3);
  expect(afterClear).toBeLessThan(withCircles);

  // Dialog Clear All removes the rule
  await go(page, 'C3');
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Data Validation...' }).click();
  await dialog.getByRole('button', { name: 'Clear All' }).click();
  await dialog.getByRole('button', { name: 'OK' }).click();

  // Now 250 commits without any warning alert
  await page.getByRole('grid').focus();
  await page.keyboard.type('250');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'C3, 250' })).toBeAttached();
});

test('aligns dialog checkboxes without divider lines, blocks empty commit when Ignore blank is unchecked, and auto-formats =TODAY()', async ({ page }) => {
  await page.goto(path);
  await go(page, 'D2');

  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Data Validation...' }).click();
  const dialog = page.getByRole('dialog', { name: 'Data Validation' });
  await expect(dialog).toBeVisible();

  await dialog.getByLabel('Allow:').selectOption('textLength');
  await dialog.getByLabel('Data:').selectOption('between');
  await dialog.getByLabel('Minimum:').fill('1');
  await dialog.getByLabel('Maximum:').fill('5');

  const ignoreBlank = dialog.getByLabel('Ignore blank');
  await ignoreBlank.uncheck();

  // Check section header has no horizontal line (::after content is none) and checkboxes align inline left of text
  const layoutCheck = await dialog.evaluate(el => {
    const header = el.querySelector('.dv-section-header');
    const afterContent = header ? getComputedStyle(header, '::after').content : null;
    const labels = [...el.querySelectorAll('label.dv-checkbox')].map(label => {
      const input = label.querySelector('input[type="checkbox"]')!;
      const span = label.querySelector('span')!;
      const inRect = input.getBoundingClientRect();
      const spRect = span.getBoundingClientRect();
      return {
        display: getComputedStyle(label).display,
        horizontalLeft: inRect.right <= spRect.left + 1,
        vertOverlap: Math.abs((inRect.top + inRect.bottom) / 2 - (spRect.top + spRect.bottom) / 2) < 6,
      };
    });
    return { afterContent, labels };
  });
  expect(layoutCheck.afterContent).toBe('none');
  expect(layoutCheck.labels.length).toBeGreaterThanOrEqual(2);
  for (const item of layoutCheck.labels) {
    expect(['flex', 'inline-flex']).toContain(item.display);
    expect(item.horizontalLeft).toBe(true);
    expect(item.vertOverlap).toBe(true);
  }

  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(dialog).toBeHidden();

  // Circle Invalid Data must draw a red oval on empty D2 because Ignore blank is unchecked
  const beforeEmptyCircle = await sampleRedPixelsInCell(page, 4, 2);
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Circle Invalid Data' }).click();
  await expect(page.getByRole('gridcell', { name: 'D2, blank' })).toHaveAttribute('aria-description', /Invalid data/);
  const withEmptyCircle = await sampleRedPixelsInCell(page, 4, 2);
  expect(withEmptyCircle).toBeGreaterThan(beforeEmptyCircle + 15);
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Clear Validation Circles' }).click();
  const afterClearEmptyCircle = await sampleRedPixelsInCell(page, 4, 2);
  expect(afterClearEmptyCircle).toBeLessThan(withEmptyCircle);

  // F2 then Enter on empty cell D2 must trigger Stop alert because Ignore blank is unchecked
  await page.getByRole('grid').focus();
  await page.keyboard.press('F2');
  const inlineEditor = page.locator('[data-cell-editor="inline"]');
  await expect(inlineEditor).toBeVisible();
  await inlineEditor.press('Enter');

  const alertDialog = page.getByRole('alertdialog');
  await expect(alertDialog).toBeVisible();
  // Retry leaves the inline editor active and focused so typing works immediately
  await alertDialog.getByRole('button', { name: 'Retry' }).click();
  await expect(alertDialog).toBeHidden();
  await expect(inlineEditor).toBeFocused();
  await page.keyboard.type('hello');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'D2, hello' })).toBeAttached();

  // Trigger alert on empty D2 after clearing -> Cancel / close restores grid focus so direct typing works
  await go(page, 'D2');
  await page.getByRole('grid').focus();
  await page.keyboard.press('F2');
  await inlineEditor.fill('');
  await inlineEditor.press('Enter');
  await expect(alertDialog).toBeVisible();
  await alertDialog.getByRole('button', { name: 'Cancel' }).click();
  await expect(alertDialog).toBeHidden();
  await expect(page.getByRole('grid')).toBeFocused();
  await page.keyboard.type('ok');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'D2, ok' })).toBeAttached();

  // Entering =TODAY() into General cell D4 automatically formats as a date (not a 5-digit serial)
  await go(page, 'D4');
  await page.getByRole('grid').focus();
  await page.keyboard.type('=TODAY()');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('gridcell', { name: /^D4, \d{1,2}\/\d{1,2}\/\d{4}$/u })).toBeAttached();
});

test('keeps long data validation dropdown options un-squished and scrollable', async ({ page }) => {
  await page.goto(path);
  await expect(page.getByRole('grid')).toBeVisible();

  await go(page, 'B2');
  await openDataValidationMenu(page);
  await page.getByRole('menuitem', { name: 'Data Validation...' }).click();

  const dialog = page.getByRole('dialog', { name: 'Data Validation' });
  await dialog.getByLabel('Allow:').selectOption('list');
  const items = Array.from({ length: 20 }, (_, i) => `Customer ${i + 1}`);
  await dialog.getByLabel('Source:').fill(items.join(','));
  await dialog.getByRole('button', { name: 'OK' }).click();
  await expect(dialog).toBeHidden();

  await page.getByRole('button', { name: 'Open validation list' }).click();
  const listbox = page.getByRole('listbox', { name: 'Validation list options' });
  await expect(listbox).toBeVisible();

  const metrics = await listbox.evaluate(node => {
    const options = [...node.querySelectorAll('.validation-dropdown-option')];
    return {
      count: options.length,
      minHeight: Math.min(...options.map(o => o.getBoundingClientRect().height)),
      scrollHeight: node.scrollHeight,
      clientHeight: node.clientHeight,
    };
  });
  expect(metrics.count).toBe(20);
  expect(metrics.minHeight).toBeGreaterThanOrEqual(24);
  expect(metrics.scrollHeight).toBeGreaterThan(metrics.clientHeight);
});
