import { expect, test } from '@playwright/test';

const appPath = '/ExcelLightWeb/';

test.describe('Page Break Preview & Print Preview (Sprint 4.2)', () => {
  test('toggles Normal and Page Break Preview from View ribbon and status bar without polluting undo history or stealing focus', async ({ page }) => {
    await page.goto(appPath);
    const grid = page.getByRole('grid');
    await expect(grid).toBeVisible();

    const undoButton = page.locator('.quick-access').getByRole('button', { name: 'Undo' });
    await expect(undoButton).toBeDisabled();

    // Open View tab and switch to Page Break Preview
    await page.getByRole('tab', { name: 'View', exact: true }).click();
    const ribbonPbp = page.locator('.workbook-views-ribbon').getByRole('button', { name: /Page Break\s*Preview/i });
    const ribbonNormal = page.locator('.workbook-views-ribbon').getByRole('button', { name: 'Normal', exact: true });
    const statusPbp = page.locator('.status-view-controls').getByRole('button', { name: 'Page Break Preview', exact: true });
    const statusNormal = page.locator('.status-view-controls').getByRole('button', { name: 'Normal', exact: true });

    await expect(ribbonNormal).toHaveAttribute('aria-pressed', 'true');
    await expect(statusNormal).toHaveAttribute('aria-pressed', 'true');

    await ribbonPbp.click();
    await expect(ribbonPbp).toHaveAttribute('aria-pressed', 'true');
    await expect(statusPbp).toHaveAttribute('aria-pressed', 'true');
    await expect(grid).toBeFocused();
    await expect(undoButton).toBeDisabled();

    // Right-click context menu in Page Break Preview shows Excel's 5 page-break commands
    await page.keyboard.press('Shift+F10');
    const menu = page.locator('.structure-menu').first();
    await expect(menu).toBeVisible();
    await expect(menu.getByRole('button', { name: 'Insert Page Break', exact: true })).toBeVisible();
    await expect(menu.getByRole('button', { name: 'Reset All Page Breaks', exact: true })).toBeVisible();
    await expect(menu.getByRole('button', { name: 'Set Print Area', exact: true })).toBeVisible();
    await expect(menu.getByRole('button', { name: 'Reset Print Area', exact: true })).toBeVisible();
    await expect(menu.getByRole('button', { name: 'Page Setup...', exact: true })).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(grid).toBeFocused();

    // Arrow key still moves active cell caret
    await page.keyboard.press('ArrowRight');
    await expect(page.getByLabel('Name Box')).toHaveValue('B1');

    // Status bar switches to Page Layout view
    const ribbonPageLayout = page.locator('.workbook-views-ribbon').getByRole('button', { name: /Page\s*Layout/i });
    const statusPageLayout = page.locator('.status-view-controls').getByRole('button', { name: 'Page Layout', exact: true });
    await statusPageLayout.click();
    await expect(ribbonPageLayout).toHaveAttribute('aria-pressed', 'true');
    await expect(statusPageLayout).toHaveAttribute('aria-pressed', 'true');
    await expect(grid).toBeFocused();
    await expect(undoButton).toBeDisabled();

    // Verify Excel-style Page Layout View overlay, rulers, header/footer bands, and ghost pages
    const pageLayoutView = page.locator('.page-layout-view');
    await expect(pageLayoutView).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-ruler-h').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-ruler-v').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-sheet:not(.is-ghost)').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-sheet.is-ghost').first()).toBeVisible();
    await expect(pageLayoutView.getByRole('button', { name: 'Add header' }).first()).toBeVisible();
    await expect(pageLayoutView.getByRole('button', { name: 'Add footer' }).first()).toBeVisible();
    await expect(pageLayoutView.getByText('Click to add data').first()).toBeVisible();

    // Clicking "Add header" opens Page Setup directly on the Header/Footer tab
    await pageLayoutView.getByRole('button', { name: 'Add header' }).first().click();
    const pageSetup = page.getByRole('dialog', { name: 'Page Setup' });
    await expect(pageSetup).toBeVisible();
    await expect(pageSetup.getByRole('tab', { name: 'Header/Footer' })).toHaveAttribute('aria-selected', 'true');
    await page.keyboard.press('Escape');
    await expect(pageSetup).toHaveCount(0);
    await expect(grid).toBeFocused();

    // Status bar switches back to Normal
    await statusNormal.click();
    await expect(pageLayoutView).toHaveCount(0);
    await expect(ribbonNormal).toHaveAttribute('aria-pressed', 'true');
    await expect(statusNormal).toHaveAttribute('aria-pressed', 'true');
    await expect(grid).toBeFocused();
    await expect(undoButton).toBeDisabled();
  });

  test('opens Excel-style File → Print Backstage and Ctrl+P with Pages range, Copies/Collation, Show Margins, and print output', async ({ page }) => {
    await page.goto(appPath);
    const grid = page.getByRole('grid');
    await expect(grid).toBeVisible();

    // Enter data in A1 and far cell to force multiple pages
    await grid.focus();
    await page.keyboard.type('Header');
    await page.keyboard.press('Enter');
    await page.getByLabel('Name Box').fill('P60');
    await page.keyboard.press('Enter');
    await page.keyboard.type('Far');
    await page.keyboard.press('Enter');

    // Open via File -> Print (stays inside File Backstage)
    await page.getByRole('tab', { name: 'File', exact: true }).click();
    await page.getByRole('button', { name: 'Print', exact: true }).click();

    const backstage = page.getByRole('dialog', { name: 'Print' });
    await expect(backstage).toBeVisible();
    await expect(backstage.locator('.file-backstage-nav')).toBeVisible();
    await expect(backstage.getByRole('button', { name: 'Print', exact: true }).first()).toHaveAttribute('aria-current', 'page');

    const pageInput = backstage.getByLabel('Current page');
    const pageCountText = backstage.locator('.print-preview-page-count');
    const totalMatch = ((await pageCountText.textContent()) ?? '').match(/of (\d+)/);
    const initialTotal = Number(totalMatch?.[1] ?? '1');
    expect(initialTotal).toBeGreaterThan(1);
    await expect(pageInput).toHaveValue('1');

    // Navigate next and previous
    await backstage.getByRole('button', { name: 'Next page' }).click();
    await expect(pageInput).toHaveValue('2');
    await backstage.getByRole('button', { name: 'Previous page' }).click();
    await expect(pageInput).toHaveValue('1');

    // Toggle Show Margins & Zoom to Page
    const showMargins = backstage.getByRole('button', { name: 'Show Margins' });
    await expect(showMargins).toHaveAttribute('aria-pressed', 'false');
    await showMargins.click();
    await expect(showMargins).toHaveAttribute('aria-pressed', 'true');

    // Pages range: 1 to 1, Copies: 2 -> 2 printed pages
    await backstage.getByLabel('Pages from').fill('1');
    await backstage.getByLabel('Pages to').fill('1');
    await backstage.getByLabel('Copies').fill('2');

    // Stub window.print and click large Print button
    await page.evaluate(() => {
      (window as unknown as { __printCalls?: number }).__printCalls = 0;
      window.print = () => {
        (window as unknown as { __printCalls?: number }).__printCalls =
          ((window as unknown as { __printCalls?: number }).__printCalls ?? 0) + 1;
      };
    });
    await backstage.locator('.file-print-primary-btn').click();

    await expect.poll(() => page.evaluate(() => (window as unknown as { __printCalls?: number }).__printCalls ?? 0)).toBe(1);
    await expect(page.locator('.print-output-root .print-page-sheet')).toHaveCount(2);
    await expect(page.locator('#el-print-page-style')).toHaveCount(1);

    // Clear range and switch Scaling dropdown to Fit Sheet on One Page
    await backstage.getByLabel('Pages from').fill('');
    await backstage.getByLabel('Pages to').fill('');
    await backstage.getByRole('button', { name: 'Scaling' }).click();
    await backstage.getByRole('menuitem', { name: /Fit Sheet on One Page/ }).click();
    await expect(pageCountText).toHaveText('of 1');

    // Close Backstage with Back
    await backstage.locator('.file-back').click();
    await expect(backstage).toHaveCount(0);

    // Open directly to Print via Ctrl+P
    await page.keyboard.press('Control+p');
    await expect(page.getByRole('dialog', { name: 'Print' })).toBeVisible();
  });
});
