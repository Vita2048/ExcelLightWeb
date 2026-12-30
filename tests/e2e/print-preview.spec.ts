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
    await expect(page.locator('[data-testid="fill-handle"]')).toHaveCount(0);
    await expect(pageLayoutView.locator('[data-testid="page-layout-fill-handle"]')).toHaveCount(1);
    await expect(pageLayoutView.locator('.page-layout-ruler-h').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-ruler-v').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-sheet:not(.is-ghost)').first()).toBeVisible();
    await expect(pageLayoutView.locator('.page-layout-sheet.is-ghost').first()).toBeVisible();
    await expect(pageLayoutView.getByRole('button', { name: 'Add header' }).first()).toBeVisible();
    await expect(pageLayoutView.getByRole('button', { name: 'Add footer' }).first()).toBeVisible();
    await expect(pageLayoutView.getByText('Click to add data').first()).toBeVisible();

    // Clicking "Add header" opens inline 3-box editor and activates contextual Header & Footer ribbon tab
    await pageLayoutView.getByRole('button', { name: 'Add header' }).first().click();
    const hfTab = page.getByRole('tab', { name: 'Header & Footer', exact: true });
    await expect(hfTab).toBeVisible();
    await expect(hfTab).toHaveAttribute('aria-selected', 'true');

    const headerCenterInput = pageLayoutView.getByRole('textbox', { name: 'Header center' });
    await expect(headerCenterInput).toBeVisible();
    await expect(pageLayoutView.getByRole('textbox', { name: 'Header left' })).toBeVisible();
    await expect(pageLayoutView.getByRole('textbox', { name: 'Header right' })).toBeVisible();

    // Verify Excel's Header & Footer ribbon controls
    const hfPanel = page.getByRole('tabpanel', { name: 'Header & Footer' });
    await expect(hfPanel.getByRole('button', { name: 'Header', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Footer', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Page Number', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Number of Pages', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Current Date', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Current Time', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'File Path', exact: true })).toHaveCount(0);
    await expect(hfPanel.getByRole('button', { name: 'File Name', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Sheet Name', exact: true })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Go to Header', exact: true })).toBeDisabled();
    await expect(hfPanel.getByRole('button', { name: 'Go to Footer', exact: true })).toBeEnabled();
    await expect(hfPanel.getByLabel('Different First Page')).toBeVisible();
    await expect(hfPanel.getByLabel('Different Odd & Even Pages')).toBeVisible();
    await expect(hfPanel.getByLabel('Scale with Document')).toBeChecked();
    await expect(hfPanel.getByLabel('Align with Page Margins')).toBeChecked();

    // Header dropdown uses shared RibbonFlyout menu styling (.ribbon-flyout)
    await hfPanel.getByRole('button', { name: 'Header', exact: true }).click();
    const headerFlyout = page.locator('.ribbon-flyout[role="menu"]');
    await expect(headerFlyout).toBeVisible();
    await headerFlyout.getByRole('menuitem', { name: 'Sheet1', exact: true }).click();
    await expect(headerFlyout).toHaveCount(0);
    await expect(headerCenterInput).toHaveValue('&[Tab]');
    await headerCenterInput.fill('');

    // Insert Page Number token
    await hfPanel.getByRole('button', { name: 'Page Number', exact: true }).click();
    await expect(headerCenterInput).toHaveValue('&[Page]');

    // Switch to footer editor via Go to Footer
    await hfPanel.getByRole('button', { name: 'Go to Footer', exact: true }).click();
    await expect(pageLayoutView.getByRole('textbox', { name: 'Footer center' })).toBeVisible();
    await expect(hfPanel.getByRole('button', { name: 'Go to Footer', exact: true })).toBeDisabled();
    await expect(hfPanel.getByRole('button', { name: 'Go to Header', exact: true })).toBeEnabled();

    // Escape exits inline edit mode, hides contextual tab, and displays expanded page number "1"
    await page.keyboard.press('Escape');
    await expect(hfTab).toHaveCount(0);
    await expect(grid).toBeFocused();
    await expect(pageLayoutView.locator('.page-layout-hf-zone.is-header.has-content .page-layout-hf-center').first()).toHaveText('1');

    // Opening File Backstage while in Page Layout View stacks cleanly above PageLayoutView
    await page.getByRole('tab', { name: 'File', exact: true }).click();
    const fileBackstage = page.locator('.file-backstage');
    await expect(fileBackstage).toBeVisible();
    const stacking = await page.evaluate(() => {
      const bs = document.querySelector('.file-backstage');
      const plv = document.querySelector('.page-layout-view');
      return {
        bsZ: bs ? Number(getComputedStyle(bs).zIndex) || 0 : 0,
        plvZ: plv ? Number(getComputedStyle(plv).zIndex) || 0 : 0,
      };
    });
    expect(stacking.bsZ).toBeGreaterThan(stacking.plvZ);
    await fileBackstage.locator('.file-back').click();
    await expect(fileBackstage).toHaveCount(0);

    // Status bar switches back to Normal; Undo is enabled because the header edit mutated workbook state
    await page.getByRole('tab', { name: 'View', exact: true }).click();
    await statusNormal.click();
    await expect(pageLayoutView).toHaveCount(0);
    await expect(page.locator('[data-testid="fill-handle"]')).toHaveCount(1);
    await expect(ribbonNormal).toHaveAttribute('aria-pressed', 'true');
    await expect(statusNormal).toHaveAttribute('aria-pressed', 'true');
    await expect(grid).toBeFocused();
    await expect(undoButton).toBeEnabled();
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

    // Mouse wheel advances and rewinds pages over the print preview stage
    const stageBox = await backstage.locator('.file-print-preview-stage').boundingBox();
    expect(stageBox).not.toBeNull();
    await page.mouse.move(stageBox!.x + stageBox!.width / 2, stageBox!.y + stageBox!.height / 2);
    await page.mouse.wheel(0, 120);
    await expect(pageInput).toHaveValue('2');
    await page.mouse.wheel(0, -120);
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

  test('shares the single sheet-strip horizontal scrollbar in Page Layout View without a native horizontal scrollbar', async ({ page }) => {
    await page.goto(appPath);
    const grid = page.getByRole('grid');
    await expect(grid).toBeVisible();

    const statusNormal = page.locator('.status-view-controls').getByRole('button', { name: 'Normal', exact: true });
    const statusPageLayout = page.locator('.status-view-controls').getByRole('button', { name: 'Page Layout', exact: true });
    const hTrack = page.locator('.h-scrollbar-track');
    const scrollRightBtn = page.locator('.h-scrollbar').getByRole('button', { name: 'Scroll right' });
    const scrollLeftBtn = page.locator('.h-scrollbar').getByRole('button', { name: 'Scroll left' });

    await statusPageLayout.click();
    const pageLayoutView = page.locator('.page-layout-view');
    await expect(pageLayoutView).toBeVisible();
    await expect(grid).toBeFocused();

    // No native horizontal scrollbar on .page-layout-view
    const overflowMetrics = await pageLayoutView.evaluate(el => ({
      overflowX: getComputedStyle(el).overflowX,
      nativeHScrollbarHeight: (el as HTMLElement).offsetHeight - el.clientHeight,
    }));
    expect(overflowMetrics.overflowX).toBe('hidden');
    expect(overflowMetrics.nativeHScrollbarHeight).toBe(0);

    // Sheet-strip horizontal scrollbar reflects Page Layout width (page + ghost page)
    await expect.poll(async () => Number(await hTrack.getAttribute('aria-valuemax'))).toBeGreaterThan(0);
    await expect(hTrack).toHaveAttribute('aria-valuenow', '0');

    // Clicking "Scroll right" scrolls Page Layout View, not the hidden worksheet underneath
    await scrollRightBtn.click();
    await expect.poll(() => pageLayoutView.evaluate(el => el.scrollLeft)).toBeGreaterThan(0);
    const afterArrowScroll = await pageLayoutView.evaluate(el => {
      const ws = document.querySelector<HTMLElement>('.worksheet-scroll');
      const corner = document.querySelector<HTMLElement>('.page-layout-corner');
      return {
        pageScrollLeft: el.scrollLeft,
        worksheetScrollLeft: ws?.scrollLeft ?? -1,
        cornerLeftDelta: corner ? Math.abs(corner.getBoundingClientRect().left - el.getBoundingClientRect().left) : -1,
      };
    });
    expect(afterArrowScroll.worksheetScrollLeft).toBe(0);
    expect(afterArrowScroll.cornerLeftDelta).toBeLessThanOrEqual(8);
    await expect(hTrack).toHaveAttribute('aria-valuenow', String(Math.round(afterArrowScroll.pageScrollLeft)));
    await expect(grid).toBeFocused();

    // Horizontal wheel event scrolls Page Layout View and updates the sheet-strip scrollbar
    const beforeWheel = afterArrowScroll.pageScrollLeft;
    await pageLayoutView.evaluate(el => {
      el.dispatchEvent(new WheelEvent('wheel', { deltaX: 120, bubbles: true, cancelable: true }));
    });
    await expect.poll(() => pageLayoutView.evaluate(el => el.scrollLeft)).toBeGreaterThan(beforeWheel);
    const afterWheel = await pageLayoutView.evaluate(el => el.scrollLeft);
    await expect(hTrack).toHaveAttribute('aria-valuenow', String(Math.round(afterWheel)));

    // Scroll left works and switching back to Normal restores worksheet scrollbar state
    await scrollLeftBtn.click();
    await expect.poll(() => pageLayoutView.evaluate(el => el.scrollLeft)).toBeLessThan(afterWheel);

    await statusNormal.click();
    await expect(pageLayoutView).toHaveCount(0);
    await expect(hTrack).toHaveAttribute('aria-valuenow', '0');
    await expect(page.locator('.worksheet-scroll')).toHaveJSProperty('scrollLeft', 0);

    // Confirm Normal view horizontal scrollbar still scrolls the worksheet
    await scrollRightBtn.click();
    await expect.poll(() => page.locator('.worksheet-scroll').evaluate(el => el.scrollLeft)).toBeGreaterThan(0);
  });

  test('supports dragging the Fill Handle on the active cell caret in Page Layout View', async ({ page }) => {
    await page.goto(appPath);
    const grid = page.getByRole('grid');
    await expect(grid).toBeVisible();

    // Seed A1=1 and A2=2 so dragging creates a series
    const nameBox = page.getByLabel('Name Box');
    const formulaBar = page.getByRole('textbox', { name: 'Formula bar' });
    await nameBox.fill('A1');
    await nameBox.press('Enter');
    await formulaBar.fill('1');
    await formulaBar.press('Enter');
    await nameBox.fill('A2');
    await nameBox.press('Enter');
    await formulaBar.fill('2');
    await formulaBar.press('Enter');
    await nameBox.fill('A1');
    await nameBox.press('Enter');
    await page.keyboard.press('Shift+ArrowDown');

    await page.locator('.status-view-controls').getByRole('button', { name: 'Page Layout', exact: true }).click();
    const pageLayoutView = page.locator('.page-layout-view');
    await expect(pageLayoutView).toBeVisible();
    await expect(page.locator('[data-testid="fill-handle"]')).toHaveCount(0);

    const handle = pageLayoutView.locator('[data-testid="page-layout-fill-handle"]');
    await expect(handle).toBeVisible();
    const box = await handle.boundingBox();
    if (!box) throw new Error('Page Layout fill handle has no bounding box');
    const startX = box.x + box.width / 2;
    const startY = box.y + box.height / 2;

    await page.mouse.move(startX, startY);
    await page.mouse.down();
    await page.mouse.move(startX, startY + 50, { steps: 6 });
    await page.mouse.up();

    await expect(page.getByRole('gridcell', { name: 'A3, 3' })).toBeAttached();
    await expect(page.getByRole('gridcell', { name: 'A4, 4' })).toBeAttached();
  });

  test('picks whole rows/columns with header arrow cursors for repeat print titles', async ({ page }) => {
    await page.goto(appPath);
    const grid = page.getByRole('grid');
    await expect(grid).toBeVisible();

    await page.getByRole('tab', { name: 'Page Layout', exact: true }).click();
    await page.locator('.page-layout-group-dialog-btn, button[aria-label="Page Setup"]').first().click();
    const dialog = page.getByRole('dialog', { name: 'Page Setup' });
    await expect(dialog).toBeVisible();
    await dialog.getByRole('tab', { name: 'Sheet' }).click();

    // Pick Rows to repeat at top -> whole-row selection ($2:$3)
    await dialog.getByRole('button', { name: 'Pick rows to repeat at top' }).click();
    const gridBox = await grid.boundingBox();
    if (!gridBox) throw new Error('Grid has no bounding box');
    // Hover over cell area (B2) and verify row-select cursor is active
    await page.mouse.move(gridBox.x + 180, gridBox.y + 66);
    const rowCursor = await grid.evaluate(el => getComputedStyle(el).cursor);
    expect(rowCursor).toContain('url(');
    await page.mouse.down();
    await page.mouse.move(gridBox.x + 180, gridBox.y + 92);
    await page.mouse.up();
    await page.keyboard.press('Enter');
    await expect(dialog.getByRole('textbox', { name: 'Rows to repeat at top' })).toHaveValue(/^\$\d+:\$\d+$/);

    // Pick Columns to repeat at left -> whole-column selection ($B:$C)
    await dialog.getByRole('button', { name: 'Pick columns to repeat at left' }).click();
    await page.mouse.move(gridBox.x + 180, gridBox.y + 66);
    const colCursor = await grid.evaluate(el => getComputedStyle(el).cursor);
    expect(colCursor).toContain('url(');
    await page.mouse.down();
    await page.mouse.move(gridBox.x + 280, gridBox.y + 66);
    await page.mouse.up();
    await page.keyboard.press('Enter');
    await expect(dialog.getByRole('textbox', { name: 'Columns to repeat at left' })).toHaveValue(/^\$[A-Z]+:\$[A-Z]+$/);

    await dialog.getByRole('button', { name: 'Cancel' }).click();
  });
});
