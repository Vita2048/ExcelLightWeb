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

async function pasteEvent(page: Page, text: string) {
  await page.getByRole('grid').evaluate((node, payload) => {
    const transfer = new DataTransfer();
    transfer.setData('text/plain', payload);
    const event = new ClipboardEvent('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: transfer });
    node.dispatchEvent(event);
  }, text);
}

async function copyEvent(page: Page) {
  await page.getByRole('grid').evaluate(node => {
    const transfer = new DataTransfer();
    const event = new ClipboardEvent('copy', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: transfer });
    node.dispatchEvent(event);
  });
}

async function copyActiveElement(page: Page) {
  await page.evaluate(() => {
    const transfer = new DataTransfer();
    const event = new ClipboardEvent('copy', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: transfer });
    (document.activeElement ?? document.body).dispatchEvent(event);
  });
}

test('Home Paste options and Paste Special show simple-text choices before copy, then apply Values & Number Formatting, Transpose, Values & Source Formatting, and Paste Link', async ({ page, browserName }) => {
  test.slow(browserName === 'webkit', 'WebKit ribbon and menu roundtrips are slower on CI');
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, '10\t20\n30\t=A1*2');
  // Format A1:B1 with Bold and Currency
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await page.getByRole('button', { name: 'Bold', exact: true }).click();
  await page.getByRole('button', { name: /^Number Format/u }).click();
  await page.getByRole('menuitem', { name: /^Currency\b/u }).click();

  // Before copying workbook cells, Paste options shows simple-text options only (Paste Options: Paste, Paste Values, Paste Special...)
  await go(page, 'C1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  const simpleGallery = page.getByRole('menu', { name: 'Paste options' });
  await expect(simpleGallery.locator('.paste-gallery-heading')).toHaveText(['Paste Options']);
  await expect(simpleGallery.getByRole('menuitem')).toHaveText(['Paste', 'Paste Values', 'Paste Special...']);
  await page.keyboard.press('Escape');

  // Without rich clipboard, Ctrl+Alt+V Paste Special offers only Unicode Text / Text
  await grid.press('Control+Alt+KeyV');
  const emptyPasteDialog = page.getByRole('dialog', { name: 'Paste Special' });
  await expect(emptyPasteDialog.getByRole('radio')).toHaveCount(2);
  await expect(emptyPasteDialog.getByRole('radio', { name: 'Unicode Text', exact: true })).toBeChecked();
  await expect(emptyPasteDialog.getByRole('radio', { name: 'Text', exact: true })).toBeVisible();
  await expect(emptyPasteDialog.getByRole('radio', { name: 'Formats', exact: true })).toHaveCount(0);
  await expect(emptyPasteDialog.getByRole('radio', { name: 'Column widths', exact: true })).toHaveCount(0);
  await expect(emptyPasteDialog.getByText('Operation', { exact: true })).toHaveCount(0);
  await expect(emptyPasteDialog.getByRole('checkbox')).toHaveCount(0);
  await expect(emptyPasteDialog.getByRole('button', { name: 'Paste Link', exact: true })).toHaveCount(0);
  await page.keyboard.press('Escape');
  await expect(emptyPasteDialog).toHaveCount(0);
  await expect(grid).toBeFocused();

  // Copy A1:B2 — shows green copy marquee
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowDown');
  await page.getByRole('button', { name: 'Copy', exact: true }).click();
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:B2');

  // Verify Excel-style Paste gallery sections and apply Values & Number Formatting at D1
  await go(page, 'D1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  const gallery = page.getByRole('menu', { name: 'Paste options' });
  await expect(gallery.locator('.paste-gallery-heading')).toHaveText(['Paste', 'Paste Values', 'Other Paste Options']);
  await gallery.getByRole('menuitem', { name: 'Values & Number Formatting', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:B2');
  await expect(cell(page, 'D1', '$10.00')).toBeAttached();
  await expect(cell(page, 'D2', '30')).toBeAttached();
  await expect(cell(page, 'E2', '20')).toBeAttached();
  await go(page, 'E2');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('20');

  // Verify grid focus allows immediate arrow navigation
  await grid.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('F2');

  // Transpose at G1 (A1:B2 -> 2x2)
  await go(page, 'G1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Transpose', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(cell(page, 'G1', '$10.00')).toBeAttached();
  await expect(cell(page, 'H1', '30')).toBeAttached();
  await expect(cell(page, 'G2', '$20.00')).toBeAttached();
  await expect(cell(page, 'H2', '20')).toBeAttached();

  // Values & Source Formatting at D5 and Paste Link at A8
  await go(page, 'D5');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Values & Source Formatting', exact: true }).click();
  await expect(cell(page, 'D5', '$10.00')).toBeAttached();
  await expect(cell(page, 'E6', '20')).toBeAttached();

  await go(page, 'A8');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Paste Link', exact: true }).click();
  await expect(cell(page, 'A8', '10')).toBeAttached();
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=A1');

  // Escape clears green copy marquee and disables Paste & Paste options
  await grid.press('Escape');
  await expect(grid).not.toHaveAttribute('data-copy-range');
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Paste options', exact: true })).toBeDisabled();
});

test('Home Paste options quick buttons apply Formatting, Keep Source Column Widths, and No Borders', async ({ page, browserName }) => {
  test.slow(browserName === 'webkit', 'WebKit ribbon and menu roundtrips are slower on CI');
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, '10\t20\n30\t=A1*2');
  // Format A1:B1 with Bold, Currency, and Outside Borders
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await page.getByRole('button', { name: 'Bold', exact: true }).click();
  await page.getByRole('button', { name: /^Number Format/u }).click();
  await page.getByRole('menuitem', { name: /^Currency\b/u }).click();
  await page.getByRole('button', { name: 'Borders menu', exact: true }).click();
  await page.getByRole('group', { name: 'Borders actions' }).getByRole('button', { name: 'Outside Borders', exact: true }).click();

  // Set Column A width to 160 via Home -> Cells -> Format -> Column Width…
  await go(page, 'A1');
  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Column Width…', exact: true }).click();
  const widthDialog = page.getByRole('dialog', { name: 'Column Width', exact: true });
  await widthDialog.getByRole('spinbutton').fill('160');
  await widthDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(widthDialog).toHaveCount(0);
  await expect(grid).toBeFocused();

  // Populate J1 = 75 before copying A1:B2
  await go(page, 'J1');
  await pasteEvent(page, '75');

  // Copy A1:B2
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowDown');
  await page.getByRole('button', { name: 'Copy', exact: true }).click();
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:B2');

  // 1. Formatting at J1 (keeps existing value 75 in J1, applies Currency format)
  await go(page, 'J1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Formatting', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(cell(page, 'J1', '$75.00')).toBeAttached();

  // 2. Keep Source Column Widths at L1
  await go(page, 'L1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Keep Source Column Widths', exact: true }).click();
  await expect(grid).toBeFocused();
  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Column Width…', exact: true }).click();
  await expect(widthDialog.getByRole('spinbutton')).toHaveValue('160');
  await widthDialog.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(grid).toBeFocused();

  // 3. No Borders at N1
  await go(page, 'N1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'No Borders', exact: true }).click();
  await expect(grid).toBeFocused();
  await expect(cell(page, 'N1', '$10.00')).toBeAttached();
});

test('Ctrl+Alt+V Paste Special dialog performs Values + Add + Skip blanks + Transpose and restores grid focus', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, '5\t\t15');
  // Prepare destination E1:E3 = 100, 200, 300 before copying A1:C1
  await go(page, 'E1');
  await pasteEvent(page, '100\n200\n300');
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowRight');
  await page.getByRole('button', { name: 'Copy', exact: true }).click();

  await go(page, 'E1');
  await grid.press('Control+Alt+KeyV');

  const dialog = page.getByRole('dialog', { name: 'Paste Special' });
  await expect(dialog).toBeVisible();
  await expect(dialog.locator('.dialog-actions button')).toHaveText(['Paste Link', 'OK', 'Cancel']);

  // Operation radios disable when Formats or Column widths is chosen
  await dialog.getByRole('radio', { name: 'Formats', exact: true }).check();
  await expect(dialog.getByRole('radio', { name: 'Add', exact: true })).toBeDisabled();
  await dialog.getByRole('radio', { name: 'Column widths', exact: true }).check();
  await expect(dialog.getByRole('checkbox', { name: 'Transpose', exact: true })).toBeDisabled();

  // Select Values + Add + Skip blanks + Transpose
  await dialog.getByRole('radio', { name: 'Values', exact: true }).check();
  await dialog.getByRole('radio', { name: 'Add', exact: true }).check();
  await dialog.getByRole('checkbox', { name: 'Skip blanks', exact: true }).check();
  await dialog.getByRole('checkbox', { name: 'Transpose', exact: true }).check();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(dialog).toHaveCount(0);
  await expect(grid).toBeFocused();
  await expect(cell(page, 'E1', '105')).toBeAttached();
  await expect(cell(page, 'E2', '200')).toBeAttached();
  await expect(cell(page, 'E3', '315')).toBeAttached();

  // Grid focus allows immediate arrow navigation & atomic Ctrl+Z Undo
  await grid.press('ArrowDown');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('E2');
  await grid.press('Control+z');
  await expect(cell(page, 'E1', '100')).toBeAttached();
  await expect(cell(page, 'E2', '200')).toBeAttached();
  await expect(cell(page, 'E3', '300')).toBeAttached();

  // Paste Link button inside Paste Special dialog creates =A1 formula
  await go(page, 'G1');
  await grid.press('Control+Alt+KeyV');
  await expect(dialog).toBeVisible();
  await dialog.getByRole('button', { name: 'Paste Link', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await expect(grid).toBeFocused();
  await expect(cell(page, 'G1', '5')).toBeAttached();
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=A1');
});

test('cell context menu Paste Special submenu opens Paste Special dialog and Cancel restores grid focus', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, '42');
  await go(page, 'A1');
  await page.getByRole('button', { name: 'Copy', exact: true }).click();

  await go(page, 'C3');
  await grid.press('Shift+F10');
  const contextMenu = page.getByRole('group', { name: 'Structure commands' });
  await expect(contextMenu).toBeVisible();
  await contextMenu.getByRole('button', { name: 'Paste Special', exact: true }).click();

  const submenu = page.getByRole('menu', { name: 'Paste Special' });
  await expect(submenu).toBeVisible();
  await submenu.getByRole('menuitem', { name: 'Paste Special...', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Paste Special' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await expect(grid).toBeFocused();
  await expect(cell(page, 'C3', 'blank')).toBeAttached();
});

test('Paste Formulas keeps formulas intact and stays synced with green copy marquee even when system clipboard write fails', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(navigator, 'clipboard', {
      value: {
        writeText: async () => { throw new DOMException('write denied', 'NotAllowedError'); },
        readText: async () => '999\tstale-external',
      },
    });
  });
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, '10\t=A1*2\t30');
  await go(page, 'A3');
  await pasteEvent(page, '5');
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowRight');
  await page.getByRole('button', { name: 'Copy', exact: true }).click();
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:C1');

  // Paste Formulas from Paste options gallery -> B3 must keep formula (=A3*2) and C3 keeps constant 30
  await go(page, 'A3');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Paste Formulas', exact: true }).click();
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:C1');
  await expect(cell(page, 'B3', '20')).toBeAttached();
  await expect(cell(page, 'C3', '30')).toBeAttached();
  await go(page, 'B3');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=A3*2');

  // Ctrl+Alt+V Paste Special -> Formulas preserves formula (=A5*2) and Paste Link works without in-workbook error
  await go(page, 'A5');
  await grid.press('Control+Alt+KeyV');
  const dialog = page.getByRole('dialog', { name: 'Paste Special' });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('radio', { name: 'Formulas', exact: true }).check();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await go(page, 'B5');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=A5*2');

  await go(page, 'A7');
  await grid.press('Control+Alt+KeyV');
  await dialog.getByRole('button', { name: 'Paste Link', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await go(page, 'B7');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=B1');
});

test('entering F2 edit mode or copying text clears green copy marquee and switches Paste Special to Unicode Text / Text', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  await pasteEvent(page, 'hello\tworld');
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await copyEvent(page);
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:B1');

  // Pressing F2 clears the green copy marquee immediately and disables Paste until text is copied
  await grid.press('F2');
  await expect(grid).not.toHaveAttribute('data-copy-range', /.+/);
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Paste options', exact: true })).toBeDisabled();

  // Copying selected text inside the inline editor re-enables Paste with text-only options and keeps the marquee cleared
  await page.locator('[data-cell-editor="inline"]').selectText();
  await copyActiveElement(page);
  await page.keyboard.press('Escape');
  await expect(grid).toBeFocused();
  await expect(grid).not.toHaveAttribute('data-copy-range', /.+/);
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeEnabled();
  await expect(page.getByRole('button', { name: 'Paste options', exact: true })).toBeEnabled();

  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  const simpleGallery = page.getByRole('menu', { name: 'Paste options' });
  await expect(simpleGallery.locator('.paste-gallery-heading')).toHaveText(['Paste Options']);
  await expect(simpleGallery.getByRole('menuitem')).toHaveText(['Paste', 'Paste Values', 'Paste Special...']);
  await page.keyboard.press('Escape');

  await grid.press('Control+Alt+KeyV');
  const dialog = page.getByRole('dialog', { name: 'Paste Special' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('radio')).toHaveCount(2);
  await expect(dialog.getByRole('radio', { name: 'Unicode Text', exact: true })).toBeChecked();
  await expect(dialog.getByRole('radio', { name: 'Text', exact: true })).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(dialog).toHaveCount(0);

  // Copying text in the Name box after copying a cell also clears the green copy marquee
  await go(page, 'A1');
  await copyEvent(page);
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:A1');
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.click();
  await nameBox.selectText();
  await copyActiveElement(page);
  await expect(grid).not.toHaveAttribute('data-copy-range', /.+/);
});

test('Escape or direct typing clears clipboard and disables Paste, image-only clipboard disables Paste, and chevron is centered', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');

  // Verify Paste options chevron is horizontally centered under the Paste icon
  const pasteBtnBox = (await page.getByRole('button', { name: 'Paste', exact: true }).boundingBox())!;
  const pasteOptsChevronBox = (await page.getByRole('button', { name: 'Paste options', exact: true }).locator('.ribbon-chevron').boundingBox())!;
  const btnCenter = pasteBtnBox.x + pasteBtnBox.width / 2;
  const chevronCenter = pasteOptsChevronBox.x + pasteOptsChevronBox.width / 2;
  expect(Math.abs(btnCenter - chevronCenter)).toBeLessThanOrEqual(2);

  await pasteEvent(page, 'alpha');
  await go(page, 'A1');
  await copyEvent(page);
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:A1');
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeEnabled();

  // Escape cancels copy and disables Paste & Paste options
  await grid.press('Escape');
  await expect(grid).not.toHaveAttribute('data-copy-range', /.+/);
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Paste options', exact: true })).toBeDisabled();

  // Copy again then start typing -> disables Paste & clears marquee
  await copyEvent(page);
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeEnabled();
  await go(page, 'B1');
  await grid.press('x');
  await expect(grid).not.toHaveAttribute('data-copy-range', /.+/);
  await expect(page.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await page.keyboard.press('Escape');

  // Image-only clipboard disables Paste and Paste options when permission is granted
  const imagePage = await page.context().newPage();
  await imagePage.addInitScript(() => {
    Object.defineProperty(navigator, 'permissions', {
      value: { query: async () => ({ state: 'granted' }) },
    });
    Object.defineProperty(navigator, 'clipboard', {
      value: {
        read: async () => [{ types: ['image/png'], getType: async () => new Blob() }],
        readText: async () => '',
        writeText: async () => {},
      },
    });
  });
  await imagePage.goto(path);
  await expect(imagePage.getByRole('button', { name: 'Paste', exact: true })).toBeDisabled();
  await expect(imagePage.getByRole('button', { name: 'Paste options', exact: true })).toBeDisabled();
  await imagePage.close();
});

test('selects and copies full and partial Dynamic Array spill ranges without errors', async ({ page }) => {
  await page.goto(path);
  const grid = await go(page, 'A1');
  const formulaBar = page.getByRole('textbox', { name: 'Formula bar' });
  await formulaBar.fill('=SEQUENCE(2,2)');
  await formulaBar.press('Enter');
  await expect(cell(page, 'A1', '1')).toBeAttached();
  await expect(cell(page, 'B1', '2')).toBeAttached();
  await expect(cell(page, 'A2', '3')).toBeAttached();
  await expect(cell(page, 'B2', '4')).toBeAttached();

  // Select full spill A1:B2 and copy -> green copy marquee appears, Paste Values copies scalar values to D1:E2
  await go(page, 'A1');
  await grid.press('Shift+ArrowRight');
  await grid.press('Shift+ArrowDown');
  await copyEvent(page);
  await expect(grid).toHaveAttribute('data-copy-range', 'A1:B2');
  await expect(page.getByRole('alert')).toHaveCount(0);

  await go(page, 'D1');
  await page.getByRole('button', { name: 'Paste options', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Paste Values', exact: true }).click();
  await expect(cell(page, 'D1', '1')).toBeAttached();
  await expect(cell(page, 'E1', '2')).toBeAttached();
  await expect(cell(page, 'D2', '3')).toBeAttached();
  await expect(cell(page, 'E2', '4')).toBeAttached();

  // Select partial spill B1:B2 (excluding anchor A1), copy, and Paste copies spilled scalar values to G1:G2
  await go(page, 'B1');
  await grid.press('Shift+ArrowDown');
  await copyEvent(page);
  await expect(grid).toHaveAttribute('data-copy-range', 'B1:B2');

  await go(page, 'G1');
  await page.getByRole('button', { name: 'Paste', exact: true }).click();
  await expect(cell(page, 'G1', '2')).toBeAttached();
  await expect(cell(page, 'G2', '4')).toBeAttached();
});

test('pastes desktop Excel HTML clipboard with formulas, formatting, merges, and atomic undo', async ({ page }) => {
  await page.goto(path);
  await go(page, 'A1');

  const html = `<html><head><style>
    td { color: black; font-size: 11pt; }
    .hdr { font-weight: 700; background: #1F4E79; color: #FFFFFF; }
    .num { mso-number-format: "#,##0.00"; }
  </style></head><body><!--StartFragment--><table>
    <col width="140"><col width="140">
    <tr><td class="hdr" colspan="2">Summary</td></tr>
    <tr><td x:num="10">10</td><td class="num" x:fmla="=A2*3" x:num="30">30.00</td></tr>
  </table><!--EndFragment--></body></html>`;

  await page.evaluate(({ htmlPayload, plainPayload }) => {
    const data = new DataTransfer();
    data.setData('text/html', htmlPayload);
    data.setData('text/plain', plainPayload);
    const grid = document.querySelector('[role="grid"]')!;
    const event = new ClipboardEvent('paste', { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: data });
    grid.dispatchEvent(event);
  }, { htmlPayload: html, plainPayload: 'Summary\t\n10\t30.00' });

  await expect(cell(page, 'A1', 'Summary')).toBeAttached();
  await expect(cell(page, 'A2', '10')).toBeAttached();
  await expect(cell(page, 'B2', '30.00')).toBeAttached();
  await go(page, 'B2');
  await expect(page.getByRole('textbox', { name: 'Formula bar' })).toHaveValue('=A2*3');

  // Atomic undo removes the entire pasted HTML block
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(cell(page, 'A1', 'Summary')).toHaveCount(0);
  await expect(cell(page, 'A2', '10')).toHaveCount(0);
});
