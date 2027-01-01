import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import { writeProbeParts } from '../../src/persistence/bounded-zip';

const appPath = '/ExcelLightWeb/';
const xlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const encodeXml = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));

async function hyperlinkXlsxBuffer(): Promise<Buffer> {
  const parts = new Map<string, Uint8Array<ArrayBuffer>>([
    ['[Content_Types].xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    )],
    ['xl/_rels/workbook.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    )],
    ['xl/workbook.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Links" sheetId="1" r:id="rId1"/></sheets></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>ImportedLink</t></is></c></row></sheetData>' +
      '<hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="From XLSX"/></hyperlinks>' +
      '</worksheet>',
    )],
    ['xl/worksheets/_rels/sheet1.xml.rels', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://imported.example.com" TargetMode="External"/>' +
      '</Relationships>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  return Buffer.from(await blob.arrayBuffer());
}
test.describe.configure({ timeout: 60_000 });

async function go(page: Page, address: string) {
  const name = page.getByRole('textbox', { name: 'Name box' });
  await name.fill(address);
  await name.press('Enter');
}

async function cellCenter(page: Page, row: number, col: number, colWidth = 96, rowHeight = 26) {
  const grid = page.getByRole('grid');
  const header = Number(await grid.getAttribute('data-row-header'));
  const box = (await grid.boundingBox())!;
  return {
    x: box.x + header + (col - 0.5) * colWidth,
    y: box.y + 24 + (row - 0.5) * rowHeight,
  };
}

async function disableFileSystemPickers(page: Page) {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
}

test('creates, hovers, activates, edits, removes, and undoes web hyperlinks via Ctrl+K and Insert → Links → Link', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  // Open Insert → Links → Link on A1
  await go(page, 'A1');
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Link', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await expect(dialog).toBeVisible();

  // Verify ONLY the 3 Link-to items exist
  const linkToTabs = dialog.locator('.hyperlink-link-to [role="tab"]');
  await expect(linkToTabs).toHaveCount(3);
  await expect(linkToTabs).toHaveText([
    'Existing File or Web Page',
    'Place in This Document',
    'E-mail Address',
  ]);
  await expect(dialog.getByText('Create New Document')).toHaveCount(0);

  // Fill display text, web address, and ScreenTip
  await dialog.getByLabel('Text to display:').fill('Open Example');
  await dialog.getByLabel('Address:').fill('https://example.com/guide');
  await dialog.getByRole('button', { name: 'ScreenTip...' }).click();

  const tipDialog = page.getByRole('dialog', { name: 'Set Hyperlink ScreenTip' });
  await expect(tipDialog).toBeVisible();
  await tipDialog.getByLabel('ScreenTip text:').fill('Guide Page');
  await tipDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(tipDialog).toHaveCount(0);

  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toHaveCount(0);
  await expect(grid).toBeFocused();

  // Hovering A1 displays the ScreenTip tooltip without the generic click hint
  const a1 = await cellCenter(page, 1, 1);
  await page.mouse.move(a1.x, a1.y);
  const tooltip = page.getByRole('tooltip');
  await expect(tooltip).toBeVisible();
  await expect(tooltip).toContainText('Guide Page');
  await expect(tooltip).not.toContainText('Click once to follow');

  // Short click activates external confirmation dialog
  await page.mouse.click(a1.x, a1.y);
  const openDialog = page.getByRole('dialog', { name: 'Open Hyperlink' });
  await expect(openDialog).toBeVisible();
  await expect(openDialog).toContainText('https://example.com/guide');
  await openDialog.getByRole('button', { name: 'Cancel', exact: true }).click();
  await expect(openDialog).toHaveCount(0);
  await expect(grid).toBeFocused();

  // Ctrl+K opens Edit Hyperlink with Remove Link button
  await page.keyboard.press('Control+k');
  const editDialog = page.getByRole('dialog', { name: 'Edit Hyperlink' });
  await expect(editDialog).toBeVisible();
  await expect(editDialog.getByLabel('Address:')).toHaveValue('https://example.com/guide');
  await editDialog.getByRole('button', { name: 'Remove Link', exact: true }).click();
  await expect(editDialog).toHaveCount(0);

  // Move away & back: tooltip should be gone after Remove Link
  await page.mouse.move(a1.x + 200, a1.y + 80);
  await page.mouse.move(a1.x, a1.y);
  await expect(page.getByRole('tooltip')).toHaveCount(0);

  // Undo restores the hyperlink
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await page.mouse.move(a1.x + 200, a1.y + 80);
  await page.mouse.move(a1.x, a1.y);
  await expect(page.getByRole('tooltip')).toContainText('Guide Page');

  // Cell with default display text updates its cell value when the hyperlink target is edited
  await go(page, 'D1');
  await page.keyboard.press('Control+k');
  const d1Create = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await d1Create.getByLabel('Address:').fill('https://old.example.com');
  await expect(d1Create.getByLabel('Text to display:')).toHaveValue('https://old.example.com');
  await d1Create.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'D1, https://old.example.com' })).toBeAttached();

  await page.keyboard.press('Control+k');
  const d1Edit = page.getByRole('dialog', { name: 'Edit Hyperlink' });
  await d1Edit.getByLabel('Address:').fill('https://new.example.com');
  await expect(d1Edit.getByLabel('Text to display:')).toHaveValue('https://new.example.com');
  await d1Edit.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'D1, https://new.example.com' })).toBeAttached();

  // Cell with custom display text keeps its custom cell value when the link target is edited
  await go(page, 'E1');
  await page.keyboard.press('Control+k');
  const e1Create = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await e1Create.getByLabel('Text to display:').fill('Custom Label');
  await e1Create.getByLabel('Address:').fill('https://first.example.com');
  await e1Create.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'E1, Custom Label' })).toBeAttached();

  await page.keyboard.press('Control+k');
  const e1Edit = page.getByRole('dialog', { name: 'Edit Hyperlink' });
  await e1Edit.getByLabel('Address:').fill('https://second.example.com');
  await expect(e1Edit.getByLabel('Text to display:')).toHaveValue('Custom Label');
  await e1Edit.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(page.getByRole('gridcell', { name: 'E1, Custom Label' })).toBeAttached();
});

test('supports Place in This Document tree (sheet + cell reference and Defined Names) and E-mail Address with context menu', async ({ page }) => {
  await page.goto(appPath);
  const grid = page.getByRole('grid');
  await expect(grid).toBeVisible();

  // Add Sheet2 and define a named range TargetRange on Sheet2!C4
  const worksheets = page.getByRole('navigation', { name: 'Worksheets' });
  const newSheetBtn = worksheets.getByRole('button', { name: 'New sheet', exact: true });
  await expect(newSheetBtn).toBeEnabled();
  await newSheetBtn.click();
  const sheet2Tab = worksheets.getByRole('button', { name: 'Sheet2', exact: true });
  const sheet1Tab = worksheets.getByRole('button', { name: 'Sheet1', exact: true });
  await expect(sheet2Tab).toBeVisible();

  await go(page, 'C4');
  await page.getByRole('tab', { name: 'Formulas', exact: true }).click();
  await page.getByRole('button', { name: 'Define Name', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Define Name...' }).click();
  const defDialog = page.getByRole('dialog', { name: 'New Name' });
  await defDialog.getByRole('textbox', { name: 'Name', exact: true }).fill('TargetRange');
  await defDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(defDialog).toHaveCount(0);

  // Switch back to Sheet1
  await sheet1Tab.click();

  // Right-click B2 -> Link... -> Place in This Document -> Sheet2!D8
  const b2 = await cellCenter(page, 2, 2);
  await page.mouse.click(b2.x, b2.y, { button: 'right' });
  const menu = page.getByRole('group', { name: 'Structure commands' });
  await menu.getByRole('button', { name: 'Link...', exact: true }).click();

  const dialog = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await dialog.getByRole('tab', { name: 'Place in This Document' }).click();
  await expect(dialog.getByLabel('Type the cell reference:')).toHaveValue('A1');
  await expect(dialog.getByRole('tree', { name: 'Or select a place in this document' })).toBeVisible();
  await dialog.getByLabel('Type the cell reference:').fill('D8');
  await dialog.getByRole('treeitem', { name: 'Sheet2', exact: true }).click();
  await dialog.getByLabel('Text to display:').fill('Go Sheet2');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  // Click B2 to jump to Sheet2!D8
  await page.mouse.click(b2.x, b2.y);
  await expect(sheet2Tab).toHaveAttribute('aria-current', 'true');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('D8');

  // Switch to Sheet1, link B3 to Defined Name TargetRange, and click to jump to Sheet2!C4
  await sheet1Tab.click();
  await go(page, 'B3');
  await page.keyboard.press('Control+k');
  const dlg2 = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await dlg2.getByRole('tab', { name: 'Place in This Document' }).click();
  await dlg2.getByRole('treeitem', { name: 'TargetRange', exact: true }).click();
  await expect(dlg2.getByLabel('Type the cell reference:')).toBeDisabled();
  await dlg2.getByRole('button', { name: 'OK', exact: true }).click();

  const b3 = await cellCenter(page, 3, 2);
  await page.mouse.click(b3.x, b3.y);
  await expect(sheet2Tab).toHaveAttribute('aria-current', 'true');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('TargetRange');
  await expect(grid).toHaveAttribute('aria-activedescendant', /-C4$/);

  // Switch to Sheet1 and create E-mail Address link on C2
  await sheet1Tab.click();
  await go(page, 'C2');
  await page.keyboard.press('Control+k');
  const emailDialog = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await emailDialog.getByRole('tab', { name: 'E-mail Address' }).click();
  await emailDialog.getByLabel('E-mail address:').fill('sales@example.com');
  await emailDialog.getByLabel('Subject:').fill('Quote Request');
  await emailDialog.getByLabel('Text to display:').fill('Email Sales');
  await emailDialog.getByRole('button', { name: 'OK', exact: true }).click();

  // Right-click C2 shows Edit Hyperlink..., Open Hyperlink, Remove Hyperlink
  const c2 = await cellCenter(page, 2, 3);
  await page.mouse.click(c2.x, c2.y, { button: 'right' });
  await expect(menu.getByRole('button', { name: 'Edit Hyperlink...', exact: true })).toBeVisible();
  await expect(menu.getByRole('button', { name: 'Open Hyperlink', exact: true })).toBeVisible();
  await expect(menu.getByRole('button', { name: 'Remove Hyperlink', exact: true })).toBeVisible();

  await menu.getByRole('button', { name: 'Open Hyperlink', exact: true }).click();
  const openEmailDialog = page.getByRole('dialog', { name: 'Open Hyperlink' });
  await expect(openEmailDialog).toContainText('mailto:sales@example.com?subject=Quote%20Request');
  await openEmailDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Home → Clear → Clear Contents preserves hyperlink; Clear Hyperlinks removes it
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear Contents' }).click();
  await page.mouse.move(c2.x, c2.y);
  await expect(page.getByRole('tooltip')).toContainText('mailto:sales@example.com');
  await expect(page.getByRole('tooltip')).toContainText('Click once to follow');

  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear Hyperlinks' }).click();
  await page.mouse.move(c2.x + 180, c2.y + 80);
  await page.mouse.move(c2.x, c2.y);
  await expect(page.getByRole('tooltip')).toHaveCount(0);
  await expect(grid).toBeVisible();
});

test('imports, exports, and re-imports XLSX hyperlinks without loss warnings', async ({ page }) => {
  await disableFileSystemPickers(page);
  await page.goto(appPath);

  // Import minimal XLSX containing an external hyperlink on A1
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  const backstage = page.getByRole('dialog', { name: 'File Home' });
  const initialChooserPromise = page.waitForEvent('filechooser');
  await backstage.getByRole('button', { name: 'Open', exact: true }).click();
  await (await initialChooserPromise).setFiles({
    name: 'links.xlsx',
    mimeType: xlsxMime,
    buffer: await hyperlinkXlsxBuffer(),
  });
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(backstage).toHaveCount(0);
  await expect(page.locator('.open-progress-backdrop')).toHaveCount(0);

  const a1 = await cellCenter(page, 1, 1, 64, 20);
  await page.mouse.move(a1.x, a1.y);
  await expect(page.getByRole('tooltip')).toContainText('From XLSX');

  // Add a second hyperlink on B1 via Ctrl+K
  await go(page, 'B1');
  await page.keyboard.press('Control+k');
  const dialog = page.getByRole('dialog', { name: 'Insert Hyperlink' });
  await dialog.getByLabel('Text to display:').fill('RoundTrip');
  await dialog.getByLabel('Address:').fill('https://example.org/roundtrip');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();

  // Export XLSX via File -> Export
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await backstage.getByRole('button', { name: 'Export', exact: true }).click();
  await backstage.getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();

  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await expect(exportReport).not.toContainText('hyperlinks');
  const downloadPromise = page.waitForEvent('download');
  await exportReport.getByRole('button', { name: 'Continue', exact: true }).click();
  const download = await downloadPromise;
  const exportedPath = await download.path();
  expect(exportedPath).toBeTruthy();

  // Close current workbook without saving and re-open exported XLSX (File backstage stays open after Close)
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  await backstage.getByRole('button', { name: 'Close', exact: true }).click();
  await page.getByRole('dialog', { name: /^Save changes to / }).getByRole('button', { name: "Don't Save", exact: true }).click();

  const chooserPromise = page.waitForEvent('filechooser');
  await backstage.getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooserPromise).setFiles({
    name: 'links-exported.xlsx',
    mimeType: xlsxMime,
    buffer: readFileSync(exportedPath!),
  });

  // Clean import without loss warnings opens directly without showing XLSX import report
  await expect(page.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
  await expect(backstage).toHaveCount(0);
  await expect(page.locator('.open-progress-backdrop')).toHaveCount(0);

  const reimportedA1 = await cellCenter(page, 1, 1, 64, 20);
  await page.mouse.move(reimportedA1.x, reimportedA1.y);
  await expect(page.getByRole('tooltip')).toContainText('From XLSX');

  const b1 = await cellCenter(page, 1, 2, 64, 20);
  await page.mouse.move(b1.x, b1.y);
  await expect(page.getByRole('tooltip')).toContainText('https://example.org/roundtrip');
});
