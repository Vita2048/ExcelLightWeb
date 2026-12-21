import { expect, test } from '@playwright/test';

const path = '/ExcelLightWeb/';

test('protects sheet with password, blocks locked edits, hides formula bar, and unprotects', async ({ page }) => {
  await page.goto(path);
  const grid = page.getByRole('grid');
  const bar = page.getByRole('textbox', { name: 'Formula bar' });

  // Put a formula in A1 and mark A1 as Locked + Hidden via Format Cells -> Protection
  await bar.fill('=2+3');
  await bar.press('Enter');
  await grid.press('ArrowUp');
  await grid.press('Control+1');
  const formatDialog = page.getByRole('dialog', { name: 'Format Cells' });
  await formatDialog.getByRole('tab', { name: 'Protection', exact: true }).click();
  await formatDialog.getByLabel('Hidden').check();
  await formatDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(formatDialog).toBeHidden();

  // Move to B1 and unlock it
  await grid.press('ArrowRight');
  await grid.press('Control+1');
  await formatDialog.getByRole('tab', { name: 'Protection', exact: true }).click();
  await formatDialog.getByLabel('Locked').uncheck();
  await formatDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(formatDialog).toBeHidden();

  // Open Review -> Protect -> Protect Sheet
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Protect Sheet', exact: true }).click();
  const protectDialog = page.getByRole('dialog', { name: 'Protect Sheet' });
  await expect(protectDialog).toBeVisible();
  await expect(protectDialog.getByLabel('Select locked cells')).toBeChecked();
  await expect(protectDialog.getByLabel('Select unlocked cells')).toBeChecked();
  await expect(protectDialog.getByLabel('Format cells')).not.toBeChecked();
  await expect(protectDialog.getByLabel('Edit scenarios')).toHaveCount(0);
  await protectDialog.getByLabel('Password to unprotect sheet:').fill('pw123');
  await protectDialog.getByRole('button', { name: 'OK', exact: true }).click();

  // Confirm Password step focuses the reenter input automatically
  const confirmDialog = page.getByRole('dialog', { name: 'Confirm Password' });
  const confirmInput = confirmDialog.getByLabel('Reenter password to proceed:');
  await expect(confirmInput).toBeFocused();
  await confirmInput.fill('pw123');
  await confirmDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(confirmDialog).toBeHidden();

  // Ribbon toggles to Unprotect Sheet
  await expect(page.getByRole('button', { name: 'Unprotect Sheet', exact: true })).toBeVisible();

  // Editing unlocked B1 succeeds
  await bar.fill('Allowed');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B1, Allowed', exact: true })).toBeAttached();

  // Navigating to locked+hidden A1 masks the formula bar and blocks editing
  await grid.press('ArrowUp');
  await grid.press('ArrowLeft');
  await expect(bar).toHaveValue('');
  await grid.press('F2');
  await expect(page.getByText(/protected sheet/i)).toBeVisible();

  // Unprotect Sheet rejects wrong password then accepts correct password
  await page.getByRole('button', { name: 'Unprotect Sheet', exact: true }).click();
  const unprotectDialog = page.getByRole('dialog', { name: 'Unprotect Sheet' });
  await unprotectDialog.getByLabel('Password:').fill('wrong');
  await unprotectDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(unprotectDialog.getByRole('alert')).toContainText(/not correct/i);
  await unprotectDialog.getByLabel('Password:').fill('pw123');
  await unprotectDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(unprotectDialog).toBeHidden();
  await expect(page.getByRole('button', { name: 'Protect Sheet', exact: true })).toBeVisible();

  // Formula bar now reveals the formula again
  await expect(bar).toHaveValue('=2+3');
});

test('protects workbook structure, disables New sheet, and unprotects', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Protect Workbook', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Protect Structure and Windows' });
  await expect(dialog.getByRole('checkbox', { name: 'Structure', exact: true })).toBeChecked();
  await expect(dialog.getByRole('checkbox', { name: 'Windows', exact: true })).toBeDisabled();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();

  await expect(page.getByRole('button', { name: 'Unprotect Workbook', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'New sheet', exact: true })).toBeDisabled();

  // No password set -> immediately unprotects
  await page.getByRole('button', { name: 'Unprotect Workbook', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Protect Workbook', exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'New sheet', exact: true })).toBeEnabled();

  // With password set -> Confirm Password input receives focus automatically
  await page.getByRole('button', { name: 'Protect Workbook', exact: true }).click();
  await dialog.getByLabel('Password (optional):').fill('wbpw');
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  const confirmDialog = page.getByRole('dialog', { name: 'Confirm Password' });
  await expect(confirmDialog.getByLabel('Reenter password to proceed:')).toBeFocused();
  await confirmDialog.getByRole('button', { name: 'Cancel', exact: true }).click();
});

test('opens the worksheet context menu on right-click in Page Layout view', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'View', exact: true }).click();
  await page.getByRole('button', { name: 'Page Layout', exact: true }).first().click();
  const paper = page.locator('.page-layout-sheet').first();
  await expect(paper).toBeVisible();
  const box = (await paper.boundingBox())!;
  await page.mouse.click(box.x + box.width * 0.4, box.y + box.height * 0.3, { button: 'right' });
  await expect(page.getByRole('group', { name: 'Structure commands' }).getByRole('button', { name: 'Format Cells…' })).toBeVisible();
});

test('disables disallowed ribbon tabs on protected sheet while keeping Page Layout enabled', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Protect Sheet', exact: true }).click();
  const dialog = page.getByRole('dialog', { name: 'Protect Sheet' });
  await dialog.getByLabel('Select locked cells').uncheck();
  await dialog.getByLabel('Select unlocked cells').uncheck();
  await dialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(dialog).toBeHidden();

  // Insert controls are disabled
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Table', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Link', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Text Box', exact: true })).toBeDisabled();

  // Home Font formatting is disabled
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Bold', exact: true })).toBeDisabled();

  // Data Tools and Filter toggle are disabled
  await page.getByRole('tab', { name: 'Data', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Filter', exact: true })).toBeDisabled();
  await expect(page.getByRole('button', { name: 'Flash Fill', exact: true })).toBeDisabled();

  // Page Layout stays enabled
  await page.getByRole('tab', { name: 'Page Layout', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Orientation', exact: true })).toBeEnabled();
});

test('shows ghost formula on spill child in Formula Bar and produces #SPILL! when edited', async ({ page }) => {
  await page.goto(path);
  const grid = page.getByRole('grid');
  const bar = page.getByRole('textbox', { name: 'Formula bar' });

  await bar.fill('=SEQUENCE(2,2)');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'A1, 1', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'B2, 4', exact: true })).toBeAttached();

  // Select spill child B2 -> Formula bar displays anchor's formula in muted style
  await grid.press('ArrowRight');
  await expect(bar).toHaveValue('=SEQUENCE(2,2)');
  await expect(bar).toHaveClass(/is-ghost-formula/);

  // Editing B2 writes 1 and causes A1 to report #SPILL!
  await bar.fill('1');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B2, 1', exact: true })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: /A1, #SPILL!/ })).toBeAttached();
});

test('configures Allow Edit Ranges, edits open range, unlocks password range on protected sheet', async ({ page }) => {
  await page.goto(path);
  const grid = page.getByRole('grid');
  const bar = page.getByRole('textbox', { name: 'Formula bar' });

  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Allow Edit Ranges', exact: true }).click();

  const rangesDialog = page.getByRole('dialog', { name: 'Allow Users to Edit Ranges' });
  await expect(rangesDialog).toBeVisible();

  // Add passwordless range A1:A2
  await rangesDialog.getByRole('button', { name: 'New…', exact: true }).click();
  const newDialog = page.getByRole('dialog', { name: 'New Range' });
  await newDialog.getByLabel('Title:').fill('OpenRange');
  await newDialog.getByLabel('Refers to cells:').fill('A1:A2');
  await newDialog.getByRole('button', { name: 'OK', exact: true }).click();

  // Add password-protected range B1:B2
  await rangesDialog.getByRole('button', { name: 'New…', exact: true }).click();
  await newDialog.getByLabel('Title:').fill('SecretRange');
  await newDialog.getByLabel('Refers to cells:').fill('B1:B2');
  await newDialog.getByLabel('Range password:').fill('rp123');
  await newDialog.getByRole('button', { name: 'OK', exact: true }).click();
  const confirmRange = page.getByRole('dialog', { name: 'Confirm Password' });
  await expect(confirmRange.getByLabel('Reenter password to proceed:')).toBeFocused();
  await confirmRange.getByLabel('Reenter password to proceed:').fill('rp123');
  await confirmRange.getByRole('button', { name: 'OK', exact: true }).click();

  await expect(rangesDialog.getByRole('option', { name: /OpenRange/ })).toBeVisible();
  await expect(rangesDialog.getByRole('option', { name: /SecretRange/ })).toBeVisible();

  // Hand off to Protect Sheet directly from Allow Edit Ranges dialog
  await rangesDialog.getByRole('button', { name: 'Protect Sheet…', exact: true }).click();
  const protectDialog = page.getByRole('dialog', { name: 'Protect Sheet' });
  await expect(protectDialog).toBeVisible();
  await protectDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(protectDialog).toBeHidden();

  // Allow Edit Ranges ribbon button is disabled while sheet is protected
  await expect(page.getByRole('button', { name: 'Allow Edit Ranges', exact: true })).toBeDisabled();

  // Editing passwordless A1 succeeds immediately
  await bar.fill('OpenOk');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'A1, OpenOk', exact: true })).toBeAttached();

  // Move to B1 (password-protected range) and press F2 -> Unlock Range dialog
  await grid.press('ArrowUp');
  await grid.press('ArrowRight');
  await grid.press('F2');
  const unlockDialog = page.getByRole('dialog', { name: 'Unlock Range' });
  await expect(unlockDialog).toBeVisible();
  await unlockDialog.getByLabel(/SecretRange/).fill('wrong');
  await unlockDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(unlockDialog.getByRole('alert')).toContainText(/not correct/i);
  await unlockDialog.getByLabel(/SecretRange/).fill('rp123');
  await unlockDialog.getByRole('button', { name: 'OK', exact: true }).click();
  await expect(unlockDialog).toBeHidden();

  // Now editing B1 works directly
  await bar.fill('SecretOk');
  await bar.press('Enter');
  await expect(page.getByRole('gridcell', { name: 'B1, SecretOk', exact: true })).toBeAttached();

  // Move to locked C1 outside both ranges -> still blocked
  await grid.press('ArrowUp');
  await grid.press('ArrowRight');
  await grid.press('F2');
  await expect(page.getByText(/protected sheet/i)).toBeVisible();
});

test('preserves New Range dialog and adds range after picking cell via ... button with empty password', async ({ page }) => {
  await page.goto(path);
  await page.getByRole('tab', { name: 'Review', exact: true }).click();
  await page.getByRole('button', { name: 'Allow Edit Ranges', exact: true }).click();

  const rangesDialog = page.getByRole('dialog', { name: 'Allow Users to Edit Ranges' });
  await rangesDialog.getByRole('button', { name: 'New…', exact: true }).click();

  const newDialog = page.getByRole('dialog', { name: 'New Range' });
  await newDialog.getByLabel('Title:').fill('PickedRange');
  await newDialog.getByRole('button', { name: 'Pick cell range', exact: true }).click();

  // Dialog is suspended while picking on the worksheet
  await expect(newDialog).toBeHidden();
  const bar = page.locator('.range-picker-floating-panel');
  await expect(bar).toBeVisible();
  const grid = page.getByRole('grid');
  const box = (await grid.boundingBox())!;
  await page.mouse.click(box.x + 220, box.y + 80);
  await bar.getByRole('button', { name: 'OK', exact: true }).click();

  // New Range dialog returns with its draft intact and empty password
  await expect(newDialog).toBeVisible();
  await expect(newDialog.getByLabel('Title:')).toHaveValue('PickedRange');
  await expect(newDialog.getByLabel('Range password:')).toHaveValue('');
  await newDialog.getByRole('button', { name: 'OK', exact: true }).click();

  // List dialog displays the newly added range
  await expect(rangesDialog).toBeVisible();
  await expect(rangesDialog.getByRole('option', { name: /PickedRange/ })).toBeVisible();
});
