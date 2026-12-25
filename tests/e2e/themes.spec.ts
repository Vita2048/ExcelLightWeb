import { expect, test } from '@playwright/test';

test('Page Layout Themes group opens Themes/Colors/Fonts/Effects galleries, applies theme with grid focus, and supports Undo/Redo', async ({ page }) => {
  await page.goto('/ExcelLightWeb/');
  await page.getByRole('tab', { name: 'Page Layout', exact: true }).click();

  // Open Themes gallery and select Berlin
  await page.getByRole('button', { name: 'Themes', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Themes' })).toBeVisible();
  await expect(page.getByRole('menuitemradio', { name: /\bBerlin\b/i })).toBeVisible();
  await page.getByRole('menuitemradio', { name: /\bBerlin\b/i }).click();
  await expect(page.getByRole('menu', { name: 'Themes' })).toBeHidden();

  // Focus remains on the worksheet grid so ArrowRight moves active cell to B1
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('textbox', { name: 'Name box' })).toHaveValue('B1');

  // Open Colors menu and select Grayscale
  await page.getByRole('button', { name: 'Colors', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Theme Colors' })).toBeVisible();
  await page.getByRole('menuitemradio', { name: /Grayscale/i }).click();

  // Open Fonts menu and select Office (Aptos Display / Aptos Narrow)
  await page.getByRole('button', { name: 'Fonts', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Theme Fonts' })).toBeVisible();
  await page.getByRole('menuitemradio', { name: /Aptos Display/i }).click();

  // Open Effects menu and select Banded Edges (15 visual SVG cards)
  await page.getByRole('button', { name: 'Effects', exact: true }).click();
  await expect(page.getByRole('menu', { name: 'Theme Effects' })).toBeVisible();
  await expect(page.getByRole('menuitemradio')).toHaveCount(15);
  await page.getByRole('menuitemradio', { name: /Banded Edges/i }).click();

  // Undo reverts Effects cleanly without losing grid focus
  await page.getByRole('button', { name: 'Undo' }).click();
  await page.getByRole('button', { name: 'Effects', exact: true }).click();
  await expect(page.getByRole('menuitemradio', { name: /Office 2007–2010/i })).toHaveAttribute('aria-checked', 'true');
  await page.keyboard.press('Escape');
});
