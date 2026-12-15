import { expect, test, type Locator, type Page } from '@playwright/test';
import { randomUUID } from 'node:crypto';
import { BlobWriter, TextReader, ZipWriter } from '@zip.js/zip.js';

const appPath = '/ExcelLightWeb/';
test.describe.configure({ timeout: 60_000 });

async function region(canvas: Locator, x: number, y: number, width: number, height: number) {
  return canvas.evaluate((node: HTMLCanvasElement, box) => {
    const ratio = devicePixelRatio;
    return Array.from(
      node.getContext('2d')!.getImageData(box.x * ratio, box.y * ratio, box.width * ratio, box.height * ratio).data,
    );
  }, { x, y, width, height });
}

async function buildRichTextExltBuffer(): Promise<Buffer> {
  const workbookId = randomUUID();
  const sheetId = randomUUID();
  const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false, zip64: false });
  await writer.add('manifest.json', new TextReader(JSON.stringify({
    formatVersion: 1,
    workbookId,
    dateSystem: '1900',
  })));
  await writer.add('workbook.json', new TextReader(JSON.stringify({
    workbookId,
    sheets: [{ id: sheetId, name: 'Sheet1' }],
  })));
  await writer.add(`sheets/${sheetId}.json`, new TextReader(JSON.stringify({
    sheetId,
    name: 'Sheet1',
    cells: [
      {
        id: randomUUID(),
        row: 1,
        column: 1,
        content: { kind: 'text', value: 'RED BLUE' },
        richText: [
          { text: 'RED ', style: { bold: true, textRgb: 'FF3333' } },
          { text: 'BLUE', style: { italic: true, underline: true, textRgb: '3399FF' } },
        ],
      },
      {
        id: randomUUID(),
        row: 2,
        column: 1,
        content: { kind: 'text', value: 'Small BIG' },
        richText: [
          { text: 'Small ', style: { fontSize: 10 } },
          { text: 'BIG', style: { bold: true, fontSize: 28, textRgb: '66CC66' } },
        ],
      },
      {
        id: randomUUID(),
        row: 3,
        column: 1,
        content: { kind: 'text', value: 'H2O x2' },
        richText: [
          { text: 'H' },
          { text: '2', style: { script: 'subscript' } },
          { text: 'O x' },
          { text: '2', style: { script: 'superscript', textRgb: 'FFCC00' } },
        ],
      },
      {
        id: randomUUID(),
        row: 4,
        column: 1,
        content: { kind: 'text', value: 'Wrap bold and plain words cleanly' },
        style: { wrap: true },
        richText: [
          { text: 'Wrap bold', style: { bold: true, textRgb: 'FF66CC' } },
          { text: ' and plain words cleanly' },
        ],
      },
    ],
  })));
  const blob = await writer.close();
  return Buffer.from(await blob.arrayBuffer());
}

async function openRichTextWorkbook(page: Page) {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
  await page.goto(appPath);
  const buffer = await buildRichTextExltBuffer();

  await page.getByRole('tab', { name: 'File' }).click();
  await expect(page.getByRole('dialog', { name: 'File Home' })).toBeVisible();
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Open', exact: true }).click();
  await (await chooser).setFiles({
    name: 'rich-text-test.exlt',
    mimeType: 'application/octet-stream',
    buffer,
  });
  await expect(page.getByRole('dialog', { name: 'File Home' })).toHaveCount(0);
  await expect(page.getByRole('gridcell', { name: 'A1, RED BLUE' })).toBeAttached();
}

test('renders multi-run rich text on canvas, AutoFits mixed sizes, and clears/undoes formatting', async ({ page }) => {
  await openRichTextWorkbook(page);

  const grid = page.getByRole('grid');
  const canvas = page.locator('.worksheet-canvas');
  const headerWidth = Number(await grid.getAttribute('data-row-header'));

  // Select B1 so A1 selection highlight does not alter A1 pixel sampling.
  const nameBox = page.getByRole('textbox', { name: 'Name box' });
  await nameBox.fill('B1');
  await nameBox.press('Enter');

  // Verify A1 renders both bright red ('RED ') and bright blue ('BLUE') pixels in the same cell.
  await expect.poll(async () => {
    const pixels = await region(canvas, headerWidth + 2, 27, 92, 24);
    let hasRed = false;
    let hasBlue = false;
    for (let i = 0; i < pixels.length; i += 4) {
      const r = pixels[i]!;
      const g = pixels[i + 1]!;
      const b = pixels[i + 2]!;
      if (r > 180 && g < 110 && b < 110) hasRed = true;
      if (b > 180 && r < 110) hasBlue = true;
    }
    return hasRed && hasBlue;
  }).toBe(true);

  // AutoFit Row Height on Row 2 grows taller than default 26px to fit the 28pt 'BIG' run.
  await nameBox.fill('A2');
  await nameBox.press('Enter');
  await page.getByRole('tab', { name: 'Home', exact: true }).click();
  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'AutoFit Row Height' }).click();

  await page.getByRole('button', { name: 'Format', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Row Height…' }).click();
  const rowSizeDialog = page.getByRole('dialog', { name: 'Row Height', exact: true });
  const row2Height = Number(await rowSizeDialog.getByRole('spinbutton', { name: 'Size in pixels' }).inputValue());
  expect(row2Height).toBeGreaterThan(36);
  await rowSizeDialog.getByRole('button', { name: 'Cancel', exact: true }).click();

  // Clear Formats on A1 removes colored run pixels; Undo restores both red and blue runs.
  await nameBox.fill('A1');
  await nameBox.press('Enter');
  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Clear Formats' }).click();
  await nameBox.fill('B1');
  await nameBox.press('Enter');

  await expect.poll(async () => {
    const pixels = await region(canvas, headerWidth + 2, 27, 92, 24);
    for (let i = 0; i < pixels.length; i += 4) {
      const r = pixels[i]!;
      const g = pixels[i + 1]!;
      const b = pixels[i + 2]!;
      if ((r > 180 && g < 110 && b < 110) || (b > 180 && r < 110)) return true;
    }
    return false;
  }).toBe(false);

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect.poll(async () => {
    const pixels = await region(canvas, headerWidth + 2, 27, 92, 24);
    let hasRed = false;
    let hasBlue = false;
    for (let i = 0; i < pixels.length; i += 4) {
      const r = pixels[i]!;
      const g = pixels[i + 1]!;
      const b = pixels[i + 2]!;
      if (r > 180 && g < 110 && b < 110) hasRed = true;
      if (b > 180 && r < 110) hasBlue = true;
    }
    return hasRed && hasBlue;
  }).toBe(true);
});

test('renders rich text cleanly under forced-colors active mode', async ({ page }) => {
  await page.emulateMedia({ forcedColors: 'active' });
  await openRichTextWorkbook(page);
  await expect(page.getByRole('gridcell', { name: 'A1, RED BLUE' })).toBeAttached();
  await expect(page.getByRole('gridcell', { name: 'A3, H2O x2' })).toBeAttached();
});
