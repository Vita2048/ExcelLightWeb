import { readFile } from 'node:fs/promises';
import { deflateSync } from 'node:zlib';
import { expect, test, type Page } from '@playwright/test';
import { writeProbeParts } from '../../src/persistence/bounded-zip';

const appPath = '/ExcelLightWeb/';
const xlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
test.describe.configure({ timeout: 120_000 });

const crcTable = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  crcTable[n] = c >>> 0;
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
  return out;
}

function buildSamplePng(width: number, height: number): Buffer {
  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const raw = new Uint8Array(height * (1 + width * 4));
  for (let y = 0; y < height; y++) {
    const rowStart = y * (1 + width * 4);
    for (let x = 0; x < width; x++) {
      const px = rowStart + 1 + x * 4;
      raw[px] = 78;
      raw[px + 1] = 161;
      raw[px + 2] = 255;
      raw[px + 3] = 255;
    }
  }
  const idat = new Uint8Array(deflateSync(raw));
  return Buffer.concat([
    sig,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', idat),
    pngChunk('IEND', new Uint8Array(0)),
  ]);
}

const encodeXml = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));

async function minimalXlsxBuffer(): Promise<Buffer> {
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
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    )],
    ['xl/worksheets/sheet1.xml', encodeXml(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Drawings</t></is></c></row></sheetData>' +
      '</worksheet>',
    )],
  ]);
  const blob = await writeProbeParts(parts);
  return Buffer.from(await blob.arrayBuffer());
}

async function disableFileSystemPickers(page: Page) {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'showOpenFilePicker', { configurable: true, value: undefined });
    Object.defineProperty(window, 'showSaveFilePicker', { configurable: true, value: undefined });
  });
}

test('exports and re-imports pictures, shapes with text, and connectors in XLSX cleanly', async ({ browser, page }) => {
  await disableFileSystemPickers(page);
  page.on('dialog', dialog => { void dialog.accept(); });

  await page.goto(appPath);
  const grid = page.locator('[role="grid"]');
  await grid.waitFor({ state: 'visible' });

  // 0. Open an XLSX workbook so File -> Export uses the XLSX exporter
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  const [seedChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click(),
  ]);
  await seedChooser.setFiles({
    name: 'seed-drawings.xlsx',
    mimeType: xlsxMime,
    buffer: await minimalXlsxBuffer(),
  });
  await expect(page.locator('.workbook-title')).toHaveText('seed-drawings');

  // 1. Insert a PNG picture via Insert -> Pictures -> Place over Cells
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Pictures', exact: true }).click();
  const [picChooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    page.getByRole('menuitem', { name: 'Place over Cells' }).click(),
  ]);
  await picChooser.setFiles({
    name: 'badge.png',
    mimeType: 'image/png',
    buffer: buildSamplePng(120, 80),
  });
  await expect(page.locator('.drawing-object[aria-label="Picture 1"]')).toBeVisible();

  // 2. Insert a Rectangle shape with text
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const gallery = page.getByRole('dialog', { name: 'Shapes gallery' });
  await gallery.getByRole('button', { name: 'Rectangle', exact: true }).first().click();

  const gridBox = (await grid.boundingBox())!;
  await page.mouse.click(gridBox.x + 280, gridBox.y + 120);
  const shape1 = page.locator('.drawing-object[aria-label="Shape 1"]');
  await expect(shape1).toBeVisible();
  await shape1.dblclick();
  const editor = shape1.locator('.drawing-shape-editor');
  await expect(editor).toBeVisible();
  await editor.fill('XLSX Shape');
  await page.keyboard.press('Escape');
  await expect(shape1.locator('.drawing-shape-text')).toHaveText('XLSX Shape');

  // 3. Insert a Line Arrow connector
  await page.getByRole('tab', { name: 'Insert', exact: true }).click();
  await page.getByRole('button', { name: 'Shapes', exact: true }).click();
  const gallery2 = page.getByRole('dialog', { name: 'Shapes gallery' });
  await gallery2.getByRole('button', { name: 'Line Arrow', exact: true }).first().click();
  await page.mouse.click(gridBox.x + 420, gridBox.y + 140);
  await expect(page.locator('.drawing-object[aria-label="Straight Connector 1"]')).toBeVisible();

  // 4. Export as XLSX and verify pictures/drawings are NOT flagged as omitted
  await page.getByRole('tab', { name: 'File', exact: true }).click();
  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Export', exact: true }).click();
  await page.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: /Excel Workbook \(\.xlsx\)/ }).click();
  const exportReport = page.getByRole('dialog', { name: 'XLSX export report' });
  await expect(exportReport).toBeVisible();
  await expect(exportReport).not.toContainText('pictures');
  await expect(exportReport).not.toContainText('Embedded pictures and drawings are omitted');
  await exportReport.getByRole('button', { name: 'Continue' }).click();

  const download = await downloadPromise;
  expect(download.suggestedFilename()).toMatch(/seed-drawings\.xlsx$/i);
  const exportedPath = await download.path();
  expect(exportedPath).toBeTruthy();
  const exportedBuffer = await readFile(exportedPath!);

  // 5. Open a fresh browser context (clean IndexedDB) and import the exported XLSX via File -> Open
  const context2 = await browser.newContext();
  const page2 = await context2.newPage();
  await disableFileSystemPickers(page2);
  page2.on('dialog', dialog => { void dialog.accept(); });
  try {
    await page2.goto(appPath);
    await page2.locator('[role="grid"]').waitFor({ state: 'visible' });
    await page2.getByRole('tab', { name: 'File', exact: true }).click();
    const [openChooser] = await Promise.all([
      page2.waitForEvent('filechooser'),
      page2.getByRole('dialog', { name: 'File Home' }).getByRole('button', { name: 'Open', exact: true }).click(),
    ]);
    await openChooser.setFiles({
      name: 'roundtrip-drawings.xlsx',
      mimeType: xlsxMime,
      buffer: exportedBuffer,
    });

    // Clean drawing-only workbook imports with zero loss-report dialogs
    await expect(page2.getByRole('dialog', { name: 'XLSX import report' })).toHaveCount(0);
    await expect(page2.locator('.workbook-title')).toHaveText('roundtrip-drawings');

    const rePic = page2.locator('.drawing-object[aria-label="Picture 1"]');
    const reShape = page2.locator('.drawing-object[aria-label="Shape 1"]');
    const reConn = page2.locator('.drawing-object[aria-label="Straight Connector 1"]');
    await expect(rePic).toBeVisible();
    await expect(reShape).toBeVisible();
    await expect(reConn).toBeVisible();
    await expect(reShape.locator('.drawing-shape-text')).toHaveText('XLSX Shape');

    // Verify imported objects are interactive & selectable
    await reShape.click();
    await expect(reShape).toHaveClass(/selected/);
    await expect(page2.getByRole('tab', { name: 'Shape Format', exact: true })).toBeVisible();
  } finally {
    await context2.close();
  }
});
