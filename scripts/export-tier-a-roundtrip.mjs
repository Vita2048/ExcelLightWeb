/**
 * Exports all Excel-valid Tier A corpus workbooks through ExcelLightWeb
 * (`importXlsx` -> `writeXlsx`) into `test-results/corpus-audit/roundtrip/`
 * and writes `test-results/corpus-audit/roundtrip-manifest.json`.
 *
 * Pair with `scripts/verify-roundtrip-excel-com.ps1`.
 */
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { createServer } from 'vite';

const root = process.cwd();
const oraclePath = resolve(root, process.argv[2] ?? 'test-results/corpus-audit/excel-com-oracle.json');
const outDir = resolve(root, 'test-results/corpus-audit/roundtrip');
const manifestPath = resolve(root, 'test-results/corpus-audit/roundtrip-manifest.json');

function safeFileName(relativePath) {
  return relativePath.replace(/[^a-zA-Z0-9._-]+/g, '_');
}

async function main() {
  const oracle = JSON.parse(readFileSync(oraclePath, 'utf8'));
  rmSync(outDir, { recursive: true, force: true });
  mkdirSync(outDir, { recursive: true });
  mkdirSync(dirname(manifestPath), { recursive: true });

  const vite = await createServer({
    root,
    server: { middlewareMode: true },
    appType: 'custom',
    logLevel: 'error',
  });

  try {
    const [{ importXlsx }, { writeXlsx }] = await Promise.all([
      vite.ssrLoadModule('/src/persistence/xlsx/xlsx-import.ts'),
      vite.ssrLoadModule('/src/persistence/xlsx/xlsx-export.ts'),
    ]);

    const items = [];
    let importFailed = 0;
    let exportFailed = 0;

    for (const entry of oracle.files) {
      if (entry.openError) continue;
      const outPath = resolve(outDir, safeFileName(entry.relativePath));
      try {
        const bytes = readFileSync(entry.file);
        const blob = new Blob([bytes], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const imported = await importXlsx(blob);
        try {
          const exported = await writeXlsx(imported.document);
          writeFileSync(outPath, Buffer.from(await exported.blob.arrayBuffer()));
          items.push({
            relativePath: entry.relativePath,
            exportedPath: outPath,
            status: 'exported',
            importWarnings: (imported.report?.issues ?? []).map(i => i.code),
            exportWarnings: (exported.report?.issues ?? []).map(i => i.code),
          });
        } catch (err) {
          exportFailed++;
          items.push({
            relativePath: entry.relativePath,
            status: 'export-failed',
            error: err instanceof Error ? err.message : String(err),
          });
        }
      } catch (err) {
        importFailed++;
        items.push({
          relativePath: entry.relativePath,
          status: 'import-failed',
          error: err instanceof Error ? err.message : String(err),
        });
      }
    }

    writeFileSync(
      manifestPath,
      JSON.stringify({
        generatedAt: new Date().toISOString(),
        oraclePath,
        totalExported: items.filter(i => i.status === 'exported').length,
        importFailed,
        exportFailed,
        items,
      }, null, 2),
      'utf8',
    );
    console.log(JSON.stringify({
      totalExported: items.filter(i => i.status === 'exported').length,
      importFailed,
      exportFailed,
      manifestPath,
    }, null, 2));
  } finally {
    await vite.close();
  }
}

main().catch(err => {
  console.error(err);
  process.exit(1);
});
