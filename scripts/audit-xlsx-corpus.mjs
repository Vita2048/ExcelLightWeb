/**
 * Audits ExcelLightWeb against a cached Excel 16.0 COM oracle snapshot
 * (`scripts/validate-corpus-excel-com.ps1`).
 *
 * Zero mutations to `src/`. Writes ranked report to `test-results/corpus-audit/audit-report.md`
 * and structured JSON to `test-results/corpus-audit/audit-results.json`.
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { createServer } from 'vite';

const root = process.cwd();
const oraclePath = resolve(root, process.argv[2] ?? 'test-results/corpus-audit/excel-com-oracle.json');
const reportPath = resolve(root, process.argv[3] ?? 'test-results/corpus-audit/audit-report.md');
const jsonPath = resolve(root, process.argv[4] ?? 'test-results/corpus-audit/audit-results.json');

function valuesMatch(expectedKind, expectedValue, actualCache) {
  if (expectedKind === 'skipped') return { ok: true, reason: 'skipped' };
  if (!actualCache) {
    if (expectedKind === 'blank') return { ok: true };
    if (expectedKind === 'text' && expectedValue === '') return { ok: true };
    if (expectedKind === 'number' && Number(expectedValue) === 0) return { ok: false, reason: 'blank vs 0' };
    return { ok: false, reason: 'blank' };
  }
  if (actualCache.kind !== expectedKind) {
    // Excel may evaluate blank formula cells as 0 or empty string
    if (expectedKind === 'blank' && actualCache.kind === 'text' && actualCache.value === '') return { ok: true };
    return { ok: false, reason: `kind ${actualCache.kind} != ${expectedKind}` };
  }
  if (expectedKind === 'number') {
    const exp = Number(expectedValue);
    const act = Number(actualCache.value);
    if (!Number.isFinite(exp) || !Number.isFinite(act)) {
      return { ok: exp === act };
    }
    const tol = Math.max(1e-6, 1e-6 * Math.abs(exp));
    return Math.abs(act - exp) <= tol
      ? { ok: true }
      : { ok: false, reason: `diff ${Math.abs(act - exp).toExponential(2)}` };
  }
  if (expectedKind === 'boolean') {
    return { ok: String(actualCache.value) === expectedValue };
  }
  return { ok: String(actualCache.value) === expectedValue };
}

function cellAddr(r, c) {
  let n = c;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${r}`;
}

function formatCache(cache) {
  if (!cache) return '(blank)';
  return `${cache.kind}:${String(cache.value)}`;
}

async function main() {
  const oracle = JSON.parse(readFileSync(oraclePath, 'utf8'));
  mkdirSync(dirname(reportPath), { recursive: true });

  const vite = await createServer({
    root,
    server: { middlewareMode: true },
    appType: 'custom',
    logLevel: 'error',
  });

  try {
    const [{ importXlsx }, { writeXlsx }, { calculateNative }] = await Promise.all([
      vite.ssrLoadModule('/src/persistence/xlsx/xlsx-import.ts'),
      vite.ssrLoadModule('/src/persistence/xlsx/xlsx-export.ts'),
      vite.ssrLoadModule('/src/calculation/native-calculator.ts'),
    ]);

    const fileReports = [];
    let excelRejected = 0;
    let importFailed = 0;
    let exportFailed = 0;
    let clean = 0;
    let withFormulaDiffs = 0;
    let withStructureDiffs = 0;
    let withImportWarnings = 0;
    let totalFormulasChecked = 0;
    let totalFormulasMatched = 0;

    for (const entry of oracle.files) {
      if (entry.openError) {
        excelRejected++;
        fileReports.push({
          relativePath: entry.relativePath,
          status: 'excel-rejected',
          error: entry.openError,
        });
        continue;
      }

      const bytes = readFileSync(entry.file);
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });

      let imported;
      let importMs = 0;
      try {
        const t0 = performance.now();
        imported = await importXlsx(blob);
        importMs = Math.round(performance.now() - t0);
      } catch (err) {
        importFailed++;
        fileReports.push({
          relativePath: entry.relativePath,
          sizeMb: Number(((entry.sizeBytes ?? bytes.length) / 1048576).toFixed(2)),
          status: 'import-failed',
          error: err instanceof Error ? err.message : String(err),
          rssMb: Math.round(process.memoryUsage().rss / 1048576),
        });
        continue;
      }

      const doc = imported.document;
      const importWarnings = (imported.report?.items ?? imported.report?.issues ?? []).map(i => ({
        category: i.category ?? i.code ?? i.kind ?? 'info',
        message: [i.code, i.detail].filter(Boolean).join(': ') || i.message || String(i),
      }));
      if (importWarnings.length > 0) withImportWarnings++;

      let calcUpdates = [];
      let calcError = null;
      let calcMs = 0;
      try {
        const t1 = performance.now();
        const calc = calculateNative(doc, { locale: 'en-US' });
        calcMs = Math.round(performance.now() - t1);
        calcUpdates = calc.updates;
      } catch (err) {
        calcError = err instanceof Error ? err.message : String(err);
      }

      const cacheMap = new Map();
      for (const s of doc.sheets) {
        for (const c of s.cells) {
          if (c.cache) cacheMap.set(`${s.id}:${c.row}:${c.column}`, c.cache);
          else if (c.content.kind === 'number' || c.content.kind === 'text' || c.content.kind === 'boolean') {
            cacheMap.set(`${s.id}:${c.row}:${c.column}`, { kind: c.content.kind, value: c.content.value });
          }
        }
      }
      for (const u of calcUpdates) {
        if (u.cache) cacheMap.set(`${u.target.sheetId}:${u.target.row}:${u.target.column}`, u.cache);
        else cacheMap.delete(`${u.target.sheetId}:${u.target.row}:${u.target.column}`);
      }

      const sheetByName = new Map(doc.sheets.map(s => [s.name.toLowerCase(), s]));
      const formulaDiffs = [];
      const structureDiffs = [];
      let checkedHere = 0;
      let matchedHere = 0;

      if (doc.sheets.length !== entry.sheets.length) {
        structureDiffs.push(`Sheet count mismatch: Excel=${entry.sheets.length}, Web=${doc.sheets.length}`);
      }

      for (const es of entry.sheets) {
        const ws = sheetByName.get(es.name.toLowerCase());
        if (!ws) {
          structureDiffs.push(`Missing sheet: "${es.name}" (chartSheet=${es.isChartSheet})`);
          continue;
        }
        if (es.visible !== 'visible') {
          const webHidden = ws.visibility ?? (ws.hidden ? 'hidden' : 'visible');
          if (webHidden === 'visible') {
            structureDiffs.push(`Visibility mismatch on "${es.name}": Excel=${es.visible}, Web=visible`);
          }
        }
        if (!es.isChartSheet) {
          const webCharts = (doc.charts ?? []).filter(ch => ch.placement?.sheetId === ws.id).length;
          if (es.chartCount > 0 && webCharts !== es.chartCount) {
            structureDiffs.push(`Chart count on "${es.name}": Excel=${es.chartCount}, Web=${webCharts}`);
          }
          const webPivots = (doc.pivots ?? []).filter(pv => pv.target?.sheetId === ws.id).length;
          if (es.pivotCount > 0 && webPivots !== es.pivotCount) {
            structureDiffs.push(`PivotTable count on "${es.name}": Excel=${es.pivotCount}, Web=${webPivots}`);
          }
          const webScenarios = (ws.scenarios ?? []).length;
          if (es.scenarioCount > 0 && webScenarios !== es.scenarioCount) {
            structureDiffs.push(`Scenario count on "${es.name}": Excel=${es.scenarioCount}, Web=${webScenarios}`);
          }

          for (const ef of es.formulas ?? []) {
            if (ef.kind === 'skipped') continue;
            checkedHere++;
            totalFormulasChecked++;
            const actual = cacheMap.get(`${ws.id}:${ef.row}:${ef.col}`);
            const cmp = valuesMatch(ef.kind, ef.value, actual);
            if (cmp.ok) {
              matchedHere++;
              totalFormulasMatched++;
            } else {
              formulaDiffs.push({
                sheet: es.name,
                cell: cellAddr(ef.row, ef.col),
                formula: ef.formula,
                excel: `${ef.kind}:${ef.value}`,
                web: formatCache(actual),
                reason: cmp.reason ?? '',
              });
            }
          }
        }
      }

      let exportError = null;
      let exportWarnings = [];
      let exportMs = 0;
      try {
        const t2 = performance.now();
        const exported = await writeXlsx(doc);
        exportMs = Math.round(performance.now() - t2);
        exportWarnings = (exported.report?.items ?? exported.report?.issues ?? []).map(i =>
          [i.code, i.detail].filter(Boolean).join(': ') || i.message || String(i),
        );
      } catch (err) {
        exportFailed++;
        exportError = err instanceof Error ? err.message : String(err);
      }
      const rssMb = Math.round(process.memoryUsage().rss / 1048576);
      const sizeMb = Number(((entry.sizeBytes ?? bytes.length) / 1048576).toFixed(2));

      if (formulaDiffs.length > 0) withFormulaDiffs++;
      if (structureDiffs.length > 0) withStructureDiffs++;
      if (!calcError && !exportError && formulaDiffs.length === 0 && structureDiffs.length === 0 && importWarnings.length === 0) {
        clean++;
      }

      fileReports.push({
        relativePath: entry.relativePath,
        sizeMb,
        status: calcError ? 'calc-failed' : exportError ? 'export-failed' : (formulaDiffs.length > 0 || structureDiffs.length > 0) ? 'mismatch' : 'ok',
        checkedFormulas: checkedHere,
        matchedFormulas: matchedHere,
        formulaDiffCount: formulaDiffs.length,
        formulaDiffSample: formulaDiffs.slice(0, 15),
        structureDiffs,
        importWarnings,
        exportWarnings: exportWarnings.slice(0, 10),
        calcError,
        exportError,
        importMs,
        calcMs,
        exportMs,
        rssMb,
      });
    }

    const summary = {
      generatedAt: new Date().toISOString(),
      excelVersion: oracle.excelVersion,
      excelBuild: oracle.excelBuild,
      totalFiles: oracle.files.length,
      excelRejected,
      importFailed,
      exportFailed,
      withFormulaDiffs,
      withStructureDiffs,
      withImportWarnings,
      clean,
      totalFormulasChecked,
      totalFormulasMatched,
    };

    writeFileSync(jsonPath, JSON.stringify({ summary, files: fileReports }, null, 2), 'utf8');

    const lines = [
      `# XLSX Corpus Audit Report`,
      ``,
      `- **Excel COM Oracle**: Excel ${oracle.excelVersion} build ${oracle.excelBuild}`,
      `- **Files scanned**: ${summary.totalFiles} (${excelRejected} rejected by Excel COM)`,
      `- **Import failures**: ${importFailed}`,
      `- **Export failures**: ${exportFailed}`,
      `- **Files with formula mismatches**: ${withFormulaDiffs}`,
      `- **Files with structure/object diffs**: ${withStructureDiffs}`,
      `- **Files with import warnings**: ${withImportWarnings}`,
      `- **Completely clean (0 diffs, 0 warnings)**: ${clean}`,
      `- **Formulas checked**: ${totalFormulasMatched} / ${totalFormulasChecked} matched (${totalFormulasChecked ? ((100 * totalFormulasMatched) / totalFormulasChecked).toFixed(2) : '100.00'}%)`,
      ``,
      `## Stress Timings & Memory`,
      ``,
      `| File | Size (MB) | Status | Import (ms) | Calc (ms) | Export (ms) | RSS (MB) | Formulas |`,
      `| --- | ---: | --- | ---: | ---: | ---: | ---: | --- |`,
      ...fileReports.map(f =>
        `| ${f.relativePath} | ${f.sizeMb ?? '—'} | ${f.status} | ${f.importMs ?? '—'} | ${f.calcMs ?? '—'} | ${f.exportMs ?? '—'} | ${f.rssMb ?? '—'} | ${f.checkedFormulas !== undefined ? `${f.matchedFormulas}/${f.checkedFormulas}` : '—'} |`,
      ),
      ``,
    ];

    const addSection = (title, items, render) => {
      lines.push(`## ${title} (${items.length})`);
      lines.push('');
      if (items.length === 0) {
        lines.push('_None._');
        lines.push('');
        return;
      }
      for (const item of items) {
        lines.push(...render(item));
      }
      lines.push('');
    };

    addSection(
      '1. Excel COM Rejected Files (Excluded from Parity)',
      fileReports.filter(f => f.status === 'excel-rejected'),
      f => [`- **${f.relativePath}**: \`${f.error}\``],
    );

    addSection(
      '2. ExcelLightWeb Import Failures',
      fileReports.filter(f => f.status === 'import-failed'),
      f => [`- **${f.relativePath}**: \`${f.error}\``],
    );

    addSection(
      '3. Calculation or Export Crashes',
      fileReports.filter(f => f.status === 'calc-failed' || f.status === 'export-failed'),
      f => [
        `- **${f.relativePath}** (${f.status}): calc=\`${f.calcError ?? 'ok'}\`, export=\`${f.exportError ?? 'ok'}\``,
      ],
    );

    addSection(
      '4. Formula Value Mismatches',
      fileReports.filter(f => f.formulaDiffCount > 0).sort((a, b) => b.formulaDiffCount - a.formulaDiffCount),
      f => {
        const out = [`### ${f.relativePath} — ${f.formulaDiffCount} / ${f.checkedFormulas} differing`];
        for (const d of f.formulaDiffSample) {
          out.push(`- \`${d.sheet}!${d.cell}\` \`${d.formula}\` → Excel: \`${d.excel}\` | Web: \`${d.web}\` ${d.reason ? `(${d.reason})` : ''}`);
        }
        if (f.formulaDiffCount > f.formulaDiffSample.length) {
          out.push(`- _...and ${f.formulaDiffCount - f.formulaDiffSample.length} more_`);
        }
        out.push('');
        return out;
      },
    );

    addSection(
      '5. Structure / Object / Visibility Diffs',
      fileReports.filter(f => (f.structureDiffs?.length ?? 0) > 0),
      f => [
        `### ${f.relativePath}`,
        ...f.structureDiffs.map(s => `- ${s}`),
        '',
      ],
    );

    addSection(
      '6. Import Warnings (Opened, No Value/Structure Diffs)',
      fileReports.filter(f => f.status === 'ok' && (f.importWarnings?.length ?? 0) > 0),
      f => [
        `- **${f.relativePath}** (${f.importWarnings.length} warnings): ${f.importWarnings.slice(0, 3).map(w => w.message).join(' | ')}`,
      ],
    );

    addSection(
      '7. Clean Files (0 Diffs, 0 Warnings)',
      fileReports.filter(f => f.status === 'ok' && (f.importWarnings?.length ?? 0) === 0),
      f => [`- ${f.relativePath} (${f.checkedFormulas} formulas)`],
    );

    writeFileSync(reportPath, lines.join('\n'), 'utf8');
    console.log(JSON.stringify(summary, null, 2));
    console.log(`Report written to ${reportPath}`);
  } finally {
    await vite.close();
  }
}

main().catch(err => {
  console.error(err);
  process.exit(1);
});
