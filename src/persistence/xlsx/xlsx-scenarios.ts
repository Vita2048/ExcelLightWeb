import type { Element } from '@xmldom/xmldom';
import { columnIndex, columnLetters } from '../../core/formula-references';
import {
  expandChangingCells,
  parseInputCell,
  scenarioLimits,
  type ScenarioCellValue,
  type SheetScenario,
} from '../../core/what-if';
import {
  documentLimits,
  type CellExtent,
  type IdFactory,
  type SheetDocument,
} from '../../core/workbook';
import { exchangeCodes, type XlsxReport } from './xlsx-report';
import { attr, childElements, escapeAttribute, firstChild, isTruthyAttribute } from './xlsx-xml';

function groupCoordsToExtents(coords: readonly { readonly row: number; readonly column: number }[]): CellExtent[] {
  const extents: CellExtent[] = [];
  const remaining = new Map<string, { row: number; column: number }>();
  for (const c of coords) remaining.set(`${c.row}:${c.column}`, c);
  const sorted = [...coords].sort((a, b) => a.row - b.row || a.column - b.column);
  for (const start of sorted) {
    if (!remaining.has(`${start.row}:${start.column}`)) continue;
    let width = 1;
    while (remaining.has(`${start.row}:${start.column + width}`)) width++;
    let height = 1;
    let canGrow = true;
    while (canGrow) {
      for (let dc = 0; dc < width; dc++) {
        if (!remaining.has(`${start.row + height}:${start.column + dc}`)) {
          canGrow = false;
          break;
        }
      }
      if (canGrow) height++;
    }
    for (let dr = 0; dr < height; dr++) {
      for (let dc = 0; dc < width; dc++) {
        remaining.delete(`${start.row + dr}:${start.column + dc}`);
      }
    }
    extents.push({ row: start.row, column: start.column, rows: height, columns: width });
  }
  return extents;
}

export interface ImportedSheetScenarios {
  readonly scenarios: readonly SheetScenario[];
  readonly scenarioCurrent?: number;
  readonly scenarioShow?: number;
}

export function readSheetScenarios(
  sheetRoot: Element,
  makeId: IdFactory,
  report: XlsxReport,
): ImportedSheetScenarios | undefined {
  const scenariosEl = firstChild(sheetRoot, 'scenarios');
  if (!scenariosEl) return undefined;

  const rawCurrent = attr(scenariosEl, 'current');
  const rawShow = attr(scenariosEl, 'show');
  const parsedCurrent = rawCurrent !== undefined && /^[0-9]+$/u.test(rawCurrent) ? Number(rawCurrent) : undefined;
  const parsedShow = rawShow !== undefined && /^[0-9]+$/u.test(rawShow) ? Number(rawShow) : undefined;

  const scenarios: SheetScenario[] = [];
  const seenNames = new Set<string>();
  let hadOmittedInput = false;

  for (const scEl of childElements(scenariosEl, 'scenario')) {
    if (scenarios.length >= scenarioLimits.maxScenariosPerSheet) {
      report.add(exchangeCodes.omittedObjects, 'Some scenarios exceeded the supported limit and were omitted.');
      break;
    }
    const name = attr(scEl, 'name')?.trim();
    if (!name || name.length > scenarioLimits.maxNameLength) {
      report.add(exchangeCodes.omittedObjects, 'A scenario with an invalid or missing name was omitted.');
      continue;
    }
    const nameKey = name.toUpperCase();
    if (seenNames.has(nameKey)) {
      report.add(exchangeCodes.omittedObjects, `Duplicate scenario "${name}" was omitted.`);
      continue;
    }

    const values: ScenarioCellValue[] = [];
    const coords: { row: number; column: number }[] = [];
    const seenCoords = new Set<string>();
    for (const icEl of childElements(scEl, 'inputCells')) {
      if (isTruthyAttribute(icEl, 'deleted') || isTruthyAttribute(icEl, 'undone')) {
        hadOmittedInput = true;
        continue;
      }
      const refText = attr(icEl, 'r');
      const coord = refText ? parseInputCell(refText, columnIndex, documentLimits) : undefined;
      if (!coord) {
        hadOmittedInput = true;
        continue;
      }
      const ck = `${coord.row}:${coord.column}`;
      if (seenCoords.has(ck) || values.length >= scenarioLimits.maxChangingCells) {
        hadOmittedInput = true;
        continue;
      }
      seenCoords.add(ck);
      const val = attr(icEl, 'val') ?? '';
      const rawFmt = attr(icEl, 'numFmtId');
      const numFmtId = rawFmt !== undefined && /^[0-9]+$/u.test(rawFmt) ? Number(rawFmt) : undefined;
      coords.push(coord);
      values.push({
        row: coord.row,
        column: coord.column,
        value: val.slice(0, documentLimits.textLength),
        ...(numFmtId !== undefined ? { numFmtId } : {}),
      });
    }

    if (coords.length === 0) {
      report.add(exchangeCodes.omittedObjects, `Scenario "${name}" had no valid changing cells and was omitted.`);
      continue;
    }
    const changingCells = groupCoordsToExtents(coords);
    try {
      expandChangingCells(changingCells);
    } catch {
      report.add(exchangeCodes.omittedObjects, `Scenario "${name}" exceeded the 32 changing-cell limit and was omitted.`);
      continue;
    }

    seenNames.add(nameKey);
    const lockedAttr = attr(scEl, 'locked');
    const hiddenAttr = attr(scEl, 'hidden');
    const comment = attr(scEl, 'comment')?.slice(0, scenarioLimits.maxCommentLength);
    const user = attr(scEl, 'user')?.slice(0, scenarioLimits.maxNameLength);
    scenarios.push({
      id: makeId(),
      name,
      changingCells,
      values,
      ...(comment ? { comment } : {}),
      ...(user ? { user } : {}),
      ...(lockedAttr !== undefined ? { locked: isTruthyAttribute(scEl, 'locked') } : {}),
      ...(hiddenAttr !== undefined ? { hidden: isTruthyAttribute(scEl, 'hidden') } : {}),
    });
  }

  if (hadOmittedInput) {
    report.add(
      exchangeCodes.omittedObjects,
      'Some deleted, undone, or invalid scenario input cells were omitted during import.',
    );
  }
  if (scenarios.length === 0) return undefined;
  return {
    scenarios,
    ...(parsedCurrent !== undefined && parsedCurrent < scenarios.length ? { scenarioCurrent: parsedCurrent } : {}),
    ...(parsedShow !== undefined && parsedShow < scenarios.length ? { scenarioShow: parsedShow } : {}),
  };
}

export function writeSheetScenariosXml(sheet: Pick<SheetDocument, 'scenarios' | 'scenarioCurrent' | 'scenarioShow'>): string {
  const scenarios = sheet.scenarios;
  if (!scenarios || scenarios.length === 0) return '';
  const curAttr = sheet.scenarioCurrent !== undefined && sheet.scenarioCurrent < scenarios.length
    ? ` current="${sheet.scenarioCurrent}"`
    : '';
  const showAttr = sheet.scenarioShow !== undefined && sheet.scenarioShow < scenarios.length
    ? ` show="${sheet.scenarioShow}"`
    : '';
  const body = scenarios.map(sc => {
    const lockedAttr = sc.locked !== undefined ? ` locked="${sc.locked ? '1' : '0'}"` : '';
    const hiddenAttr = sc.hidden !== undefined ? ` hidden="${sc.hidden ? '1' : '0'}"` : '';
    const userAttr = sc.user ? ` user="${escapeAttribute(sc.user)}"` : '';
    const commentAttr = sc.comment ? ` comment="${escapeAttribute(sc.comment)}"` : '';
    const inputXml = sc.values.map(v => {
      const ref = `${columnLetters(v.column)}${v.row}`;
      const fmtAttr = v.numFmtId !== undefined ? ` numFmtId="${v.numFmtId}"` : '';
      return `<inputCells r="${ref}" val="${escapeAttribute(v.value)}"${fmtAttr}/>`;
    }).join('');
    return `<scenario name="${escapeAttribute(sc.name)}"${lockedAttr}${hiddenAttr} count="${sc.values.length}"${userAttr}${commentAttr}>${inputXml}</scenario>`;
  }).join('');
  return `<scenarios${curAttr}${showAttr}>${body}</scenarios>`;
}
