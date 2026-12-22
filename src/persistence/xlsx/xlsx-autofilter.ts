import type { Element } from '@xmldom/xmldom';
import { columnLetters } from '../../core/formula-references';
import {
  documentLimits,
  type CellExtent, type CellStyle, type FilterClause, type FilterComparisonOp, type FilterCondition,
  type FilterCriterion, type SheetDocument, type SheetFilter, type SheetSortState, type SortLevel,
} from '../../core/workbook';
import type { readStyles } from './xlsx-styles';
import { exchangeCodes, XlsxReport } from './xlsx-report';
import { attr, childElements, escapeAttribute, firstChild, isTruthyAttribute } from './xlsx-xml';

function parseRefArea(reference: string | undefined): CellExtent | undefined {
  if (!reference) return undefined;
  const parts = reference.split(':');
  if (parts.length > 2) return undefined;
  const endpoint = (text: string) => {
    const match = /^([A-Z]{1,3})([1-9][0-9]*)$/u.exec(text.trim().replaceAll('$', '').toUpperCase());
    if (!match?.[1] || !match[2]) return undefined;
    const column = [...match[1]].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
    const row = Number(match[2]);
    if (!Number.isInteger(row) || row < 1 || row > documentLimits.rows || column < 1 || column > documentLimits.columns) {
      return undefined;
    }
    return { row, column };
  };
  const first = endpoint(parts[0]!);
  const last = endpoint(parts[1] ?? parts[0]!);
  if (!first || !last) return undefined;
  return {
    row: Math.min(first.row, last.row),
    column: Math.min(first.column, last.column),
    rows: Math.abs(last.row - first.row) + 1,
    columns: Math.abs(last.column - first.column) + 1,
  };
}

function formatRefArea(extent: CellExtent): string {
  const start = `${columnLetters(extent.column)}${extent.row}`;
  const end = `${columnLetters(extent.column + extent.columns - 1)}${extent.row + extent.rows - 1}`;
  return `${start}:${end}`;
}

function unescapeWildcard(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '~' && i + 1 < text.length && (text[i + 1] === '*' || text[i + 1] === '?' || text[i + 1] === '~')) {
      out += text[++i]!;
    } else {
      out += ch;
    }
  }
  return out;
}

function escapeWildcard(text: string): string {
  return text.replace(/[~*?]/gu, ch => `~${ch}`);
}

function mapCustomOperator(op: string | undefined): FilterComparisonOp | undefined {
  switch (op) {
    case undefined:
    case 'equal': return 'eq';
    case 'notEqual': return 'neq';
    case 'greaterThan': return 'gt';
    case 'greaterThanOrEqual': return 'gte';
    case 'lessThan': return 'lt';
    case 'lessThanOrEqual': return 'lte';
    default: return undefined;
  }
}

function parseCustomClause(element: Element, report: XlsxReport): FilterClause | undefined {
  const mappedOp = mapCustomOperator(attr(element, 'operator'));
  if (!mappedOp) {
    report.add(exchangeCodes.filterFreeze, 'Unsupported AutoFilter operator was omitted.');
    return undefined;
  }
  const val = element.getAttribute('val') ?? '';
  if ((mappedOp === 'eq' || mappedOp === 'neq') && val.length > 0 && !/~/u.test(val.replace(/~[*?~]/gu, ''))) {
    const body = val.startsWith('*') && val.endsWith('*') && val.length >= 2
      ? val.slice(1, -1)
      : val.endsWith('*')
        ? val.slice(0, -1)
        : val.startsWith('*')
          ? val.slice(1)
          : undefined;
    const hasInnerWildcard = body !== undefined && /(?<!~)[*?]/u.test(body);
    if (body !== undefined && !hasInnerWildcard && body.length > 0) {
      if (val.startsWith('*') && val.endsWith('*')) {
        return { op: mappedOp === 'eq' ? 'contains' : 'notContains', value: unescapeWildcard(body) };
      }
      if (mappedOp === 'eq' && val.endsWith('*')) {
        return { op: 'beginsWith', value: unescapeWildcard(body) };
      }
      if (mappedOp === 'eq' && val.startsWith('*')) {
        return { op: 'endsWith', value: unescapeWildcard(body) };
      }
    }
  }
  return { op: mappedOp, value: val };
}

function readSortStateElement(
  sortStateEl: Element | undefined,
  boundsArea: CellExtent | undefined,
  styles: ReturnType<typeof readStyles>,
  report: XlsxReport,
): { readonly range: CellExtent; readonly caseSensitive: boolean; readonly levels: readonly SortLevel[] } | undefined {
  if (!sortStateEl) return undefined;
  const rawRange = parseRefArea(attr(sortStateEl, 'ref'));
  const area = boundsArea ?? rawRange;
  if (!area) return undefined;
  const maxCol = area.column + area.columns - 1;
  const levels: SortLevel[] = [];

  for (const cond of childElements(sortStateEl, 'sortCondition')) {
    const sortRef = parseRefArea(attr(cond, 'ref'));
    if (!sortRef || sortRef.column < area.column || sortRef.column > maxCol) continue;
    const sortBy = attr(cond, 'sortBy') ?? 'value';
    const ascending = !isTruthyAttribute(cond, 'descending');

    if (sortBy === 'value') {
      const rawCustom = attr(cond, 'customList');
      const customList = rawCustom
        ? rawCustom.split(',').map(item => item.trim()).filter(item => item.length > 0)
        : undefined;
      levels.push({
        column: sortRef.column,
        on: 'values',
        ascending,
        ...(customList && customList.length >= 2 ? { customList } : {}),
      });
    } else if (sortBy === 'cellColor' || sortBy === 'fontColor') {
      const dxfText = attr(cond, 'dxfId');
      const dxfId = dxfText !== undefined ? Number(dxfText) : undefined;
      const style = dxfId !== undefined && Number.isInteger(dxfId) ? styles.dxfStyle(dxfId) : undefined;
      const color = sortBy === 'cellColor' ? (style?.fillRgb ?? '') : (style?.textRgb ?? '');
      levels.push({
        column: sortRef.column,
        on: sortBy,
        ascending,
        color,
      });
    } else if (sortBy === 'icon') {
      const iconSet = attr(cond, 'iconSet');
      const iconId = attr(cond, 'iconId');
      const icon = iconSet && iconId !== undefined ? `${iconSet}:${iconId}` : '';
      levels.push({
        column: sortRef.column,
        on: 'icon',
        ascending,
        icon,
      });
    } else {
      report.add(exchangeCodes.filterFreeze, 'Unsupported AutoFilter sort mode was omitted.');
    }
  }

  if (levels.length === 0) return undefined;
  return {
    range: area,
    caseSensitive: isTruthyAttribute(sortStateEl, 'caseSensitive'),
    levels,
  };
}

/**
 * Reads an OOXML `<autoFilter>` element (plus optional sibling `<sortState>` as used under `<table>`
 * and `<worksheet>`) into `SheetFilter`, reporting only unsupported predicates.
 */
export function readAutoFilterElement(
  autoFilterEl: Element | undefined,
  styles: ReturnType<typeof readStyles>,
  report: XlsxReport,
  siblingSortStateEl?: Element,
): SheetFilter | undefined {
  if (!autoFilterEl) return undefined;
  const area = parseRefArea(attr(autoFilterEl, 'ref'));
  if (!area) {
    report.add(exchangeCodes.filterFreeze, 'An invalid AutoFilter range could not be imported.');
    return undefined;
  }

  const criteriaByCol = new Map<number, FilterCriterion>();
  const seenCols = new Set<number>();

  for (const colEl of childElements(autoFilterEl, 'filterColumn')) {
    const colIdText = attr(colEl, 'colId');
    const colId = colIdText !== undefined ? Number(colIdText) : -1;
    const column = area.column + colId;
    if (!Number.isInteger(colId) || colId < 0 || column >= area.column + area.columns || seenCols.has(column)) {
      report.add(exchangeCodes.filterFreeze, 'An out-of-range AutoFilter column was omitted.');
      continue;
    }
    seenCols.add(column);

    let allowed: string[] | undefined;
    let condition: FilterCondition | undefined;

    for (const child of childElements(colEl)) {
      switch (child.localName) {
        case 'filters': {
          const values: string[] = [];
          const seenVals = new Set<string>();
          if (isTruthyAttribute(child, 'blank')) {
            seenVals.add('');
            values.push('');
          }
          for (const sub of childElements(child)) {
            if (sub.localName === 'filter') {
              const rawVal = sub.getAttribute('val') ?? '';
              if (!seenVals.has(rawVal)) {
                seenVals.add(rawVal);
                values.push(rawVal);
              }
            } else {
              report.add(exchangeCodes.filterFreeze, 'Unsupported date-group AutoFilter items were omitted.');
            }
          }
          allowed = values;
          break;
        }
        case 'customFilters': {
          const clauses = childElements(child, 'customFilter')
            .slice(0, 2)
            .map(el => parseCustomClause(el, report))
            .filter((item): item is FilterClause => item !== undefined);
          if (clauses.length > 0) {
            condition = {
              kind: 'custom',
              logic: isTruthyAttribute(child, 'and') ? 'and' : 'or',
              first: clauses[0]!,
              ...(clauses[1] ? { second: clauses[1] } : {}),
            };
          }
          break;
        }
        case 'top10': {
          const top = attr(child, 'top') !== '0';
          const percent = isTruthyAttribute(child, 'percent');
          const rawCount = Number(attr(child, 'val') ?? '10');
          const count = Number.isFinite(rawCount) ? Math.max(1, Math.min(500, Math.round(rawCount))) : 10;
          condition = { kind: 'top10', top, percent, count };
          break;
        }
        case 'dynamicFilter': {
          const type = attr(child, 'type');
          if (type === 'aboveAverage') condition = { kind: 'average', above: true };
          else if (type === 'belowAverage') condition = { kind: 'average', above: false };
          else report.add(exchangeCodes.filterFreeze, 'Unsupported dynamic AutoFilter rule was omitted.');
          break;
        }
        case 'colorFilter': {
          const target = attr(child, 'cellColor') === '0' ? 'font' : 'fill';
          const dxfText = attr(child, 'dxfId');
          if (dxfText === undefined) {
            condition = { kind: 'color', target, rgb: '' };
          } else {
            const dxfId = Number(dxfText);
            const style = Number.isInteger(dxfId) ? styles.dxfStyle(dxfId) : undefined;
            const rgb = target === 'fill' ? style?.fillRgb : style?.textRgb;
            if (rgb) {
              condition = { kind: 'color', target, rgb };
            } else {
              report.add(exchangeCodes.filterFreeze, 'Unsupported AutoFilter color formatting could not be resolved.');
            }
          }
          break;
        }
        default:
          report.add(exchangeCodes.filterFreeze, 'Unsupported AutoFilter criteria were omitted.');
          break;
      }
    }

    if (allowed !== undefined || condition !== undefined) {
      criteriaByCol.set(column, {
        column,
        ...(allowed !== undefined ? { allowed } : {}),
        ...(condition !== undefined ? { condition } : {}),
      });
    }
  }

  const parsedSort = readSortStateElement(firstChild(autoFilterEl, 'sortState') ?? siblingSortStateEl, area, styles, report);
  const sort = parsedSort ? { column: parsedSort.levels[0]!.column, ascending: parsedSort.levels[0]!.ascending } : undefined;
  const sortLevels = parsedSort?.levels;

  const criteria = [...criteriaByCol.values()].sort((a, b) => a.column - b.column);
  return {
    ...area,
    criteria,
    ...(sort ? { sort } : {}),
    ...(sortLevels ? { sortLevels } : {}),
  };
}

/** Reads the worksheet-level `<autoFilter>` element (with optional sibling `<sortState>`). */
export function readSheetAutoFilter(
  sheetRoot: Element,
  styles: ReturnType<typeof readStyles>,
  report: XlsxReport,
): SheetFilter | undefined {
  return readAutoFilterElement(firstChild(sheetRoot, 'autoFilter'), styles, report, firstChild(sheetRoot, 'sortState'));
}

/** Reads standalone worksheet `<sortState>` when no `<autoFilter>` is present. */
export function readWorksheetSortState(
  sheetRoot: Element,
  styles: ReturnType<typeof readStyles>,
  report: XlsxReport,
): SheetSortState | undefined {
  const parsed = readSortStateElement(firstChild(sheetRoot, 'sortState'), undefined, styles, report);
  if (!parsed) return undefined;
  return {
    range: parsed.range,
    header: false,
    caseSensitive: parsed.caseSensitive,
    levels: parsed.levels,
  };
}

function serializeClause(clause: FilterClause): string {
  switch (clause.op) {
    case 'eq': return `<customFilter operator="equal" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'neq': return `<customFilter operator="notEqual" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'gt': return `<customFilter operator="greaterThan" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'gte': return `<customFilter operator="greaterThanOrEqual" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'lt': return `<customFilter operator="lessThan" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'lte': return `<customFilter operator="lessThanOrEqual" val="${escapeAttribute(String(clause.value))}"/>`;
    case 'beginsWith':
      return `<customFilter operator="equal" val="${escapeAttribute(`${escapeWildcard(String(clause.value))}*`)}"/>`;
    case 'endsWith':
      return `<customFilter operator="equal" val="${escapeAttribute(`*${escapeWildcard(String(clause.value))}`)}"/>`;
    case 'contains':
      return `<customFilter operator="equal" val="${escapeAttribute(`*${escapeWildcard(String(clause.value))}*`)}"/>`;
    case 'notContains':
      return `<customFilter operator="notEqual" val="${escapeAttribute(`*${escapeWildcard(String(clause.value))}*`)}"/>`;
  }
}

export function writeSortStateXml(
  dataRange: CellExtent,
  levels: readonly SortLevel[],
  caseSensitive: boolean,
  dxfIndexOf: (style: CellStyle) => number,
): string {
  if (levels.length === 0 || dataRange.rows < 1) return '';
  const ref = formatRefArea(dataRange);
  const firstRow = dataRange.row;
  const lastRowNum = dataRange.row + dataRange.rows - 1;
  const conditionsXml = levels.map(level => {
    const colRef = `${columnLetters(level.column)}${firstRow}:${columnLetters(level.column)}${lastRowNum}`;
    const descAttr = level.ascending ? '' : ' descending="1"';
    if (level.on === 'cellColor' || level.on === 'fontColor') {
      const dxfAttr = level.color
        ? ` dxfId="${dxfIndexOf(level.on === 'cellColor' ? { fillRgb: level.color } : { textRgb: level.color })}"`
        : '';
      return `<sortCondition ref="${colRef}" sortBy="${level.on}"${dxfAttr}${descAttr}/>`;
    }
    if (level.on === 'icon') {
      const [iconSet, iconId] = (level.icon ?? '').split(':');
      const iconAttrs = iconSet && iconId !== undefined ? ` iconSet="${escapeAttribute(iconSet)}" iconId="${escapeAttribute(iconId)}"` : '';
      return `<sortCondition ref="${colRef}" sortBy="icon"${iconAttrs}${descAttr}/>`;
    }
    const customAttr = level.customList?.length
      ? ` customList="${escapeAttribute(level.customList.join(','))}"`
      : '';
    return `<sortCondition ref="${colRef}"${customAttr}${descAttr}/>`;
  }).join('');
  return `<sortState ref="${ref}"${caseSensitive ? ' caseSensitive="1"' : ''}>${conditionsXml}</sortState>`;
}

/** Serializes a `SheetFilter` as OOXML `<autoFilter>` (criteria + sortState). */
export function writeAutoFilterXml(
  filter: SheetFilter,
  caseSensitive: boolean,
  dxfIndexOf: (style: CellStyle) => number,
): string {
  const ref = formatRefArea(filter);

  const colsXml = filter.criteria.map(criterion => {
    const colId = criterion.column - filter.column;
    const parts: string[] = [];
    if (criterion.allowed !== undefined) {
      const hasBlank = criterion.allowed.includes('');
      const items = criterion.allowed
        .filter(value => value !== '')
        .map(value => `<filter val="${escapeAttribute(value)}"/>`)
        .join('');
      parts.push(`<filters${hasBlank ? ' blank="1"' : ''}>${items}</filters>`);
    }
    if (criterion.condition) {
      const cond = criterion.condition;
      switch (cond.kind) {
        case 'custom': {
          const secondXml = cond.second ? serializeClause(cond.second) : '';
          const andAttr = cond.second && cond.logic === 'and' ? ' and="1"' : '';
          parts.push(`<customFilters${andAttr}>${serializeClause(cond.first)}${secondXml}</customFilters>`);
          break;
        }
        case 'top10': {
          parts.push(
            `<top10${cond.top ? '' : ' top="0"'}${cond.percent ? ' percent="1"' : ''} val="${cond.count}"/>`,
          );
          break;
        }
        case 'average': {
          parts.push(`<dynamicFilter type="${cond.above ? 'aboveAverage' : 'belowAverage'}"/>`);
          break;
        }
        case 'color': {
          const cellColorAttr = cond.target === 'font' ? ' cellColor="0"' : '';
          if (cond.rgb === '') {
            parts.push(`<colorFilter${cellColorAttr}/>`);
          } else {
            const dxfId = dxfIndexOf(cond.target === 'fill' ? { fillRgb: cond.rgb } : { textRgb: cond.rgb });
            parts.push(`<colorFilter dxfId="${dxfId}"${cellColorAttr}/>`);
          }
          break;
        }
      }
    }
    return parts.length > 0 ? `<filterColumn colId="${colId}">${parts.join('')}</filterColumn>` : '';
  }).join('');

  const activeSortLevels: readonly SortLevel[] = filter.sortLevels?.length
    ? filter.sortLevels
    : (filter.sort ? [{ column: filter.sort.column, on: 'values', ascending: filter.sort.ascending }] : []);
  const dataExtent: CellExtent = filter.rows > 1
    ? { row: filter.row + 1, column: filter.column, rows: filter.rows - 1, columns: filter.columns }
    : filter;
  const sortStateXml = activeSortLevels.length > 0
    ? writeSortStateXml(dataExtent, activeSortLevels, caseSensitive, dxfIndexOf)
    : '';

  return `<autoFilter ref="${ref}">${colsXml}${sortStateXml}</autoFilter>`;
}

/** Serializes `sheet.filter` as OOXML `<autoFilter>` (criteria + sortState). */
export function writeSheetAutoFilter(
  sheet: SheetDocument,
  dxfIndexOf: (style: CellStyle) => number,
): string {
  const filter = sheet.filter;
  if (!filter) return '';
  return writeAutoFilterXml(filter, !!sheet.sortState?.caseSensitive, dxfIndexOf);
}
