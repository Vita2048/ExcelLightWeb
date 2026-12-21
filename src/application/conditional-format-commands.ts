import {
  conditionalFormatLimits,
  normalizeDxfStyle,
  normalizeRulePriorities,
  subtractExtents,
  type ConditionalFormatRule,
} from '../core/conditional-format';
import { columnLetters, parseFormula, referenceBox } from '../core/formula-references';
import { assertSheetPermission } from '../core/protection';
import type { CellExtent, DocumentId, IdFactory, SheetDocument, WorkbookDocument } from '../core/workbook';
import { ordinalNameKey, requireDocument, validateExtent } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

type DistributiveOmit<T, K extends keyof T> = T extends unknown ? Omit<T, K> : never;

export type ConditionalFormatRuleInput = DistributiveOmit<ConditionalFormatRule, 'id' | 'priority'> & {
  readonly priority?: number;
};

export type ConditionalFormatRulePatch = Partial<Omit<ConditionalFormatRule, 'id' | 'kind'>>;

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function replaceSheetConditionalFormats(
  document: WorkbookDocument,
  sheetId: DocumentId,
  rules: readonly ConditionalFormatRule[],
): WorkbookDocument {
  assertSheetPermission(sheetById(document, sheetId), 'formatCells');
  const normalized = normalizeRulePriorities(rules.map(normalizeRuleStyle));
  return {
    ...document,
    sheets: document.sheets.map(sheet => {
      if (sheet.id !== sheetId) return sheet;
      const { conditionalFormats: _prev, ...rest } = sheet;
      return normalized.length > 0 ? { ...rest, conditionalFormats: normalized } : rest;
    }),
  };
}

function normalizeRuleStyle(rule: ConditionalFormatRule): ConditionalFormatRule {
  if ('dxf' in rule) {
    return { ...rule, dxf: normalizeDxfStyle(rule.dxf) };
  }
  return rule;
}

export function addConditionalFormatRule(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  input: ConditionalFormatRuleInput,
  makeId: IdFactory,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = [...(sheet.conditionalFormats ?? [])];
  const insertAt = input.priority !== undefined
    ? Math.max(0, Math.min(existing.length, input.priority - 1))
    : 0;
  const created = normalizeRuleStyle({
    ...input,
    id: makeId(),
    priority: insertAt + 1,
  } as ConditionalFormatRule);
  const next = [
    ...existing.slice(0, insertAt),
    created,
    ...existing.slice(insertAt),
  ].map((rule, index) => ({ ...rule, priority: index + 1 }));
  return {
    kind: 'structure',
    label: 'Add conditional formatting rule',
    document: replaceSheetConditionalFormats(basis.document, sheetId, next),
  };
}

export function updateConditionalFormatRule(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  ruleId: DocumentId,
  patch: ConditionalFormatRulePatch,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.conditionalFormats ?? [];
  const index = existing.findIndex(r => r.id === ruleId);
  requireDocument(index >= 0, 'The conditional formatting rule no longer exists.');
  const updated = existing.map((rule, idx) =>
    idx === index ? normalizeRuleStyle({ ...rule, ...patch, id: rule.id, kind: rule.kind } as ConditionalFormatRule) : rule,
  );
  return {
    kind: 'structure',
    label: 'Edit conditional formatting rule',
    document: replaceSheetConditionalFormats(basis.document, sheetId, updated),
  };
}

export function deleteConditionalFormatRule(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  ruleId: DocumentId,
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.conditionalFormats ?? [];
  const next = existing.filter(r => r.id !== ruleId);
  requireDocument(next.length !== existing.length, 'The conditional formatting rule no longer exists.');
  return {
    kind: 'structure',
    label: 'Delete conditional formatting rule',
    document: replaceSheetConditionalFormats(basis.document, sheetId, next),
  };
}

export function reorderConditionalFormatRules(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  orderedRuleIds: readonly DocumentId[],
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.conditionalFormats ?? [];
  requireDocument(orderedRuleIds.length === existing.length, 'Rule list does not match the worksheet rules.');
  const byId = new Map(existing.map(r => [r.id, r]));
  requireDocument(new Set(orderedRuleIds).size === existing.length, 'Duplicate rule IDs in reorder.');
  const next = orderedRuleIds.map((id, idx) => {
    const rule = byId.get(id);
    requireDocument(rule, 'The conditional formatting rule no longer exists.');
    return { ...rule, priority: idx + 1 };
  });
  return {
    kind: 'structure',
    label: 'Reorder conditional formatting rules',
    document: replaceSheetConditionalFormats(basis.document, sheetId, next),
  };
}

export function replaceSheetConditionalFormatRules(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  rules: readonly ConditionalFormatRule[],
): StructureCommand {
  sheetById(basis.document, sheetId);
  return {
    kind: 'structure',
    label: 'Manage conditional formatting rules',
    document: replaceSheetConditionalFormats(basis.document, sheetId, rules),
  };
}

export function replaceWorkbookConditionalFormatRules(
  basis: WorkbookSnapshot,
  updates: ReadonlyMap<DocumentId, readonly ConditionalFormatRule[]>,
): StructureCommand {
  let document = basis.document;
  for (const [sheetId, rules] of updates) {
    sheetById(document, sheetId);
    document = replaceSheetConditionalFormats(document, sheetId, rules);
  }
  return {
    kind: 'structure',
    label: 'Manage conditional formatting rules',
    document,
  };
}

export function formatAppliesToRanges(areas: readonly CellExtent[]): string {
  if (areas.length === 0) return '';
  return '=' + areas.map(area => {
    const start = `$${columnLetters(area.column)}$${area.row}`;
    if (area.rows === 1 && area.columns === 1) return start;
    const end = `$${columnLetters(area.column + area.columns - 1)}$${area.row + area.rows - 1}`;
    return `${start}:${end}`;
  }).join(', ');
}

function splitAppliesToParts(body: string): string[] {
  const parts: string[] = [];
  let inQuote = false;
  let start = 0;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!;
    if (ch === "'") {
      if (inQuote && body[i + 1] === "'") i++;
      else inQuote = !inQuote;
    } else if (ch === ',' && !inQuote) {
      parts.push(body.slice(start, i));
      start = i + 1;
    }
  }
  parts.push(body.slice(start));
  return parts;
}

export function parseAppliesToRanges(
  document: WorkbookDocument,
  sheetId: DocumentId,
  text: string,
): readonly CellExtent[] {
  const sheet = sheetById(document, sheetId);
  const body = text.trim().replace(/^=/u, '').trim();
  requireDocument(body.length > 0, 'Enter at least one range reference in Applies to, for example =$A$1:$A$10.');
  const rawParts = splitAppliesToParts(body);
  requireDocument(rawParts.length <= conditionalFormatLimits.areasPerRule,
    `Applies to supports at most ${conditionalFormatLimits.areasPerRule} range areas.`);
  const extents: CellExtent[] = [];
  for (const part of rawParts) {
    const trimmed = part.trim();
    requireDocument(trimmed.length > 0, 'Remove empty commas from the Applies to range list.');
    const source = '=' + trimmed;
    let parsed: ReturnType<typeof parseFormula> | undefined;
    try { parsed = parseFormula(source); } catch { /* Report unified syntax guidance below. */ }
    const ref = parsed?.expression.kind === 'reference' ? parsed.expression.reference : undefined;
    requireDocument(
      ref && ref.first.row !== undefined && ref.first.column !== undefined &&
      source.slice(1, ref.start).trim() === '' && source.slice(ref.end).trim() === '',
      'Enter valid A1 range references separated by commas, for example =$A$1:$B$5.',
    );
    if (ref.sheet !== undefined) {
      requireDocument(
        ordinalNameKey(sheet.name) === ordinalNameKey(ref.sheet),
        `Applies to references must point to "${sheet.name}".`,
      );
    }
    const box = referenceBox(ref);
    const extent: CellExtent = {
      row: box.top,
      column: box.left,
      rows: box.bottom - box.top + 1,
      columns: box.right - box.left + 1,
    };
    validateExtent(extent);
    extents.push(extent);
  }
  return extents;
}

export function clearConditionalFormatRules(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scope: 'sheet' | { readonly ranges: readonly CellExtent[] },
): StructureCommand {
  const sheet = sheetById(basis.document, sheetId);
  const existing = sheet.conditionalFormats ?? [];
  if (scope === 'sheet') {
    return {
      kind: 'structure',
      label: 'Clear conditional formatting rules',
      document: replaceSheetConditionalFormats(basis.document, sheetId, []),
    };
  }
  const next: ConditionalFormatRule[] = [];
  for (const rule of existing) {
    const remaining = subtractExtents(rule.appliesTo, scope.ranges);
    if (remaining.length > 0) {
      next.push({ ...rule, appliesTo: remaining });
    }
  }
  return {
    kind: 'structure',
    label: 'Clear conditional formatting rules',
    document: replaceSheetConditionalFormats(basis.document, sheetId, next),
  };
}
