import type { CacheUpdate, NativeCalculationScope } from '../application/workbook-protocol';
import { equalDto } from '../core/workbook-delta';
import { DATA_TABLE_FUNCTION } from '../core/what-if';
import { cellKey, resolvedCellStyle, type CellCache, type Coordinate, type WorkbookDocument } from '../core/workbook';
import { cellsIn, evaluateNative, indexNativeInputs, prepareNativeGraph, type CalculationOptions } from './native-calculator';

type Graph = ReturnType<typeof prepareNativeGraph>;
type Node = Graph['order'][number];
type Inputs = ReturnType<typeof indexNativeInputs>;
interface Generation {
  readonly inputs: Inputs;
  readonly graph: Graph;
  readonly stale: ReadonlySet<Node>;
  readonly caches: ReadonlyMap<string, CellCache>;
}

function expand(nodes: Set<Node>, adjacent: 'inputs' | 'dependents') {
  // Set iteration visits each newly added node, including through cycles.
  for (const node of nodes) for (const next of node[adjacent]) nodes.add(next);
}

function hiddenRows(rows: WorkbookDocument['sheets'][number]['rows']) {
  return rows.filter(row => row.hidden).map(row => row.index).sort((a, b) => a - b);
}

export function runNativeGeneration(document: WorkbookDocument, scope: NativeCalculationScope,
  previous?: Generation, options: CalculationOptions = {}, onCalculating?: (cellIds: readonly string[]) => void) {
  const inputs = indexNativeInputs(document);
  let topologyChanged = !previous || inputs.size !== previous.inputs.size;
  const changed = new Map<string, Coordinate[]>();
  const visibilityChanged = new Set<string>();
  for (const [sheetId, input] of inputs) {
    const prior = previous?.inputs.get(sheetId);
    if (!prior || prior.sheet.name !== input.sheet.name) topologyChanged = true;
    if (!prior) continue;
    const changes: Coordinate[] = [];
    if (!equalDto(prior.sheet.filter, input.sheet.filter) || !equalDto(hiddenRows(prior.sheet.rows), hiddenRows(input.sheet.rows))) {
      visibilityChanged.add(sheetId);
    }
    const filter = input.sheet.filter;
    const criteria = new Set(filter?.criteria.map(rule => rule.column));
    const hasColorFilter = !!filter?.criteria.some(rule => rule.condition?.kind === 'color');
    if (filter && criteria.size) {
      const prevCols = new Map(prior.sheet.columns.map(col => [col.index, col.style]));
      const nextCols = new Map(input.sheet.columns.map(col => [col.index, col.style]));
      for (const column of criteria) {
        const left = prevCols.get(column);
        const right = nextCols.get(column);
        if (left?.numberFormat !== right?.numberFormat ||
            (hasColorFilter && (left?.fillRgb !== right?.fillRgb || left?.textRgb !== right?.textRgb))) {
          visibilityChanged.add(sheetId);
          break;
        }
      }
      if (!visibilityChanged.has(sheetId)) {
        const prevRows = new Map(prior.sheet.rows.map(r => [r.index, r.style]));
        const nextRows = new Map(input.sheet.rows.map(r => [r.index, r.style]));
        for (const index of new Set([...prevRows.keys(), ...nextRows.keys()])) {
          const left = prevRows.get(index);
          const right = nextRows.get(index);
          if (index > filter.row && index < filter.row + filter.rows &&
              (left?.numberFormat !== right?.numberFormat ||
                (hasColorFilter && (left?.fillRgb !== right?.fillRgb || left?.textRgb !== right?.textRgb)))) {
            visibilityChanged.add(sheetId);
            break;
          }
        }
      }
    }
    for (const [key, cell] of input.cells) {
      const before = prior.cells.get(key);
      const formula = cell.content.kind === 'formula' || before?.content.kind === 'formula';
      const contentChanged = !equalDto(before?.content, cell.content) ||
        !!before?.requiresExternalCalculation !== !!cell.requiresExternalCalculation;
      if (formula && (contentChanged || before?.id !== cell.id)) topologyChanged = true;
      if (!equalDto(before?.spillExtent, cell.spillExtent) || before?.spillOwner !== cell.spillOwner ||
          before?.spillKind !== cell.spillKind) {
        topologyChanged = true;
      }
      const expected = before?.content.kind === 'formula' ? previous!.caches.get(before.id) : before?.cache;
      const cacheChanged = !equalDto(expected, cell.cache);
      if (contentChanged || cacheChanged || !equalDto(before?.spillExtent, cell.spillExtent)) changes.push(cell);
      // Filter display uses the cache at the start of the generation.
      const prevStyle = filter && criteria.has(cell.column) ? resolvedCellStyle(prior.sheet, cell, before) : undefined;
      const nextStyle = filter && criteria.has(cell.column) ? resolvedCellStyle(input.sheet, cell, cell) : undefined;
      if (filter && criteria.has(cell.column) && cell.row > filter.row && cell.row < filter.row + filter.rows &&
          (contentChanged || prevStyle?.numberFormat !== nextStyle?.numberFormat ||
            (hasColorFilter && (prevStyle?.fillRgb !== nextStyle?.fillRgb || prevStyle?.textRgb !== nextStyle?.textRgb)) ||
            !equalDto(before?.cache, cell.cache))) visibilityChanged.add(sheetId);
    }
    for (const [key, before] of prior.cells) {
      if (input.cells.has(key)) continue;
      changes.push(before);
      if (before.content.kind === 'formula' || before.spillExtent) topologyChanged = true;
      if (filter && criteria.has(before.column) && before.row > filter.row && before.row < filter.row + filter.rows) {
        visibilityChanged.add(sheetId);
      }
    }
    if (changes.length) changed.set(sheetId, changes.sort((a, b) => cellKey(a) - cellKey(b)));
  }

  const pivotsChanged = !equalDto(previous?.graph.pivots ?? [], document.pivots ?? []);
  if (pivotsChanged) topologyChanged = true;
  const graph = topologyChanged ? prepareNativeGraph(document) : previous!.graph;
  const stale = new Set<Node>();
  for (const node of graph.order) {
    const { target, id } = node;
    const priorNode = previous?.graph.nodes.get(id);
    const ownCell = inputs.get(target.sheetId)!.cells.get(cellKey(target))!;
    const priorCell = previous?.inputs.get(target.sheetId)?.cells.get(cellKey(target));
    const spillRange = ownCell.spillExtent ?? priorCell?.spillExtent;
    if (!priorNode || !equalDto(priorNode.target, target) ||
        !equalDto(priorCell?.content, ownCell.content) ||
        !equalDto(priorNode.ranges, node.ranges) || priorNode.diagnostic !== node.diagnostic ||
        previous!.graph.cycles.has(priorNode) !== graph.cycles.has(node) ||
        previous!.stale.has(priorNode) || !ownCell.cache || !equalDto(previous!.caches.get(id), ownCell.cache) ||
        (pivotsChanged && node.usesGetPivotData) ||
        (ownCell.cache.kind === 'error' && ownCell.cache.value === '#SPILL!' && (changed.get(target.sheetId)?.length ?? 0) > 0) ||
        (spillRange !== undefined && !cellsIn(changed.get(target.sheetId) ?? [], {
          sheetId: target.sheetId,
          top: target.row,
          left: target.column,
          bottom: target.row + spillRange.rows - 1,
          right: target.column + spillRange.columns - 1,
        }).next().done) ||
        node.ranges.some(range => (node.containsSubtotal && visibilityChanged.has(range.sheetId)) ||
          !cellsIn(changed.get(range.sheetId) ?? [], range).next().done)) {
      stale.add(node);
    }
  }
  expand(stale, 'dependents');
  const selected = new Set<Node>();
  if (scope === 'automatic') {
    for (const node of graph.order) if (stale.has(node) || node.volatile) selected.add(node);
    expand(selected, 'dependents');
    if (options.skipDataTables) {
      for (const node of [...selected]) {
        if (node.expression?.kind === 'call' && node.expression.name === DATA_TABLE_FUNCTION) selected.delete(node);
      }
    }
  } else if (scope !== 'observe') {
    for (const node of graph.order) if (scope === 'workbook' ||
        'sheetId' in scope && node.target.sheetId === scope.sheetId ||
        'targets' in scope && scope.targets.includes(node.id)) selected.add(node);
    expand(selected, 'inputs');
  }

  onCalculating?.([...selected].map(node => node.id));
  const updates: readonly CacheUpdate[] = selected.size ? evaluateNative(inputs, graph, selected, options).updates : [];
  const caches = new Map<string, CellCache>();
  for (const node of graph.order) {
    const cache = inputs.get(node.target.sheetId)!.cells.get(cellKey(node.target))!.cache;
    if (cache) caches.set(node.id, cache);
  }
  // A scoped calculation can change an earlier clean precedent (for example TODAY).
  // Reflag downstream cells outside the selected closure if its visible result changes.
  for (const update of updates) {
    const id = inputs.get(update.target.sheetId)!.cells.get(cellKey(update.target))!.id;
    if (!equalDto(caches.get(id), update.cache)) stale.add(graph.nodes.get(id)!);
    if (update.cache) caches.set(id, update.cache);
  }
  expand(stale, 'dependents');
  for (const node of selected) stale.delete(node);
  const generation: Generation = { inputs, graph, stale, caches };
  return { generation, updates, staleCellIds: [...stale].map(node => node.id) };
}
