import { useId, useLayoutEffect, useRef, useState } from 'react';
import {
  formatAppliesToRanges,
  parseAppliesToRanges,
  type ConditionalFormatRuleInput,
} from '../../application/conditional-format-commands';
import {
  normalizeDxfStyle,
  normalizeRulePriorities,
  type ConditionalFormatRule,
} from '../../core/conditional-format';
import { cellBorders } from '../../core/formats/borders';
import type { CellExtent, CellStyle, DocumentId, IdFactory, WorkbookDocument } from '../../core/workbook';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
import { IconSetStrip } from './ConditionalIconSvg';

function extentsIntersect(a: CellExtent, b: CellExtent): boolean {
  return (
    a.row < b.row + b.rows &&
    a.row + a.rows > b.row &&
    a.column < b.column + b.columns &&
    a.column + a.columns > b.column
  );
}

function ruleIntersectsSelection(rule: ConditionalFormatRule, areas: readonly CellExtent[]): boolean {
  return rule.appliesTo.some(area => areas.some(sel => extentsIntersect(area, sel)));
}

function describeRuleSummary(rule: ConditionalFormatRule): string {
  switch (rule.kind) {
    case 'cellIs': {
      const labels: Record<typeof rule.operator, string> = {
        equal: '=',
        notEqual: '<>',
        greaterThan: '>',
        greaterThanOrEqual: '>=',
        lessThan: '<',
        lessThanOrEqual: '<=',
        between: 'between',
        notBetween: 'not between',
      };
      if (rule.operator === 'between' || rule.operator === 'notBetween') {
        return `Cell Value ${labels[rule.operator]} ${rule.formula1} and ${rule.formula2 ?? ''}`;
      }
      return `Cell Value ${labels[rule.operator]} ${rule.formula1}`;
    }
    case 'text': {
      const labels: Record<typeof rule.operator, string> = {
        containsText: `Cell Value contains "${rule.text ?? ''}"`,
        notContainsText: `Cell Value does not contain "${rule.text ?? ''}"`,
        beginsWith: `Cell Value begins with "${rule.text ?? ''}"`,
        endsWith: `Cell Value ends with "${rule.text ?? ''}"`,
        containsBlanks: 'Blanks',
        notContainsBlanks: 'No Blanks',
        containsErrors: 'Errors',
        notContainsErrors: 'No Errors',
      };
      return labels[rule.operator];
    }
    case 'dateOccurring':
      return `Date Occurring: ${rule.timePeriod}`;
    case 'duplicateUnique':
      return rule.mode === 'duplicate' ? 'Duplicate Values' : 'Unique Values';
    case 'topBottom':
      return `${rule.bottom ? 'Bottom' : 'Top'} ${rule.rank}${rule.percent ? '%' : ''}`;
    case 'aboveAverage':
      return `${rule.equalAverage ? 'Equal or ' : ''}${rule.stdDev ? `${rule.stdDev} std dev ` : ''}${rule.above ? 'Above' : 'Below'} Average`;
    case 'formula':
      return `Formula: ${rule.formula}`;
    case 'colorScale':
      return `${rule.stops.length}-Color Scale`;
    case 'dataBar':
      return 'Data Bar';
    case 'iconSet':
      return `Icon Set (${rule.iconSet})`;
  }
}

function dxfSwatchStyle(dxf: CellStyle): Record<string, string | undefined> {
  const borders = cellBorders(dxf);
  return {
    backgroundColor: dxf.fillRgb ? `#${dxf.fillRgb}` : undefined,
    color: dxf.textRgb ? `#${dxf.textRgb}` : undefined,
    fontWeight: dxf.bold ? '700' : undefined,
    fontStyle: dxf.italic ? 'italic' : undefined,
    textDecoration: [dxf.underline ? 'underline' : '', dxf.strikethrough ? 'line-through' : ''].filter(Boolean).join(' ') || undefined,
    border: borders.top || borders.right || borders.bottom || borders.left
      ? `1px solid #${(borders.top ?? borders.right ?? borders.bottom ?? borders.left)!.rgb ?? 'E6EDF3'}`
      : undefined,
  };
}

function FormatSwatch({ rule }: { readonly rule: ConditionalFormatRule }) {
  if (rule.kind === 'colorScale') {
    const gradient = `linear-gradient(90deg, ${rule.stops.map(s => `#${s.color}`).join(', ')})`;
    return <div className="cf-manage-swatch cf-manage-bar-swatch" role="img" style={{ background: gradient }} aria-label="Color scale swatch" />;
  }
  if (rule.kind === 'dataBar') {
    const bg = rule.fillType === 'solid'
      ? `#${rule.color}`
      : `linear-gradient(90deg, #${rule.color}, rgba(255,255,255,0.12))`;
    return (
      <div
        className="cf-manage-swatch cf-manage-bar-swatch"
        role="img"
        style={{ background: bg, borderColor: rule.borderColor ? `#${rule.borderColor}` : undefined }}
        aria-label="Data bar swatch"
      />
    );
  }
  if (rule.kind === 'iconSet') {
    return (
      <div className="cf-manage-swatch cf-manage-icon-swatch" role="img" aria-label={`Icon Set ${rule.iconSet}`}>
        <IconSetStrip iconSet={rule.iconSet} reverse={Boolean(rule.reverse)} />
      </div>
    );
  }
  const clean = normalizeDxfStyle(rule.dxf);
  const empty = Object.keys(clean).length === 0;
  return (
    <div
      className={'cf-manage-swatch cf-manage-dxf-swatch' + (empty ? ' empty' : '')}
      style={empty ? undefined : dxfSwatchStyle(clean)}
    >
      {empty ? 'No Format Set' : 'AaBbCcYyZz'}
    </div>
  );
}

export function ManageRulesDialog({
  document,
  activeSheetId,
  selectionAreas,
  makeId,
  suspended = false,
  onPickRange,
  onRequestNewRule,
  onRequestEditRule,
  onCommit,
  onClose,
}: {
  readonly document: WorkbookDocument;
  readonly activeSheetId: DocumentId;
  readonly selectionAreas: readonly CellExtent[];
  readonly makeId: IdFactory;
  readonly suspended?: boolean;
  readonly onPickRange: (sheetId: DocumentId, currentValue: string, onPicked: (expr: string) => void) => void;
  readonly onRequestNewRule: (sheetId: DocumentId, areas: readonly CellExtent[], onCreated: (input: ConditionalFormatRuleInput) => void) => void;
  readonly onRequestEditRule: (sheetId: DocumentId, rule: ConditionalFormatRule, onUpdated: (input: ConditionalFormatRuleInput) => void) => void;
  readonly onCommit: (updates: ReadonlyMap<DocumentId, readonly ConditionalFormatRule[]>) => void;
  readonly onClose: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  const [scope, setScope] = useState<string>('selection');
  const [stagedBySheet, setStagedBySheet] = useState<Map<DocumentId, readonly ConditionalFormatRule[]>>(() => {
    const map = new Map<DocumentId, readonly ConditionalFormatRule[]>();
    for (const s of document.sheets) {
      map.set(s.id, normalizeRulePriorities(s.conditionalFormats ?? []));
    }
    return map;
  });
  const [dirtySheets, setDirtySheets] = useState<Set<DocumentId>>(() => new Set());
  const [appliesToDrafts, setAppliesToDrafts] = useState<Record<DocumentId, string>>({});
  const [selectedRuleId, setSelectedRuleId] = useState<DocumentId | undefined>(() => {
    const initialRules = document.sheets.find(s => s.id === activeSheetId)?.conditionalFormats ?? [];
    return initialRules.find(r => ruleIntersectsSelection(r, selectionAreas))?.id ?? initialRules[0]?.id;
  });
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (suspended) {
      if (dialog.open) dialog.close();
      return;
    }
    if (!dialog.open) dialog.showModal();
  }, [suspended]);

  const targetSheetId = scope === 'selection' ? activeSheetId : scope;
  const targetRules = stagedBySheet.get(targetSheetId) ?? [];
  const visibleRules = scope === 'selection'
    ? targetRules.filter(rule => ruleIntersectsSelection(rule, selectionAreas))
    : targetRules;
  const selectedRule = visibleRules.find(r => r.id === selectedRuleId);
  const selectedVisibleIndex = selectedRule ? visibleRules.indexOf(selectedRule) : -1;
  const isDirty = dirtySheets.size > 0 || Object.keys(appliesToDrafts).length > 0;

  function markSheetRules(sheetId: DocumentId, nextRules: readonly ConditionalFormatRule[]) {
    const renumbered = nextRules.map((rule, index) =>
      rule.priority === index + 1 ? rule : { ...rule, priority: index + 1 },
    );
    setStagedBySheet(prev => {
      const next = new Map(prev);
      next.set(sheetId, renumbered);
      return next;
    });
    setDirtySheets(prev => {
      const next = new Set(prev);
      next.add(sheetId);
      return next;
    });
    setError('');
  }

  function resolveAppliesToDraft(sheetId: DocumentId, ruleId: DocumentId, rawText: string): boolean {
    try {
      const parsed = parseAppliesToRanges(document, sheetId, rawText);
      const current = stagedBySheet.get(sheetId) ?? [];
      const next = current.map(r => (r.id === ruleId ? { ...r, appliesTo: parsed } : r));
      markSheetRules(sheetId, next);
      setAppliesToDrafts(prev => {
        const copy = { ...prev };
        delete copy[ruleId];
        return copy;
      });
      return true;
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Invalid Applies to range reference.');
      return false;
    }
  }

  function handleMove(direction: -1 | 1) {
    if (!selectedRule || selectedVisibleIndex < 0) return;
    const neighborVisible = visibleRules[selectedVisibleIndex + direction];
    if (!neighborVisible) return;
    const full = [...targetRules];
    const idxA = full.findIndex(r => r.id === selectedRule.id);
    const idxB = full.findIndex(r => r.id === neighborVisible.id);
    if (idxA < 0 || idxB < 0) return;
    const temp = full[idxA]!;
    full[idxA] = full[idxB]!;
    full[idxB] = temp;
    markSheetRules(targetSheetId, full);
  }

  function handleDeleteSelected() {
    if (!selectedRule) return;
    const nextVisible = visibleRules.filter(r => r.id !== selectedRule.id);
    const fallbackId = nextVisible[Math.min(selectedVisibleIndex, Math.max(0, nextVisible.length - 1))]?.id;
    markSheetRules(targetSheetId, targetRules.filter(r => r.id !== selectedRule.id));
    setAppliesToDrafts(prev => {
      const copy = { ...prev };
      delete copy[selectedRule.id];
      return copy;
    });
    setSelectedRuleId(fallbackId);
  }

  function handleDuplicateSelected() {
    if (!selectedRule) return;
    const idx = targetRules.findIndex(r => r.id === selectedRule.id);
    if (idx < 0) return;
    const duplicate: ConditionalFormatRule = {
      ...selectedRule,
      id: makeId(),
    };
    const next = [
      ...targetRules.slice(0, idx + 1),
      duplicate,
      ...targetRules.slice(idx + 1),
    ];
    markSheetRules(targetSheetId, next);
    setSelectedRuleId(duplicate.id);
  }

  function handleNewRule() {
    const defaultAreas = targetSheetId === activeSheetId && selectionAreas.length > 0
      ? selectionAreas
      : [{ row: 1, column: 1, rows: 1, columns: 1 }];
    onRequestNewRule(targetSheetId, defaultAreas, input => {
      const created = {
        ...input,
        id: makeId(),
        priority: 1,
      } as ConditionalFormatRule;
      markSheetRules(targetSheetId, [created, ...targetRules]);
      setSelectedRuleId(created.id);
    });
  }

  function handleEditRule() {
    if (!selectedRule) return;
    const editingRule = selectedRule;
    onRequestEditRule(targetSheetId, editingRule, input => {
      const updated = {
        ...input,
        id: editingRule.id,
        priority: editingRule.priority,
      } as ConditionalFormatRule;
      markSheetRules(
        targetSheetId,
        targetRules.map(r => (r.id === editingRule.id ? updated : r)),
      );
      setSelectedRuleId(editingRule.id);
    });
  }

  function commitAllPending(): Map<DocumentId, readonly ConditionalFormatRule[]> | undefined {
    const working = new Map<DocumentId, ConditionalFormatRule[]>();
    for (const [sid, rules] of stagedBySheet) {
      working.set(sid, [...rules]);
    }
    const nextDirty = new Set(dirtySheets);
    for (const [ruleId, rawText] of Object.entries(appliesToDrafts)) {
      let ownerSheetId: DocumentId | undefined;
      for (const [sid, rules] of working) {
        if (rules.some(r => r.id === ruleId)) {
          ownerSheetId = sid;
          break;
        }
      }
      if (!ownerSheetId) continue;
      try {
        const parsed = parseAppliesToRanges(document, ownerSheetId, rawText);
        working.set(
          ownerSheetId,
          working.get(ownerSheetId)!.map(r => (r.id === ruleId ? { ...r, appliesTo: parsed } : r)),
        );
        nextDirty.add(ownerSheetId);
      } catch (err) {
        setError(err instanceof Error ? err.message : 'Invalid Applies to range reference.');
        return undefined;
      }
    }
    setAppliesToDrafts({});
    setStagedBySheet(new Map([...working].map(([sid, rules]) => [sid, normalizeRulePriorities(rules)])));

    const updates = new Map<DocumentId, readonly ConditionalFormatRule[]>();
    for (const sid of nextDirty) {
      updates.set(sid, normalizeRulePriorities(working.get(sid) ?? []));
    }
    if (updates.size > 0) {
      onCommit(updates);
    }
    setDirtySheets(new Set());
    setError('');
    return updates;
  }

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog cf-manage-dialog"
      aria-labelledby={titleId}
      onCancel={event => {
        event.preventDefault();
        if (!suspended) onClose();
      }}
    >
      <div className="cf-manage-body">
        <DialogTitleBar>
          <h2 id={titleId}>Conditional Formatting Rules Manager</h2>
          <button type="button" className="format-dialog-close" aria-label="Close Conditional Formatting Rules Manager" onClick={onClose}>×</button>
        </DialogTitleBar>

        <div className="cf-manage-content">
          <div className="cf-manage-scope-row">
            <label htmlFor={titleId + '-scope'}>Show formatting rules for:</label>
            <select
              id={titleId + '-scope'}
              aria-label="Show formatting rules for"
              value={scope}
              onChange={e => {
                const nextScope = e.target.value;
                setScope(nextScope);
                setError('');
                const nextSheetId = nextScope === 'selection' ? activeSheetId : nextScope;
                const nextRules = stagedBySheet.get(nextSheetId) ?? [];
                const nextVisible = nextScope === 'selection'
                  ? nextRules.filter(r => ruleIntersectsSelection(r, selectionAreas))
                  : nextRules;
                setSelectedRuleId(nextVisible[0]?.id);
              }}
            >
              <option value="selection">Current Selection</option>
              <option value={activeSheetId}>This Worksheet</option>
              {document.sheets
                .filter(s => s.id !== activeSheetId)
                .map(s => (
                  <option key={s.id} value={s.id}>{s.name}</option>
                ))}
            </select>
          </div>

          <div className="cf-manage-toolbar" role="toolbar" aria-label="Conditional formatting rule actions">
            <button type="button" className="name-manager-btn" onClick={handleNewRule}>New Rule...</button>
            <button type="button" className="name-manager-btn" disabled={!selectedRule} onClick={handleEditRule}>Edit Rule...</button>
            <button type="button" className="name-manager-btn" disabled={!selectedRule} onClick={handleDeleteSelected}>Delete Rule</button>
            <button type="button" className="name-manager-btn" disabled={!selectedRule} onClick={handleDuplicateSelected}>Duplicate Rule</button>
            <button
              type="button"
              className="name-manager-btn cf-move-btn"
              aria-label="Move Up"
              title="Move Up"
              disabled={!selectedRule || selectedVisibleIndex <= 0}
              onClick={() => handleMove(-1)}
            >
              ↑
            </button>
            <button
              type="button"
              className="name-manager-btn cf-move-btn"
              aria-label="Move Down"
              title="Move Down"
              disabled={!selectedRule || selectedVisibleIndex < 0 || selectedVisibleIndex >= visibleRules.length - 1}
              onClick={() => handleMove(1)}
            >
              ↓
            </button>
          </div>

          <div className="cf-manage-table-wrap" role="region" aria-label="Conditional formatting rules">
            {visibleRules.length === 0 ? (
              <p className="cf-summary-empty">
                {scope === 'selection'
                  ? 'No conditional formatting rules apply to the current selection.'
                  : 'No conditional formatting rules on this worksheet.'}
              </p>
            ) : (
              <table className="cf-manage-table">
                <thead>
                  <tr>
                    <th>Rule (applied in order shown)</th>
                    <th>Format</th>
                    <th>Applies to</th>
                    <th>Stop If True</th>
                  </tr>
                </thead>
                <tbody>
                  {visibleRules.map(rule => {
                    const selected = rule.id === selectedRule?.id;
                    const supportsStop = rule.kind !== 'colorScale' && rule.kind !== 'dataBar' && rule.kind !== 'iconSet';
                    const appliesText = appliesToDrafts[rule.id] ?? formatAppliesToRanges(rule.appliesTo);
                    return (
                      <tr
                        key={rule.id}
                        aria-selected={selected}
                        className={selected ? 'selected' : ''}
                        onClick={() => setSelectedRuleId(rule.id)}
                        onDoubleClick={() => {
                          setSelectedRuleId(rule.id);
                          onRequestEditRule(targetSheetId, rule, input => {
                            const updated = {
                              ...input,
                              id: rule.id,
                              priority: rule.priority,
                            } as ConditionalFormatRule;
                            markSheetRules(
                              targetSheetId,
                              targetRules.map(r => (r.id === rule.id ? updated : r)),
                            );
                          });
                        }}
                      >
                        <td>{describeRuleSummary(rule)}</td>
                        <td><FormatSwatch rule={rule} /></td>
                        <td>
                          <div className="range-input-row cf-manage-applies-row" onClick={e => e.stopPropagation()}>
                            <input
                              type="text"
                              aria-label={'Applies to for ' + describeRuleSummary(rule)}
                              value={appliesText}
                              onChange={e => {
                                const val = e.target.value;
                                setAppliesToDrafts(prev => ({ ...prev, [rule.id]: val }));
                                setError('');
                              }}
                              onBlur={() => {
                                const pending = appliesToDrafts[rule.id];
                                if (pending !== undefined) {
                                  resolveAppliesToDraft(targetSheetId, rule.id, pending);
                                }
                              }}
                            />
                            <button
                              type="button"
                              className="range-pick-btn"
                              aria-label={'Pick Applies to range for ' + describeRuleSummary(rule)}
                              onClick={() => {
                                onPickRange(targetSheetId, appliesText, expr => {
                                  resolveAppliesToDraft(targetSheetId, rule.id, expr);
                                });
                              }}
                            >
                              ...
                            </button>
                          </div>
                        </td>
                        <td className="cf-manage-stop-cell" onClick={e => e.stopPropagation()}>
                          <input
                            type="checkbox"
                            aria-label={'Stop If True for ' + describeRuleSummary(rule)}
                            checked={Boolean(rule.stopIfTrue)}
                            disabled={!supportsStop}
                            onChange={e => {
                              const checked = e.target.checked;
                              const next = targetRules.map(r => {
                                if (r.id !== rule.id) return r;
                                if (checked) return { ...r, stopIfTrue: true };
                                const { stopIfTrue: _removed, ...rest } = r;
                                return rest as ConditionalFormatRule;
                              });
                              markSheetRules(targetSheetId, next);
                            }}
                          />
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </div>

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>

        <div className="dialog-actions">
          <button
            type="button"
            className="cf-primary-btn"
            onClick={() => {
              if (!isDirty) {
                onClose();
                return;
              }
              if (commitAllPending()) onClose();
            }}
          >
            OK
          </button>
          <button type="button" onClick={onClose}>Cancel</button>
          <button
            type="button"
            disabled={!isDirty}
            onClick={() => {
              commitAllPending();
            }}
          >
            Apply
          </button>
        </div>
      </div>
    </dialog>
  );
}
