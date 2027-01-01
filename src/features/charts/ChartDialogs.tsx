import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  chartCategoryOf,
  type ChartDocument,
  type ChartHiddenEmptyMode,
  type ChartSeries,
} from '../../core/chart';
import { formatCellValue } from '../../core/formats/cell-format';
import { findCell, isChartSheet, resolvedCellStyle, documentLimits, type DocumentId, type IdFactory, type SheetDocument, type WorkbookDocument } from '../../core/workbook';
import { ordinalNameKey } from '../../core/workbook-validation';
import { nextChartSheetName, type ChartUpdatePatch } from '../../application/chart-commands';
import {
  inferChartSeriesFromSource,
  parseInlineNumericArray,
  resolveChartData,
  resolveFormulaAreas,
  transposeChartSeries,
} from '../../charts/chart-data';
import { DialogActions, ModalDialog } from '../dialogs';

export type SelectDataPickTarget =
  | 'chartRange'
  | 'seriesName'
  | 'seriesValues'
  | 'seriesX'
  | 'seriesSize'
  | 'axisLabels';

function describeSeriesNamePreview(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  draft: string,
): { readonly text: string; readonly empty: boolean } {
  const trimmed = draft.trim();
  if (!trimmed) return { text: 'Select Range', empty: true };
  if (!trimmed.startsWith('=')) return { text: `= ${trimmed}`, empty: false };
  const areas = resolveFormulaAreas(document, fallbackSheetId, trimmed);
  const first = areas[0];
  if (first) {
    const sheet = document.sheets.find(s => s.id === first.sheetId);
    if (sheet) {
      const pt = { row: first.row, column: first.column };
      const cell = findCell(sheet, pt);
      const style = resolvedCellStyle(sheet, pt, cell);
      const formatted = formatCellValue(cell, style?.numberFormat).text;
      return { text: `= ${formatted}`, empty: false };
    }
  }
  return { text: `= ${trimmed.slice(1)}`, empty: false };
}

function describeSeriesValuesPreview(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  draft: string,
): { readonly text: string; readonly empty: boolean } {
  const trimmed = draft.trim();
  if (!trimmed) return { text: 'Select Range', empty: true };
  const inline = parseInlineNumericArray(trimmed);
  if (inline) {
    const items = inline.map(v => (v === null ? '' : String(v)));
    const joined = items.join(', ');
    return {
      text: `= ${joined.length > 32 ? joined.slice(0, 32) + '...' : joined}`,
      empty: false,
    };
  }
  const areas = resolveFormulaAreas(document, fallbackSheetId, trimmed);
  if (areas.length > 0) {
    const values: string[] = [];
    for (const area of areas) {
      const sheet = document.sheets.find(s => s.id === area.sheetId);
      if (!sheet) continue;
      for (let r = area.row; r < area.row + area.rows && values.length < 8; r++) {
        for (let c = area.column; c < area.column + area.columns && values.length < 8; c++) {
          const pt = { row: r, column: c };
          const cell = findCell(sheet, pt);
          const style = resolvedCellStyle(sheet, pt, cell);
          values.push(formatCellValue(cell, style?.numberFormat).text || '0');
        }
      }
    }
    const joined = values.join(', ');
    return {
      text: `= ${joined.length > 32 ? joined.slice(0, 32) + '...' : joined}`,
      empty: false,
    };
  }
  return { text: `= ${trimmed.replace(/^=/, '')}`, empty: false };
}

function EditSeriesDialog({
  document,
  sheetId,
  isScatter,
  isBubble,
  suspended,
  nameDraft,
  valuesDraft,
  xDraft,
  sizeDraft,
  onChangeName,
  onChangeValues,
  onChangeX,
  onChangeSize,
  onPickRange,
  onSubmit,
  onCancel,
}: {
  readonly document: WorkbookDocument;
  readonly sheetId: DocumentId;
  readonly isScatter: boolean;
  readonly isBubble: boolean;
  readonly suspended: boolean;
  readonly nameDraft: string;
  readonly valuesDraft: string;
  readonly xDraft: string;
  readonly sizeDraft: string;
  readonly onChangeName: (value: string) => void;
  readonly onChangeValues: (value: string) => void;
  readonly onChangeX: (value: string) => void;
  readonly onChangeSize: (value: string) => void;
  readonly onPickRange: (target: SelectDataPickTarget, currentRange: string) => void;
  readonly onSubmit: () => void;
  readonly onCancel: () => void;
}) {
  const nameId = useId();
  const valuesId = useId();
  const xId = useId();
  const sizeId = useId();

  const namePreview = describeSeriesNamePreview(document, sheetId, nameDraft);
  const valuesPreview = describeSeriesValuesPreview(document, sheetId, valuesDraft);
  const xPreview = describeSeriesValuesPreview(document, sheetId, xDraft);
  const sizePreview = describeSeriesValuesPreview(document, sheetId, sizeDraft);

  return (
    <ModalDialog
      title="Edit Series"
      className="edit-series-dialog"
      suspended={suspended}
      deferShowModal
      stopCancelPropagation
      stopSubmitPropagation
      onSubmit={event => {
        event.preventDefault();
        onSubmit();
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <div className="edit-series-fields">
          <div className="edit-series-field">
            <label htmlFor={nameId}>Series name:</label>
            <div className="edit-series-input-row">
              <div className="edit-series-input-wrap">
                <input
                  id={nameId}
                  type="text"
                  value={nameDraft}
                  onChange={e => onChangeName(e.currentTarget.value)}
                />
                <button
                  type="button"
                  className="select-data-pick-btn"
                  aria-label="Select series name range on worksheet"
                  title="Select range on worksheet"
                  onClick={() => onPickRange('seriesName', nameDraft)}
                >
                  ...
                </button>
              </div>
              <span className={'edit-series-preview' + (namePreview.empty ? ' empty' : '')}>
                {namePreview.text}
              </span>
            </div>
          </div>

          {isScatter && (
            <div className="edit-series-field">
              <label htmlFor={xId}>Series X values:</label>
              <div className="edit-series-input-row">
                <div className="edit-series-input-wrap">
                  <input
                    id={xId}
                    type="text"
                    value={xDraft}
                    onChange={e => onChangeX(e.currentTarget.value)}
                  />
                  <button
                    type="button"
                    className="select-data-pick-btn"
                    aria-label="Select series X values range on worksheet"
                    title="Select range on worksheet"
                    onClick={() => onPickRange('seriesX', xDraft)}
                  >
                    ...
                  </button>
                </div>
                <span className={'edit-series-preview' + (xPreview.empty ? ' empty' : '')}>
                  {xPreview.text}
                </span>
              </div>
            </div>
          )}

          <div className="edit-series-field">
            <label htmlFor={valuesId}>{isScatter ? 'Series Y values:' : 'Series values:'}</label>
            <div className="edit-series-input-row">
              <div className="edit-series-input-wrap">
                <input
                  id={valuesId}
                  type="text"
                  value={valuesDraft}
                  onChange={e => onChangeValues(e.currentTarget.value)}
                />
                <button
                  type="button"
                  className="select-data-pick-btn"
                  aria-label="Select series values range on worksheet"
                  title="Select range on worksheet"
                  onClick={() => onPickRange('seriesValues', valuesDraft)}
                >
                  ...
                </button>
              </div>
              <span className={'edit-series-preview' + (valuesPreview.empty ? ' empty' : '')}>
                {valuesPreview.text}
              </span>
            </div>
          </div>

          {isBubble && (
            <div className="edit-series-field">
              <label htmlFor={sizeId}>Series bubble size:</label>
              <div className="edit-series-input-row">
                <div className="edit-series-input-wrap">
                  <input
                    id={sizeId}
                    type="text"
                    value={sizeDraft}
                    onChange={e => onChangeSize(e.currentTarget.value)}
                  />
                  <button
                    type="button"
                    className="select-data-pick-btn"
                    aria-label="Select series bubble size range on worksheet"
                    title="Select range on worksheet"
                    onClick={() => onPickRange('seriesSize', sizeDraft)}
                  >
                    ...
                  </button>
                </div>
                <span className={'edit-series-preview' + (sizePreview.empty ? ' empty' : '')}>
                  {sizePreview.text}
                </span>
              </div>
            </div>
          )}
        </div>
    </ModalDialog>
  );
}

function SwitchArrowLeft() {
  return (
    <svg width="42" height="22" viewBox="0 0 42 22" aria-hidden="true" className="select-data-arrow">
      <path d="M38 6 H14 Q8 6 8 12 V17 M4 13 L8 18 L12 13" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function SwitchArrowRight() {
  return (
    <svg width="42" height="22" viewBox="0 0 42 22" aria-hidden="true" className="select-data-arrow">
      <path d="M4 6 H28 Q34 6 34 12 V17 M30 13 L34 18 L38 13" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

export function SelectDataDialog({
  document,
  chart,
  makeId,
  suspended,
  pickedRange,
  onConsumePickedRange,
  onPickRange,
  onSubmit,
  onCancel,
}: {
  readonly document: WorkbookDocument;
  readonly chart: ChartDocument;
  readonly makeId: IdFactory;
  readonly suspended: boolean;
  readonly pickedRange?: { readonly target: SelectDataPickTarget; readonly range: string } | undefined;
  readonly onConsumePickedRange?: () => void;
  readonly onPickRange: (target: SelectDataPickTarget, currentRange: string) => void;
  readonly onSubmit: (patch: ChartUpdatePatch) => void;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const rangeInputId = useId();
  const initialRange = chart.source.kind === 'range' ? chart.source.formula : '';
  const [rangeText, setRangeText] = useState(initialRange);
  const [seriesBy, setSeriesBy] = useState<'columns' | 'rows'>(chart.seriesBy);
  const [series, setSeries] = useState<readonly ChartSeries[]>(chart.series);
  const [selectedIdx, setSelectedIdx] = useState<number>(0);
  const [hiddenCats, setHiddenCats] = useState<ReadonlySet<number>>(
    () => new Set(chart.hiddenCategories ?? []),
  );
  const [hiddenEmptyMode, setHiddenEmptyMode] = useState<ChartHiddenEmptyMode>(chart.hiddenEmptyMode);
  const [showHiddenCells, setShowHiddenCells] = useState<boolean>(chart.showHiddenCells);

  const [editSeriesIdx, setEditSeriesIdx] = useState<number | 'new' | undefined>(undefined);
  const [seriesNameDraft, setSeriesNameDraft] = useState('');
  const [seriesValuesDraft, setSeriesValuesDraft] = useState('');
  const [seriesXDraft, setSeriesXDraft] = useState('');
  const [seriesSizeDraft, setSeriesSizeDraft] = useState('');

  const [editCatOpen, setEditCatOpen] = useState(false);
  const [catRefDraft, setCatRefDraft] = useState(chart.series[0]?.categoriesRef ?? '');
  const [hiddenCellsOpen, setHiddenCellsOpen] = useState(false);

  const hiddenCellsBtnRef = useRef<HTMLButtonElement>(null);
  const wasHiddenCellsOpen = useRef(false);
  const lastInferredRangeRef = useRef(initialRange.trim());

  useLayoutEffect(() => {
    if (suspended || hiddenCellsOpen) {
      if (hiddenCellsOpen) wasHiddenCellsOpen.current = true;
      return;
    }
    if (wasHiddenCellsOpen.current) {
      wasHiddenCellsOpen.current = false;
      hiddenCellsBtnRef.current?.focus();
    }
  }, [suspended, hiddenCellsOpen]);

  useEffect(() => {
    if (!pickedRange) return;
    const trimmed = pickedRange.range.trim();
    const normalized = trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
    switch (pickedRange.target) {
      case 'chartRange':
        setRangeText(normalized);
        reinferFromRange(normalized, seriesBy);
        break;
      case 'seriesName':
        setSeriesNameDraft(normalized);
        break;
      case 'seriesValues':
        setSeriesValuesDraft(normalized);
        break;
      case 'seriesX':
        setSeriesXDraft(normalized);
        break;
      case 'seriesSize':
        setSeriesSizeDraft(normalized);
        break;
      case 'axisLabels':
        setCatRefDraft(normalized);
        break;
    }
    onConsumePickedRange?.();
  }, [pickedRange]);

  const isScatter = chartCategoryOf(chart.chartType) === 'scatter';
  const isBubble = chart.chartType === 'bubble';

  // Omit hiddenCategories when previewing inside the dialog so unchecked categories remain visible to toggle back on
  const previewData = useMemo(() => {
    const { hiddenCategories: _hc, ...chartBase } = chart;
    const previewChart: ChartDocument = {
      ...chartBase,
      source: chart.source.kind === 'range' && rangeText.trim()
        ? { kind: 'range', formula: rangeText.trim().startsWith('=') ? rangeText.trim() : `=${rangeText.trim()}` }
        : chart.source,
      seriesBy,
      series,
      hiddenEmptyMode,
      showHiddenCells,
    };
    return resolveChartData(document, previewChart);
  }, [document, chart, rangeText, seriesBy, series, hiddenEmptyMode, showHiddenCells]);

  function reinferFromRange(formula: string, nextOrientation: 'columns' | 'rows') {
    const clean = formula.trim();
    if (!clean) return;
    lastInferredRangeRef.current = clean;
    const normalized = clean.startsWith('=') ? clean : `=${clean}`;
    const inferred = inferChartSeriesFromSource(
      document,
      { kind: 'range', formula: normalized },
      chart.placement.sheetId,
      chart.chartType,
      nextOrientation,
    );
    if (inferred.series.length > 0) {
      setSeriesBy(inferred.seriesBy);
      setSeries(inferred.series.map((s, idx) => ({ id: series[idx]?.id ?? makeId(), ...s })));
      setCatRefDraft(inferred.series[0]?.categoriesRef ?? '');
      setHiddenCats(new Set());
      setSelectedIdx(0);
    }
  }

  function openEditSeries(idx: number | 'new') {
    if (idx === 'new') {
      setSeriesNameDraft('');
      setSeriesValuesDraft('={1}');
      setSeriesXDraft('');
      setSeriesSizeDraft('');
    } else {
      const target = series[idx];
      if (!target) return;
      setSeriesNameDraft(target.nameRef ?? target.name ?? '');
      setSeriesValuesDraft(target.valuesRef);
      setSeriesXDraft(target.xValuesRef ?? '');
      setSeriesSizeDraft(target.bubbleSizesRef ?? '');
    }
    setEditSeriesIdx(idx);
  }

  function saveEditSeries() {
    const val = seriesValuesDraft.trim();
    if (!val) return;
    const normalizedVal = val.startsWith('=') ? val : `=${val}`;
    const rawName = seriesNameDraft.trim();
    const isRefName = rawName.startsWith('=');
    const xVal = seriesXDraft.trim();
    const sVal = seriesSizeDraft.trim();

    if (editSeriesIdx === 'new') {
      const created: ChartSeries = {
        id: makeId(),
        ...(rawName ? (isRefName ? { nameRef: rawName } : { name: rawName }) : { name: `Series ${series.length + 1}` }),
        ...(catRefDraft.trim() && { categoriesRef: catRefDraft.trim() }),
        valuesRef: normalizedVal,
        ...(xVal && { xValuesRef: xVal.startsWith('=') ? xVal : `=${xVal}` }),
        ...(sVal && { bubbleSizesRef: sVal.startsWith('=') ? sVal : `=${sVal}` }),
      };
      setSeries([...series, created]);
      setSelectedIdx(series.length);
    } else if (typeof editSeriesIdx === 'number') {
      setSeries(series.map((item, i) => {
        if (i !== editSeriesIdx) return item;
        const { name: _n, nameRef: _nr, xValuesRef: _x, bubbleSizesRef: _b, ...rest } = item;
        return {
          ...rest,
          ...(rawName ? (isRefName ? { nameRef: rawName } : { name: rawName }) : {}),
          valuesRef: normalizedVal,
          ...(xVal && { xValuesRef: xVal.startsWith('=') ? xVal : `=${xVal}` }),
          ...(sVal && { bubbleSizesRef: sVal.startsWith('=') ? sVal : `=${sVal}` }),
        };
      }));
    }
    setEditSeriesIdx(undefined);
  }

  function moveSeries(delta: -1 | 1) {
    const target = selectedIdx + delta;
    if (target < 0 || target >= series.length) return;
    const copy = [...series];
    const [removed] = copy.splice(selectedIdx, 1);
    copy.splice(target, 0, removed!);
    setSeries(copy);
    setSelectedIdx(target);
  }

  return (
    <>
      <ModalDialog
        title="Select Data Source"
        className="select-data-dialog"
        bodyClassName="select-data-body"
        size="lg"
        dialogRef={dialogRef}
        suspended={suspended || hiddenCellsOpen}
        onSubmit={event => {
          event.preventDefault();
          const clean = rangeText.trim();
          const sortedHidden = [...hiddenCats].sort((a, b) => a - b);
          onSubmit({
            ...(chart.source.kind === 'range' && clean && {
              source: { kind: 'range', formula: clean.startsWith('=') ? clean : `=${clean}` },
            }),
            seriesBy,
            series,
            hiddenCategories: sortedHidden.length > 0 ? sortedHidden : undefined,
            hiddenEmptyMode,
            showHiddenCells,
          });
        }}
        onCancel={onCancel}
        footer={
          <DialogActions
            leftSlot={
              <button ref={hiddenCellsBtnRef} type="button" onClick={() => setHiddenCellsOpen(true)}>
                Hidden and Empty Cells
              </button>
            }
            onCancel={onCancel}
          />
        }
      >

        {chart.source.kind === 'range' && (
          <div className="pivot-dialog-range-row">
            <label htmlFor={rangeInputId}>Chart data range:</label>
            <input
              id={rangeInputId}
              type="text"
              value={rangeText}
              onChange={event => setRangeText(event.currentTarget.value)}
              onBlur={() => {
                if (rangeText.trim() !== lastInferredRangeRef.current) {
                  reinferFromRange(rangeText, seriesBy);
                }
              }}
            />
            <button
              type="button"
              className="select-data-pick-btn"
              onClick={() => onPickRange('chartRange', rangeText)}
              title="Select range on worksheet"
              aria-label="Select chart data range on worksheet"
            >
              ...
            </button>
          </div>
        )}

        <div className="select-data-switch-row">
          <SwitchArrowLeft />
          <button
            type="button"
            className="select-data-switch-btn"
            disabled={chart.source.kind !== 'range'}
            onClick={() => {
              const nextOrientation = seriesBy === 'columns' ? 'rows' : 'columns';
              const cleanRange = rangeText.trim();
              const fallbackSource = chart.source.kind === 'range' && cleanRange
                ? { kind: 'range' as const, formula: cleanRange.startsWith('=') ? cleanRange : `=${cleanRange}` }
                : chart.source;
              const transposed = transposeChartSeries(
                document,
                chart.placement.sheetId,
                series,
                nextOrientation,
                chart.chartType,
                fallbackSource,
              );
              setSeriesBy(transposed.seriesBy);
              if (transposed.series.length > 0) {
                setSeries(transposed.series.map((s, idx) => ({ id: series[idx]?.id ?? makeId(), ...s })));
                setCatRefDraft(transposed.series[0]?.categoriesRef ?? '');
                setHiddenCats(new Set());
                setSelectedIdx(0);
              }
            }}
          >
            Switch Row/Column
          </button>
          <SwitchArrowRight />
        </div>

        <div className="select-data-columns">
          <div className="select-data-box">
            <div className="select-data-box-title">Legend Entries (Series)</div>
            <div className="select-data-box-actions">
              <button type="button" onClick={() => openEditSeries('new')}>+ Add</button>
              <button type="button" disabled={series.length === 0} onClick={() => openEditSeries(selectedIdx)}>✎ Edit</button>
              <button
                type="button"
                disabled={series.length <= 1}
                onClick={() => {
                  const next = series.filter((_, i) => i !== selectedIdx);
                  setSeries(next);
                  setSelectedIdx(Math.max(0, Math.min(selectedIdx, next.length - 1)));
                }}
              >
                ✕ Remove
              </button>
              <button type="button" aria-label="Move series up" disabled={selectedIdx <= 0} onClick={() => moveSeries(-1)}>▲</button>
              <button type="button" aria-label="Move series down" disabled={selectedIdx >= series.length - 1} onClick={() => moveSeries(1)}>▼</button>
            </div>
            <div className="select-data-listbox" role="listbox" aria-label="Legend Entries (Series)">
              {series.map((s, idx) => {
                const resolved = previewData.series[idx];
                const label = resolved?.name || s.name || `Series ${idx + 1}`;
                return (
                  <div
                    key={s.id}
                    role="option"
                    aria-selected={selectedIdx === idx}
                    className={'select-data-list-item' + (selectedIdx === idx ? ' selected' : '')}
                    onClick={() => setSelectedIdx(idx)}
                  >
                    <input
                      type="checkbox"
                      aria-label={`Show ${label}`}
                      checked={!s.hidden}
                      onChange={event => {
                        const show = event.currentTarget.checked;
                        setSeries(series.map((entry, i) => {
                          if (i !== idx) return entry;
                          if (!show) return { ...entry, hidden: true };
                          const { hidden: _h, ...rest } = entry;
                          return rest;
                        }));
                      }}
                    />
                    <span>{label}</span>
                  </div>
                );
              })}
            </div>
          </div>

          <div className="select-data-box">
            <div className="select-data-box-title">Horizontal (Category) Axis Labels</div>
            <div className="select-data-box-actions">
              <button
                type="button"
                onClick={() => {
                  setCatRefDraft(series[0]?.categoriesRef ?? '');
                  setEditCatOpen(open => !open);
                }}
              >
                ✎ Edit
              </button>
            </div>
            {editCatOpen && (
              <div className="select-data-inline-editor">
                <label>
                  <span>Axis label range:</span>
                  <div className="edit-series-input-wrap">
                    <input
                      type="text"
                      value={catRefDraft}
                      onChange={event => setCatRefDraft(event.currentTarget.value)}
                      placeholder="=Sheet1!$A$2:$A$5"
                    />
                    <button
                      type="button"
                      className="select-data-pick-btn"
                      aria-label="Select axis label range on worksheet"
                      title="Select range on worksheet"
                      onClick={() => onPickRange('axisLabels', catRefDraft)}
                    >
                      ...
                    </button>
                  </div>
                </label>
                <div className="select-data-inline-btns">
                  <button
                    type="button"
                    onClick={() => {
                      const clean = catRefDraft.trim();
                      const norm = clean ? (clean.startsWith('=') ? clean : `=${clean}`) : undefined;
                      setSeries(series.map(entry => {
                        const { categoriesRef: _prev, ...rest } = entry;
                        return norm ? { ...rest, categoriesRef: norm } : rest;
                      }));
                      setEditCatOpen(false);
                    }}
                  >
                    Apply
                  </button>
                  <button type="button" onClick={() => setEditCatOpen(false)}>Close</button>
                </div>
              </div>
            )}
            <div className="select-data-listbox" role="list" aria-label="Horizontal Axis Labels">
              {previewData.categories.map((cat, idx) => (
                <label key={idx} role="listitem" className="select-data-list-item">
                  <input
                    type="checkbox"
                    aria-label={`Show category ${cat}`}
                    checked={!hiddenCats.has(idx)}
                    onChange={event => {
                      const next = new Set(hiddenCats);
                      if (event.currentTarget.checked) next.delete(idx);
                      else next.add(idx);
                      setHiddenCats(next);
                    }}
                  />
                  <span>{cat}</span>
                </label>
              ))}
            </div>
          </div>
        </div>
      </ModalDialog>

      {hiddenCellsOpen && (
        <ChartHiddenEmptyCellsDialog
          mode={hiddenEmptyMode}
          showHidden={showHiddenCells}
          onSubmit={(nextMode, nextShowHidden) => {
            setHiddenEmptyMode(nextMode);
            setShowHiddenCells(nextShowHidden);
            setHiddenCellsOpen(false);
          }}
          onCancel={() => setHiddenCellsOpen(false)}
        />
      )}

      {editSeriesIdx !== undefined && (
        <EditSeriesDialog
          document={document}
          sheetId={chart.placement.sheetId}
          isScatter={isScatter}
          isBubble={isBubble}
          suspended={suspended}
          nameDraft={seriesNameDraft}
          valuesDraft={seriesValuesDraft}
          xDraft={seriesXDraft}
          sizeDraft={seriesSizeDraft}
          onChangeName={setSeriesNameDraft}
          onChangeValues={setSeriesValuesDraft}
          onChangeX={setSeriesXDraft}
          onChangeSize={setSeriesSizeDraft}
          onPickRange={onPickRange}
          onSubmit={saveEditSeries}
          onCancel={() => setEditSeriesIdx(undefined)}
        />
      )}
    </>
  );
}

function ChartHiddenEmptyCellsDialog({
  mode,
  showHidden,
  onSubmit,
  onCancel,
}: {
  readonly mode: ChartHiddenEmptyMode;
  readonly showHidden: boolean;
  readonly onSubmit: (mode: ChartHiddenEmptyMode, showHidden: boolean) => void;
  readonly onCancel: () => void;
}) {
  const gapRef = useRef<HTMLInputElement>(null);
  const gapId = useId();
  const zeroId = useId();
  const connectId = useId();
  const hiddenId = useId();
  const [draftMode, setDraftMode] = useState<ChartHiddenEmptyMode>(mode);
  const [draftShowHidden, setDraftShowHidden] = useState(showHidden);

  useLayoutEffect(() => {
    gapRef.current?.focus();
  }, []);

  return (
    <ModalDialog
      title="Hidden and Empty Cell Settings"
      className="create-sparklines-dialog"
      size="sm"
      onSubmit={event => {
        event.preventDefault();
        onSubmit(draftMode, draftShowHidden);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >

        <fieldset className="pivot-dialog-group">
          <legend>Show empty cells as:</legend>
          <div className="pivot-dialog-radio">
            <input
              id={gapId}
              ref={gapRef}
              type="radio"
              name="chart-hidden-empty"
              checked={draftMode === 'gaps'}
              onChange={() => setDraftMode('gaps')}
            />
            <label htmlFor={gapId}>Gaps</label>
          </div>
          <div className="pivot-dialog-radio">
            <input
              id={zeroId}
              type="radio"
              name="chart-hidden-empty"
              checked={draftMode === 'zero'}
              onChange={() => setDraftMode('zero')}
            />
            <label htmlFor={zeroId}>Zero</label>
          </div>
          <div className="pivot-dialog-radio">
            <input
              id={connectId}
              type="radio"
              name="chart-hidden-empty"
              checked={draftMode === 'connect'}
              onChange={() => setDraftMode('connect')}
            />
            <label htmlFor={connectId}>Connect data points with line</label>
          </div>
        </fieldset>

        <div className="pivot-dialog-radio sparkline-hidden-option">
          <input
            id={hiddenId}
            type="checkbox"
            checked={draftShowHidden}
            onChange={event => setDraftShowHidden(event.currentTarget.checked)}
          />
          <label htmlFor={hiddenId}>Show data in hidden rows and columns</label>
        </div>
    </ModalDialog>
  );
}

export type MoveChartTarget =
  | { readonly kind: 'newSheet'; readonly name: string }
  | { readonly kind: 'objectIn'; readonly sheetId: DocumentId };

function MoveChartNewSheetIcon() {
  return (
    <svg className="move-chart-icon" width="40" height="34" viewBox="0 0 40 34" aria-hidden="true">
      <rect x="2" y="2" width="36" height="27" rx="1.5" fill="#1e293b" stroke="#60a5fa" strokeWidth="1.2" />
      <rect x="5" y="5" width="30" height="21" fill="#0f172a" stroke="#475569" strokeWidth="0.9" />
      <line x1="9" y1="22" x2="31" y2="22" stroke="#94a3b8" strokeWidth="1" />
      <rect x="11" y="13" width="4.5" height="9" fill="#60a5fa" />
      <rect x="17.75" y="8" width="4.5" height="14" fill="#3b82f6" />
      <rect x="24.5" y="11" width="4.5" height="11" fill="#93c5fd" />
      <polygon points="8,29 11,32 23,32 26,29" fill="#1e293b" stroke="#60a5fa" strokeWidth="1" strokeLinejoin="round" />
    </svg>
  );
}

function MoveChartObjectInIcon() {
  return (
    <svg className="move-chart-icon" width="40" height="34" viewBox="0 0 40 34" aria-hidden="true">
      <rect x="2" y="2" width="36" height="27" rx="1.5" fill="#1e293b" stroke="#64748b" strokeWidth="1.1" />
      <path d="M2 8.5 H38 M2 15 H38 M2 21.5 H38 M11 2 V29 M20 2 V29 M29 2 V29" stroke="#334155" strokeWidth="0.9" />
      <polygon points="8,29 11,32 23,32 26,29" fill="#1e293b" stroke="#64748b" strokeWidth="1" strokeLinejoin="round" />
      <rect x="7" y="7" width="26" height="17" rx="1" fill="#0f172a" stroke="#60a5fa" strokeWidth="1.2" />
      <line x1="11" y1="20.5" x2="29" y2="20.5" stroke="#94a3b8" strokeWidth="0.9" />
      <rect x="12.5" y="14" width="3.5" height="6.5" fill="#60a5fa" />
      <rect x="18.25" y="10" width="3.5" height="10.5" fill="#3b82f6" />
      <rect x="24" y="12.5" width="3.5" height="8" fill="#93c5fd" />
    </svg>
  );
}

export function MoveChartDialog({
  sheets,
  chart,
  onSubmit,
  onCancel,
}: {
  readonly sheets: readonly SheetDocument[];
  readonly chart: ChartDocument;
  readonly onSubmit: (target: MoveChartTarget) => void;
  readonly onCancel: () => void;
}) {
  const radioName = useId();
  const newSheetRadioId = useId();
  const newSheetInputId = useId();
  const objectInRadioId = useId();
  const objectInSelectId = useId();
  const currentSheet = sheets.find(s => s.id === chart.placement.sheetId);
  const currentIsChartSheet = Boolean(currentSheet && isChartSheet(currentSheet));
  const worksheets = useMemo(() => sheets.filter(s => !isChartSheet(s)), [sheets]);

  const [mode, setMode] = useState<'newSheet' | 'objectIn'>(currentIsChartSheet ? 'newSheet' : 'objectIn');
  const [newSheetName, setNewSheetName] = useState<string>(() =>
    currentIsChartSheet && currentSheet ? currentSheet.name : nextChartSheetName(sheets),
  );
  const [targetSheetId, setTargetSheetId] = useState<DocumentId>(() =>
    !currentIsChartSheet && currentSheet ? currentSheet.id : (worksheets[0]?.id ?? ''),
  );
  const [error, setError] = useState<string | undefined>(undefined);

  function validateSheetName(raw: string): string | undefined {
    const trimmed = raw.trim();
    if (!trimmed) return 'Sheet name cannot be empty.';
    if (trimmed.length > documentLimits.sheetNameLength) {
      return `Sheet name cannot exceed ${documentLimits.sheetNameLength} characters.`;
    }
    if (/^'|'$|[\u0000-\u001f:\\/?*\[\]]/u.test(trimmed)) {
      return 'Sheet name contains invalid characters.';
    }
    const key = ordinalNameKey(trimmed);
    const excludeId = currentIsChartSheet ? currentSheet?.id : undefined;
    if (sheets.some(s => s.id !== excludeId && ordinalNameKey(s.name) === key)) {
      return `A sheet named "${trimmed}" already exists.`;
    }
    return undefined;
  }

  return (
    <ModalDialog
      title="Move Chart"
      className="move-chart-dialog"
      size="sm"
      bodyClassName="move-chart-body"
      onSubmit={event => {
        event.preventDefault();
        if (mode === 'newSheet') {
          const validationError = validateSheetName(newSheetName);
          if (validationError) {
            setError(validationError);
            return;
          }
          onSubmit({ kind: 'newSheet', name: newSheetName.trim() });
          return;
        }
        if (!targetSheetId) {
          setError('Select a destination worksheet.');
          return;
        }
        onSubmit({ kind: 'objectIn', sheetId: targetSheetId });
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <p className="move-chart-prompt">Choose where you want the chart to be placed:</p>
      <div className="move-chart-row">
        <MoveChartNewSheetIcon />
        <label className="move-chart-radio-label" htmlFor={newSheetRadioId}>
          <input
            id={newSheetRadioId}
            type="radio"
            name={radioName}
            checked={mode === 'newSheet'}
            onChange={() => {
              setMode('newSheet');
              setError(undefined);
            }}
          />
          <span>New sheet:</span>
        </label>
        <input
          id={newSheetInputId}
          type="text"
          aria-label="New sheet name"
          value={newSheetName}
          maxLength={documentLimits.sheetNameLength}
          onFocus={() => {
            setMode('newSheet');
            setError(undefined);
          }}
          onChange={event => {
            setMode('newSheet');
            setNewSheetName(event.currentTarget.value);
            setError(undefined);
          }}
        />
      </div>
      <div className="move-chart-row">
        <MoveChartObjectInIcon />
        <label className="move-chart-radio-label" htmlFor={objectInRadioId}>
          <input
            id={objectInRadioId}
            type="radio"
            name={radioName}
            checked={mode === 'objectIn'}
            disabled={worksheets.length === 0}
            onChange={() => {
              setMode('objectIn');
              setError(undefined);
            }}
          />
          <span>Object in:</span>
        </label>
        <select
          id={objectInSelectId}
          aria-label="Destination worksheet"
          value={targetSheetId}
          disabled={worksheets.length === 0}
          onFocus={() => {
            if (worksheets.length > 0) {
              setMode('objectIn');
              setError(undefined);
            }
          }}
          onChange={event => {
            setMode('objectIn');
            setTargetSheetId(event.currentTarget.value);
            setError(undefined);
          }}
        >
          {worksheets.map(s => (
            <option key={s.id} value={s.id}>{s.name}</option>
          ))}
        </select>
      </div>
      {error && (
        <p className="move-chart-error" role="alert">{error}</p>
      )}
    </ModalDialog>
  );
}
