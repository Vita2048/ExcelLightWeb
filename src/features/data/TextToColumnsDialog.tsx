import { useEffect, useMemo, useRef, useState, type FormEvent, type PointerEvent as ReactPointerEvent } from 'react';
import {
  inspectTextToColumnsDestination,
  parseTextToColumnsDestination,
  type TextToColumnsDestination,
  type TextToColumnsSource,
} from '../../application/data-commands';
import {
  defaultTextToColumnsOptions,
  normalizeFixedBreaks,
  splitTextToColumnsPreview,
  suggestFixedWidthBreaks,
  textToColumnsDateOrders,
  type TextToColumnsColumnFormat,
  type TextToColumnsDateOrder,
  type TextToColumnsNumericOptions,
  type TextToColumnsOptions,
  type TextToColumnsQualifier,
} from '../../core/text-to-columns';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';

type WizardStep = 1 | 2 | 3;
type SubModalState =
  | { readonly kind: 'none' }
  | { readonly kind: 'advanced' }
  | { readonly kind: 'overwrite'; readonly destination: TextToColumnsDestination; readonly options: TextToColumnsOptions };

function columnFormatLabel(format: TextToColumnsColumnFormat | undefined): string {
  if (!format || format.kind === 'general') return 'General';
  if (format.kind === 'text') return 'Text';
  if (format.kind === 'skip') return 'Skip Column';
  return format.order;
}

export function TextToColumnsDialog({
  document: workbookDoc,
  sheetId,
  source,
  destinationText,
  onDestinationTextChange,
  onPickDestination,
  rangePicking,
  onSubmit,
  onCancel,
}: {
  readonly document: WorkbookDocument;
  readonly sheetId: DocumentId;
  readonly source: TextToColumnsSource;
  readonly destinationText: string;
  readonly onDestinationTextChange: (text: string) => void;
  readonly onPickDestination: () => void;
  readonly rangePicking: boolean;
  readonly onSubmit: (destination: TextToColumnsDestination, options: TextToColumnsOptions) => void;
  readonly onCancel: () => void;
}) {
  const [step, setStep] = useState<WizardStep>(1);
  const [options, setOptions] = useState<TextToColumnsOptions>(() => defaultTextToColumnsOptions());
  const [selectedColumn, setSelectedColumn] = useState(0);
  const [manualBreakInput, setManualBreakInput] = useState('');
  const [subModal, setSubModal] = useState<SubModalState>({ kind: 'none' });
  const [error, setError] = useState('');

  // Draft state for Advanced Text Import Settings sub-dialog.
  const [advDecimal, setAdvDecimal] = useState(options.numericOptions.decimalSeparator);
  const [advThousands, setAdvThousands] = useState(options.numericOptions.thousandsSeparator);
  const [advTrailingMinus, setAdvTrailingMinus] = useState(options.numericOptions.trailingMinus);

  const previewLines = useMemo(() => source.lines.slice(0, 200), [source.lines]);
  const splitPreview = useMemo(() => splitTextToColumnsPreview(previewLines, options), [previewLines, options]);

  const maxLineLength = useMemo(
    () => Math.max(40, ...previewLines.map(line => line.length + 4)),
    [previewLines],
  );

  const activeColumnIndex = Math.min(selectedColumn, Math.max(0, splitPreview.columnCount - 1));
  const activeColumnFormat: TextToColumnsColumnFormat =
    options.columnFormats[activeColumnIndex] ?? { kind: 'general' };

  const rulerRef = useRef<HTMLDivElement | null>(null);
  const draggingBreakRef = useRef<{ readonly index: number; readonly charWidth: number; readonly left: number } | null>(
    null,
  );

  useEffect(() => {
    function onPointerMove(event: PointerEvent) {
      const drag = draggingBreakRef.current;
      if (!drag) return;
      const offsetChars = Math.round((event.clientX - drag.left) / drag.charWidth);
      const clamped = Math.max(1, Math.min(maxLineLength, offsetChars));
      setOptions(prev => {
        const nextBreaks = [...prev.fixedBreaks];
        nextBreaks[drag.index] = clamped;
        return { ...prev, fixedBreaks: normalizeFixedBreaks(nextBreaks) };
      });
    }
    function onPointerUp() {
      draggingBreakRef.current = null;
    }
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };
  }, [maxLineLength]);

  function measureCharWidth(container: HTMLElement | null): number {
    if (!container) return 7.8;
    const probe = container.querySelector<HTMLElement>('.ttc-ruler-probe');
    if (probe) {
      const rect = probe.getBoundingClientRect();
      if (rect.width > 0) return rect.width / 10;
    }
    return 7.8;
  }

  function handleRulerClick(event: ReactPointerEvent<HTMLDivElement>) {
    if (draggingBreakRef.current) return;
    const target = event.target as HTMLElement | null;
    if (target?.closest('.ttc-break-line')) return;
    const container = rulerRef.current;
    if (!container) return;
    const rect = container.getBoundingClientRect();
    const charWidth = measureCharWidth(container);
    const pos = Math.round((event.clientX - rect.left + container.scrollLeft) / charWidth);
    if (pos < 1 || pos >= maxLineLength) return;
    setOptions(prev => ({
      ...prev,
      fixedBreaks: normalizeFixedBreaks([...prev.fixedBreaks, pos]),
    }));
  }

  function handleBreakPointerDown(index: number, event: ReactPointerEvent<HTMLDivElement>) {
    event.stopPropagation();
    const container = rulerRef.current;
    if (!container) return;
    const rect = container.getBoundingClientRect();
    const charWidth = measureCharWidth(container);
    draggingBreakRef.current = { index, charWidth, left: rect.left - container.scrollLeft };
  }

  function removeBreak(bp: number) {
    setOptions(prev => ({
      ...prev,
      fixedBreaks: prev.fixedBreaks.filter(item => item !== bp),
    }));
  }

  function addManualBreak() {
    const parsed = Number(manualBreakInput.trim());
    if (!Number.isInteger(parsed) || parsed < 1) return;
    setOptions(prev => ({
      ...prev,
      fixedBreaks: normalizeFixedBreaks([...prev.fixedBreaks, parsed]),
    }));
    setManualBreakInput('');
  }

  function setMode(mode: TextToColumnsOptions['mode']) {
    setError('');
    setOptions(prev => {
      if (mode === 'fixedWidth' && prev.fixedBreaks.length === 0) {
        return { ...prev, mode, fixedBreaks: suggestFixedWidthBreaks(previewLines) };
      }
      return { ...prev, mode };
    });
  }

  function setColumnFormat(colIndex: number, nextFormat: TextToColumnsColumnFormat) {
    setOptions(prev => {
      const total = Math.max(splitPreview.columnCount, colIndex + 1, prev.columnFormats.length);
      const next: TextToColumnsColumnFormat[] = [];
      for (let i = 0; i < total; i++) {
        next.push(i === colIndex ? nextFormat : (prev.columnFormats[i] ?? { kind: 'general' }));
      }
      return { ...prev, columnFormats: next };
    });
  }

  function openAdvanced() {
    setAdvDecimal(options.numericOptions.decimalSeparator);
    setAdvThousands(options.numericOptions.thousandsSeparator);
    setAdvTrailingMinus(options.numericOptions.trailingMinus);
    setSubModal({ kind: 'advanced' });
  }

  function submitAdvanced(event: FormEvent) {
    event.preventDefault();
    const nextNumeric: TextToColumnsNumericOptions = {
      decimalSeparator: advDecimal.slice(0, 1) || '.',
      thousandsSeparator: advThousands.slice(0, 1),
      trailingMinus: advTrailingMinus,
    };
    setOptions(prev => ({ ...prev, numericOptions: nextNumeric }));
    setSubModal({ kind: 'none' });
  }

  function handleFinish() {
    setError('');
    try {
      const destination = parseTextToColumnsDestination(destinationText, workbookDoc, sheetId);
      const inspection = inspectTextToColumnsDestination(workbookDoc, source, destination, options);
      if (inspection.willOverwrite) {
        setSubModal({ kind: 'overwrite', destination, options });
        return;
      }
      onSubmit(destination, options);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }

  function handleWizardSubmit(event: FormEvent) {
    event.preventDefault();
    if (step === 1) {
      setStep(2);
      return;
    }
    if (step === 2) {
      setStep(3);
      return;
    }
    handleFinish();
  }

  const wizardTitle = `Convert Text to Columns Wizard - Step ${step} of 3`;

  return (
    <>
      <ModalDialog
        title={wizardTitle}
        size="lg"
        className="ttc-dialog"
        suspended={rangePicking}
        onSubmit={handleWizardSubmit}
        onCancel={onCancel}
        footer={
          <DialogActions
            confirmLabel={step < 3 ? 'Next >' : 'Finish'}
            leftSlot={
              <div className="ttc-footer-left">
                <button
                  type="button"
                  disabled={step === 1}
                  onClick={() => {
                    setError('');
                    setStep(prev => (prev === 3 ? 2 : 1));
                  }}
                >
                  &lt; Back
                </button>
                {step < 3 && (
                  <button type="button" onClick={handleFinish}>
                    Finish
                  </button>
                )}
              </div>
            }
            onCancel={onCancel}
          />
        }
      >
        {step === 1 && (
          <div className="ttc-step">
            <p className="ttc-desc">
              The Text Wizard has determined that your data is {options.mode === 'delimited' ? 'Delimited' : 'Fixed width'}.
              If this is correct, choose Next, or choose the data type that best describes your data.
            </p>
            <fieldset className="ttc-group">
              <legend>Original data type</legend>
              <label className="ttc-radio-row">
                <input
                  type="radio"
                  name="ttc-mode"
                  checked={options.mode === 'delimited'}
                  onChange={() => setMode('delimited')}
                />
                <span>
                  <strong>Delimited</strong> — Characters such as commas or tabs separate each field.
                </span>
              </label>
              <label className="ttc-radio-row">
                <input
                  type="radio"
                  name="ttc-mode"
                  checked={options.mode === 'fixedWidth'}
                  onChange={() => setMode('fixedWidth')}
                />
                <span>
                  <strong>Fixed width</strong> — Fields are aligned in columns with spaces between each field.
                </span>
              </label>
            </fieldset>
            <div className="ttc-preview-section">
              <div className="ttc-preview-label">Preview of selected data:</div>
              <div className="ttc-raw-preview" role="region" aria-label="Source data preview">
                {previewLines.map((line, idx) => (
                  <div key={idx} className="ttc-raw-row">
                    <span className="ttc-row-num">{idx + 1}</span>
                    <span className="ttc-raw-text">{line}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {step === 2 && options.mode === 'delimited' && (
          <div className="ttc-step">
            <p className="ttc-desc">
              This screen lets you set the delimiters your data contains. You can see how your text is affected in the
              preview below.
            </p>
            <div className="ttc-step2-grid">
                <fieldset className="ttc-group">
                  <legend>Delimiters</legend>
                  <div className="ttc-delimiter-checks">
                    <label className="ttc-check-row">
                      <input
                        type="checkbox"
                        checked={options.delimiters.tab}
                        onChange={e => {
                          const checked = e.currentTarget.checked;
                          setOptions(prev => ({
                            ...prev,
                            delimiters: { ...prev.delimiters, tab: checked },
                          }));
                        }}
                      />
                      <span>Tab</span>
                    </label>
                    <label className="ttc-check-row">
                      <input
                        type="checkbox"
                        checked={options.delimiters.semicolon}
                        onChange={e => {
                          const checked = e.currentTarget.checked;
                          setOptions(prev => ({
                            ...prev,
                            delimiters: { ...prev.delimiters, semicolon: checked },
                          }));
                        }}
                      />
                      <span>Semicolon</span>
                    </label>
                    <label className="ttc-check-row">
                      <input
                        type="checkbox"
                        checked={options.delimiters.comma}
                        onChange={e => {
                          const checked = e.currentTarget.checked;
                          setOptions(prev => ({
                            ...prev,
                            delimiters: { ...prev.delimiters, comma: checked },
                          }));
                        }}
                      />
                      <span>Comma</span>
                    </label>
                    <label className="ttc-check-row">
                      <input
                        type="checkbox"
                        checked={options.delimiters.space}
                        onChange={e => {
                          const checked = e.currentTarget.checked;
                          setOptions(prev => ({
                            ...prev,
                            delimiters: { ...prev.delimiters, space: checked },
                          }));
                        }}
                      />
                      <span>Space</span>
                    </label>
                    <div className="ttc-other-row">
                      <label className="ttc-check-row">
                        <input
                          type="checkbox"
                          checked={options.delimiters.other}
                          onChange={e => {
                            const checked = e.currentTarget.checked;
                            setOptions(prev => ({
                              ...prev,
                              delimiters: { ...prev.delimiters, other: checked },
                            }));
                          }}
                        />
                        <span>Other:</span>
                      </label>
                      <input
                        type="text"
                        aria-label="Other delimiter"
                        className="ttc-other-input"
                        maxLength={1}
                        value={options.delimiters.otherChar}
                        onChange={e => {
                          const ch = e.currentTarget.value.slice(0, 1);
                          setOptions(prev => ({
                            ...prev,
                            delimiters: { ...prev.delimiters, other: ch.length > 0 || prev.delimiters.other, otherChar: ch },
                          }));
                        }}
                      />
                    </div>
                  </div>
                </fieldset>
                <div className="ttc-qualifier-pane">
                  <label className="ttc-check-row">
                    <input
                      type="checkbox"
                      checked={options.consecutiveDelimitersAsOne}
                      onChange={e => {
                        const checked = e.currentTarget.checked;
                        setOptions(prev => ({
                          ...prev,
                          consecutiveDelimitersAsOne: checked,
                        }));
                      }}
                    />
                    <span>Treat consecutive delimiters as one</span>
                  </label>
                  <label className="ttc-inline-select">
                    <span>Text qualifier:</span>
                    <select
                      aria-label="Text qualifier"
                      value={options.textQualifier}
                      onChange={e => {
                        const qualifier = e.currentTarget.value as TextToColumnsQualifier;
                        setOptions(prev => ({
                          ...prev,
                          textQualifier: qualifier,
                        }));
                      }}
                    >
                    <option value='"'>&quot;</option>
                    <option value="'">&apos;</option>
                    <option value="">{'{none}'}</option>
                  </select>
                </label>
              </div>
            </div>
            <div className="ttc-preview-section">
              <div className="ttc-preview-label">Data preview</div>
              <div className="ttc-table-preview" role="region" aria-label="Delimited data preview">
                <table>
                  <tbody>
                    {splitPreview.rows.map((cols, rIdx) => (
                      <tr key={rIdx}>
                        <th scope="row" className="ttc-row-num">{rIdx + 1}</th>
                        {Array.from({ length: splitPreview.columnCount }, (_, cIdx) => (
                          <td key={cIdx}>{cols[cIdx] ?? ''}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {step === 2 && options.mode === 'fixedWidth' && (
          <div className="ttc-step">
            <p className="ttc-desc">
              Click on the ruler or preview to add a break line. Drag a break line to move it, or double-click a break
              line to remove it.
            </p>
            <div className="ttc-fixed-controls">
              <label className="ttc-inline-input">
                <span>Break position:</span>
                <input
                  type="number"
                  min={1}
                  max={maxLineLength}
                  aria-label="Break position"
                  value={manualBreakInput}
                  onChange={e => setManualBreakInput(e.currentTarget.value)}
                />
              </label>
              <button type="button" className="ttc-small-btn" onClick={addManualBreak}>
                Add break
              </button>
              <button
                type="button"
                className="ttc-small-btn"
                disabled={options.fixedBreaks.length === 0}
                onClick={() => setOptions(prev => ({ ...prev, fixedBreaks: [] }))}
              >
                Clear breaks
              </button>
              {options.fixedBreaks.length > 0 && (
                <div className="ttc-break-chips">
                  {options.fixedBreaks.map(bp => (
                    <button
                      key={bp}
                      type="button"
                      className="ttc-break-chip"
                      title={`Remove break at ${bp}`}
                      onClick={() => removeBreak(bp)}
                    >
                      {bp} ×
                    </button>
                  ))}
                </div>
              )}
            </div>
            <div className="ttc-preview-section">
              <div className="ttc-preview-label">Data preview</div>
              <div
                ref={rulerRef}
                className="ttc-ruler-preview"
                role="region"
                aria-label="Fixed width ruler and preview"
                onPointerDown={handleRulerClick}
              >
                <span className="ttc-ruler-probe" aria-hidden="true">0123456789</span>
                <div className="ttc-ruler-canvas" style={{ width: `${maxLineLength}ch` }}>
                  <div className="ttc-ruler-scale" aria-hidden="true">
                    {Array.from({ length: maxLineLength }, (_, i) => {
                      const pos = i + 1;
                      if (pos % 10 === 0) return <span key={pos} className="ttc-tick-major">{pos / 10}</span>;
                      if (pos % 5 === 0) return <span key={pos} className="ttc-tick-mid">|</span>;
                      return <span key={pos} className="ttc-tick-minor">.</span>;
                    })}
                  </div>
                  <div className="ttc-ruler-lines">
                    {previewLines.map((line, rIdx) => (
                      <div key={rIdx} className="ttc-ruler-row">{line || ' '}</div>
                    ))}
                  </div>
                  {options.fixedBreaks.map((bp, idx) => (
                    <div
                      key={bp}
                      className="ttc-break-line"
                      style={{ left: `${bp}ch` }}
                      title={`Break at character ${bp} (drag to move, double-click to remove)`}
                      onPointerDown={e => handleBreakPointerDown(idx, e)}
                      onDoubleClick={e => {
                        e.stopPropagation();
                        removeBreak(bp);
                      }}
                    >
                      <span className="ttc-break-arrow" aria-hidden="true" />
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        )}

        {step === 3 && (
          <div className="ttc-step">
            <p className="ttc-desc">
              This screen lets you select each column and set the Data Format.
            </p>
            <div className="ttc-step3-grid">
              <fieldset className="ttc-group">
                <legend>Column data format (Column {activeColumnIndex + 1})</legend>
                <label className="ttc-radio-row">
                  <input
                    type="radio"
                    name="ttc-col-format"
                    checked={activeColumnFormat.kind === 'general'}
                    onChange={() => setColumnFormat(activeColumnIndex, { kind: 'general' })}
                  />
                  <span>General</span>
                </label>
                <label className="ttc-radio-row">
                  <input
                    type="radio"
                    name="ttc-col-format"
                    checked={activeColumnFormat.kind === 'text'}
                    onChange={() => setColumnFormat(activeColumnIndex, { kind: 'text' })}
                  />
                  <span>Text</span>
                </label>
                <div className="ttc-date-row">
                  <label className="ttc-radio-row">
                    <input
                      type="radio"
                      name="ttc-col-format"
                      checked={activeColumnFormat.kind === 'date'}
                      onChange={() =>
                        setColumnFormat(activeColumnIndex, {
                          kind: 'date',
                          order: activeColumnFormat.kind === 'date' ? activeColumnFormat.order : 'MDY',
                        })
                      }
                    />
                    <span>Date:</span>
                  </label>
                  <select
                    aria-label="Date format order"
                    disabled={activeColumnFormat.kind !== 'date'}
                    value={activeColumnFormat.kind === 'date' ? activeColumnFormat.order : 'MDY'}
                    onChange={e =>
                      setColumnFormat(activeColumnIndex, {
                        kind: 'date',
                        order: e.currentTarget.value as TextToColumnsDateOrder,
                      })
                    }
                  >
                    {textToColumnsDateOrders.map(order => (
                      <option key={order} value={order}>{order}</option>
                    ))}
                  </select>
                </div>
                <label className="ttc-radio-row">
                  <input
                    type="radio"
                    name="ttc-col-format"
                    checked={activeColumnFormat.kind === 'skip'}
                    onChange={() => setColumnFormat(activeColumnIndex, { kind: 'skip' })}
                  />
                  <span>Do not import column (skip)</span>
                </label>
                <p className="ttc-format-hint">
                  &apos;General&apos; converts numeric values to numbers, date values to dates, and all remaining values
                  to text.
                </p>
              </fieldset>

              <div className="ttc-dest-pane">
                <label className="ttc-dest-label" htmlFor="ttc-destination-input">Destination:</label>
                <div className="ttc-dest-row">
                  <input
                    id="ttc-destination-input"
                    type="text"
                    value={destinationText}
                    onChange={e => {
                      setError('');
                      onDestinationTextChange(e.currentTarget.value);
                    }}
                  />
                  <button
                    type="button"
                    className="range-pick-trigger"
                    title="Select Destination"
                    aria-label="Select Destination"
                    onClick={onPickDestination}
                  >
                    ...
                  </button>
                </div>
                <div className="ttc-adv-row">
                  <button type="button" className="ttc-small-btn" onClick={openAdvanced}>
                    Advanced...
                  </button>
                </div>
              </div>
            </div>

            <div className="ttc-preview-section">
              <div className="ttc-preview-label">Data preview (click a column to change its format)</div>
              <div className="ttc-table-preview ttc-selectable-preview" role="region" aria-label="Column format preview">
                <table>
                  <thead>
                    <tr>
                      <th scope="col" className="ttc-row-num">#</th>
                      {Array.from({ length: splitPreview.columnCount }, (_, cIdx) => {
                        const fmt = options.columnFormats[cIdx];
                        const isSelected = cIdx === activeColumnIndex;
                        return (
                          <th
                            key={cIdx}
                            scope="col"
                            className={isSelected ? 'ttc-col-header ttc-col-selected' : 'ttc-col-header'}
                          >
                            <button
                              type="button"
                              className="ttc-col-header-btn"
                              aria-pressed={isSelected}
                              onClick={() => setSelectedColumn(cIdx)}
                            >
                              {columnFormatLabel(fmt)}
                            </button>
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {splitPreview.rows.map((cols, rIdx) => (
                      <tr key={rIdx}>
                        <th scope="row" className="ttc-row-num">{rIdx + 1}</th>
                        {Array.from({ length: splitPreview.columnCount }, (_, cIdx) => {
                          const isSelected = cIdx === activeColumnIndex;
                          const isSkip = options.columnFormats[cIdx]?.kind === 'skip';
                          return (
                            <td
                              key={cIdx}
                              className={`${isSelected ? 'ttc-col-selected' : ''} ${isSkip ? 'ttc-col-skipped' : ''}`.trim()}
                              onClick={() => setSelectedColumn(cIdx)}
                            >
                              {cols[cIdx] ?? ''}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {error && <p className="el-dialog-error" role="alert">{error}</p>}
      </ModalDialog>

      {subModal.kind === 'advanced' && (
        <ModalDialog
          title="Advanced Text Import Settings"
          size="sm"
          className="ttc-advanced-dialog"
          onSubmit={submitAdvanced}
          onCancel={() => setSubModal({ kind: 'none' })}
          footer={
            <DialogActions
              leftSlot={
                <button
                  type="button"
                  onClick={() => {
                    setAdvDecimal('.');
                    setAdvThousands(',');
                    setAdvTrailingMinus(true);
                  }}
                >
                  Reset
                </button>
              }
              onCancel={() => setSubModal({ kind: 'none' })}
            />
          }
        >
          <div className="ttc-adv-fields">
            <label className="ttc-adv-row-field">
              <span>Decimal separator:</span>
              <input
                type="text"
                aria-label="Decimal separator"
                maxLength={1}
                value={advDecimal}
                onChange={e => setAdvDecimal(e.currentTarget.value.slice(0, 1))}
              />
            </label>
            <label className="ttc-adv-row-field">
              <span>Thousands separator:</span>
              <input
                type="text"
                aria-label="Thousands separator"
                maxLength={1}
                value={advThousands}
                onChange={e => setAdvThousands(e.currentTarget.value.slice(0, 1))}
              />
            </label>
            <label className="ttc-check-row">
              <input
                type="checkbox"
                checked={advTrailingMinus}
                onChange={e => setAdvTrailingMinus(e.currentTarget.checked)}
              />
              <span>Trailing minus for negative numbers</span>
            </label>
          </div>
        </ModalDialog>
      )}

      {subModal.kind === 'overwrite' && (
        <ModalDialog
          title="Microsoft Excel"
          role="alertdialog"
          size="sm"
          className="ttc-overwrite-dialog"
          onSubmit={event => {
            event.preventDefault();
            const pending = subModal;
            setSubModal({ kind: 'none' });
            onSubmit(pending.destination, pending.options);
          }}
          onCancel={() => setSubModal({ kind: 'none' })}
          footer={<DialogActions onCancel={() => setSubModal({ kind: 'none' })} />}
        >
          <p className="ttc-overwrite-msg">There&apos;s already data here. Do you want to replace it?</p>
        </ModalDialog>
      )}
    </>
  );
}
