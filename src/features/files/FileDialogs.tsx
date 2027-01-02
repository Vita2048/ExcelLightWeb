import { useEffect, useRef, useState, type KeyboardEvent } from 'react';
import type { CalculationMode } from '../../calculation/native-scheduler';
import { fontFamilies, fontSizes } from '../../core/formats/appearance';
import type { RulerUnitsPreference, SheetViewMode } from '../../core/page-setup';
import { defaultWorkbookFontFamily, defaultWorkbookFontSize, defaultWorkbookSheetCount } from '../../core/workbook';
import { defaultRecentWorkbooksLimit, type EnterDirection, type LocalWorkspacePreferences, type RecoveryRecord } from '../../persistence/local';
import type { ExchangeIssue } from '../../persistence/xlsx';
import { DialogActions, ModalDialog } from '../dialogs';
import { ColorControl } from '../formatting/ColorControl';
import { RibbonGlyph } from '../shell/RibbonFlyout';

export type OptionsCategory = 'general' | 'formulas' | 'advanced';
const optionsCategories: readonly { readonly id: OptionsCategory; readonly label: string }[] = [
  { id: 'general', label: 'General' },
  { id: 'formulas', label: 'Formulas' },
  { id: 'advanced', label: 'Advanced' },
];

export interface SheetDisplayOptionDraft {
  readonly headings: boolean;
  readonly showFormulas: boolean;
  readonly gridlines: boolean;
  readonly gridlineColor: string | undefined;
}

export interface OptionsSheetEntry {
  readonly id: string;
  readonly name: string;
  readonly display: SheetDisplayOptionDraft;
}

export interface OptionsApplyPayload {
  readonly nativeCalculation: CalculationMode;
  readonly pythonCalculation: 'automatic' | 'manual';
  readonly backgroundErrorChecking: boolean;
  readonly errorIndicatorColor: string;
  readonly defaultFontFamily: string;
  readonly defaultFontSize: number;
  readonly defaultSheetView: SheetViewMode;
  readonly defaultSheetCount: number;
  readonly moveAfterEnter: boolean;
  readonly enterDirection: EnterDirection;
  readonly autoDecimalEnabled: boolean;
  readonly autoDecimalPlaces: number;
  readonly recentWorkbooksLimit: number;
  readonly rulerUnits: RulerUnitsPreference;
  readonly showFormulaBar: boolean;
  readonly useSystemSeparators: boolean;
  readonly decimalSeparator: string;
  readonly thousandsSeparator: string;
  readonly sheetDisplayOptions: Readonly<Record<string, SheetDisplayOptionDraft>>;
}

function WorkbookOptionIcon() {
  return (
    <svg className="options-item-icon" width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="2" y="2" width="12" height="12" rx="1.5" fill="#185c37" />
      <rect x="5" y="4" width="8" height="8" rx="0.5" fill="#21a366" />
      <path d="M2.8 5.2 L5.2 10.8 M5.2 5.2 L2.8 10.8" stroke="#ffffff" strokeWidth="1.25" strokeLinecap="round" />
    </svg>
  );
}

function WorksheetOptionIcon() {
  return (
    <svg className="options-item-icon" width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="1.5" y="2.5" width="13" height="11" fill="none" stroke="currentColor" strokeWidth="1" opacity="0.85" />
      <path d="M1.5 5.5 H14.5 M5.5 2.5 V13.5 M10 2.5 V13.5 M1.5 9.5 H14.5" stroke="currentColor" strokeWidth="0.75" opacity="0.55" />
      <rect x="7" y="7" width="6.5" height="6.5" rx="0.8" fill="#185c37" />
      <path d="M8.8 8.7 L11.7 11.8 M11.7 8.7 L8.8 11.8" stroke="#ffffff" strokeWidth="1.1" strokeLinecap="round" />
    </svg>
  );
}

export type ReplacementChoice = 'save' | 'discard' | 'cancel';
export type ReportChoice = 'continue' | 'cancel';

export function UnsavedChangesDialog({ name, onChoice }: {
  readonly name: string;
  readonly onChoice: (choice: ReplacementChoice) => void;
}) {
  return (
    <ModalDialog
      title={`Save changes to ${name}?`}
      titleId="unsaved-title"
      className="file-modal unsaved-dialog"
      showClose={false}
      onCancel={() => onChoice('cancel')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" onClick={() => onChoice('save')}>Save</button>
          <button type="button" onClick={() => onChoice('discard')}>Don't Save</button>
          <button type="button" onClick={() => onChoice('cancel')}>Cancel</button>
        </div>
      }
    >
      <p>Your changes will be lost if you don't save them.</p>
    </ModalDialog>
  );
}

export function RecoveryDialog({ recovery, onChoice }: {
  readonly recovery: RecoveryRecord;
  readonly onChoice: (choice: 'recover' | 'discard') => void;
}) {
  const time = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(recovery.savedAt);
  return (
    <ModalDialog
      title="Recover your workbook?"
      titleId="recovery-title"
      className="file-modal recovery-dialog"
      showClose={false}
      onCancel={() => onChoice('discard')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" onClick={() => onChoice('recover')}>Recover</button>
          <button type="button" onClick={() => onChoice('discard')}>Discard</button>
        </div>
      }
    >
      <p>A local recovery copy of <strong>{recovery.name}</strong> was saved {time}.</p>
      <p>Recover opens that copy with its unsaved changes. Discard removes the recovery copy.</p>
    </ModalDialog>
  );
}

export function OptionsDialog({
  preferences,
  initialCategory = 'general',
  ignoredErrorCount = 0,
  workbookName = 'Book1',
  sheets = [],
  activeSheetId,
  showFormulaBar = true,
  systemSeparators = { decimal: '.', group: ',' },
  suspended = false,
  onResetIgnoredErrors,
  onEditCustomLists,
  onApply,
  onCancel,
}: {
  readonly preferences: LocalWorkspacePreferences;
  readonly initialCategory?: OptionsCategory;
  readonly ignoredErrorCount?: number;
  readonly workbookName?: string;
  readonly sheets?: readonly OptionsSheetEntry[];
  readonly activeSheetId?: string;
  readonly showFormulaBar?: boolean;
  readonly systemSeparators?: { readonly decimal: string; readonly group: string };
  readonly suspended?: boolean;
  readonly onResetIgnoredErrors?: () => void;
  readonly onEditCustomLists?: () => void;
  readonly onApply: (options: OptionsApplyPayload) => void;
  readonly onCancel: () => void;
}) {
  const [category, setCategory] = useState<OptionsCategory>(initialCategory);
  const [mode, setMode] = useState<CalculationMode>(preferences.nativeCalculation);
  const [pythonMode, setPythonMode] = useState<'automatic' | 'manual'>(preferences.pythonCalculation);
  const [bgErrorChecking, setBgErrorChecking] = useState<boolean>(preferences.backgroundErrorChecking ?? true);
  const [errorColor, setErrorColor] = useState<string>(preferences.errorIndicatorColor ?? '00B050');
  const [defaultFontFamily, setDefaultFontFamily] = useState<string>(preferences.defaultFontFamily ?? defaultWorkbookFontFamily);
  const [defaultFontSize, setDefaultFontSize] = useState<number>(preferences.defaultFontSize ?? defaultWorkbookFontSize);
  const [defaultSheetView, setDefaultSheetView] = useState<SheetViewMode>(preferences.defaultSheetView ?? 'normal');
  const [defaultSheetCountText, setDefaultSheetCountText] = useState<string>(String(preferences.defaultSheetCount ?? defaultWorkbookSheetCount));

  // Advanced: Editing options
  const [moveAfterEnter, setMoveAfterEnter] = useState<boolean>(preferences.moveAfterEnter ?? true);
  const [enterDirection, setEnterDirection] = useState<EnterDirection>(preferences.enterDirection ?? 'down');
  const [autoDecimalEnabled, setAutoDecimalEnabled] = useState<boolean>(preferences.autoDecimalEnabled ?? false);
  const [autoDecimalPlacesText, setAutoDecimalPlacesText] = useState<string>(String(preferences.autoDecimalPlaces ?? 2));
  const [useSystemSeparators, setUseSystemSeparators] = useState<boolean>(preferences.useSystemSeparators ?? true);
  const [decimalSeparator, setDecimalSeparator] = useState<string>(preferences.decimalSeparator ?? systemSeparators.decimal);
  const [thousandsSeparator, setThousandsSeparator] = useState<string>(preferences.thousandsSeparator ?? systemSeparators.group);

  // Advanced: Display
  const [recentWorkbooksLimitText, setRecentWorkbooksLimitText] = useState<string>(
    String(preferences.recentWorkbooksLimit ?? defaultRecentWorkbooksLimit),
  );
  const [rulerUnits, setRulerUnits] = useState<RulerUnitsPreference>(preferences.rulerUnits ?? 'default');
  const [formulaBarVisible, setFormulaBarVisible] = useState<boolean>(showFormulaBar);

  // Advanced: Display options for this worksheet
  const initialSelectedSheetId = (activeSheetId && sheets.some(s => s.id === activeSheetId))
    ? activeSheetId
    : sheets[0]?.id ?? '';
  const [selectedSheetId, setSelectedSheetId] = useState<string>(initialSelectedSheetId);
  const [sheetMenuOpen, setSheetMenuOpen] = useState<boolean>(false);
  const [sheetMenuPos, setSheetMenuPos] = useState<{ readonly top: number; readonly left: number; readonly width: number } | null>(null);
  const sheetTriggerRef = useRef<HTMLButtonElement>(null);
  const sheetPickerRef = useRef<HTMLDivElement>(null);
  const [sheetDisplayDrafts, setSheetDisplayDrafts] = useState<Record<string, SheetDisplayOptionDraft>>(() => {
    const map: Record<string, SheetDisplayOptionDraft> = {};
    for (const s of sheets) {
      map[s.id] = { ...s.display };
    }
    return map;
  });

  const [error, setError] = useState('');

  useEffect(() => {
    if (!sheetMenuOpen) return;
    function handleOutsideClick(event: MouseEvent) {
      if (sheetPickerRef.current && !sheetPickerRef.current.contains(event.target as Node)) {
        setSheetMenuOpen(false);
      }
    }
    function handleKey(event: globalThis.KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        setSheetMenuOpen(false);
        sheetTriggerRef.current?.focus();
      }
    }
    document.addEventListener('mousedown', handleOutsideClick);
    document.addEventListener('keydown', handleKey, true);
    return () => {
      document.removeEventListener('mousedown', handleOutsideClick);
      document.removeEventListener('keydown', handleKey, true);
    };
  }, [sheetMenuOpen]);

  const activeSheetEntry = sheets.find(s => s.id === selectedSheetId) ?? sheets[0];
  const currentSheetDisplay: SheetDisplayOptionDraft =
    (activeSheetEntry && sheetDisplayDrafts[activeSheetEntry.id]) ?? {
      headings: true,
      showFormulas: false,
      gridlines: true,
      gridlineColor: undefined,
    };

  function updateCurrentSheetDisplay(patch: Partial<SheetDisplayOptionDraft>) {
    if (!activeSheetEntry) return;
    setSheetDisplayDrafts(prev => ({
      ...prev,
      [activeSheetEntry.id]: {
        ...(prev[activeSheetEntry.id] ?? currentSheetDisplay),
        ...patch,
      },
    }));
  }

  function toggleSheetMenu() {
    if (sheetMenuOpen) {
      setSheetMenuOpen(false);
      return;
    }
    const rect = sheetTriggerRef.current?.getBoundingClientRect();
    if (rect) {
      setSheetMenuPos({ top: rect.bottom + 2, left: rect.left, width: Math.max(rect.width, 190) });
    }
    setSheetMenuOpen(true);
  }

  const availableFonts = fontFamilies.includes(defaultFontFamily as typeof fontFamilies[number])
    ? fontFamilies
    : [defaultFontFamily, ...fontFamilies];
  const availableSizes = fontSizes.includes(defaultFontSize as typeof fontSizes[number])
    ? fontSizes
    : [...fontSizes, defaultFontSize].sort((a, b) => a - b);

  function handleSidebarKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const index = optionsCategories.findIndex(item => item.id === category);
    let nextIndex = index;
    if (event.key === 'ArrowDown') nextIndex = (index + 1) % optionsCategories.length;
    else if (event.key === 'ArrowUp') nextIndex = (index - 1 + optionsCategories.length) % optionsCategories.length;
    else if (event.key === 'Home') nextIndex = 0;
    else if (event.key === 'End') nextIndex = optionsCategories.length - 1;
    else return;
    event.preventDefault();
    const next = optionsCategories[nextIndex]!;
    setCategory(next.id);
    setSheetMenuOpen(false);
    const buttons = event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="option"]');
    buttons[nextIndex]?.focus();
  }

  return (
    <ModalDialog
      title="Excel-Lite Options"
      titleId="options-title"
      className="file-modal options-dialog"
      bodyClassName="options-body"
      suspended={suspended}
      onSubmit={event => {
        event.preventDefault();
        const trimmedCount = defaultSheetCountText.trim();
        const parsedCount = /^\d+$/u.test(trimmedCount) ? Number(trimmedCount) : NaN;
        if (!Number.isInteger(parsedCount) || parsedCount < 1 || parsedCount > 255) {
          setCategory('general');
          setError('Enter a whole number of sheets between 1 and 255.');
          return;
        }
        const trimmedPlaces = autoDecimalPlacesText.trim();
        const parsedPlaces = /^[+-]?\d+$/u.test(trimmedPlaces) ? Number(trimmedPlaces) : NaN;
        if (!Number.isInteger(parsedPlaces) || parsedPlaces < -300 || parsedPlaces > 300) {
          setCategory('advanced');
          setError('Enter a whole number of decimal places between -300 and 300.');
          return;
        }
        const trimmedRecent = recentWorkbooksLimitText.trim();
        const parsedRecent = /^\d+$/u.test(trimmedRecent) ? Number(trimmedRecent) : NaN;
        if (!Number.isInteger(parsedRecent) || parsedRecent < 0 || parsedRecent > 50) {
          setCategory('advanced');
          setError('Enter a whole number of Recent Workbooks between 0 and 50.');
          return;
        }
        if (!useSystemSeparators) {
          if (decimalSeparator.length !== 1 || /[\d=+\-\0]/u.test(decimalSeparator)) {
            setCategory('advanced');
            setError('Decimal separator must be a single non-digit character.');
            return;
          }
          if (thousandsSeparator.length > 1 || (thousandsSeparator.length === 1 && /[\d=+\-\0]/u.test(thousandsSeparator))) {
            setCategory('advanced');
            setError('Thousands separator must be empty or a single non-digit character.');
            return;
          }
          if (thousandsSeparator && thousandsSeparator === decimalSeparator) {
            setCategory('advanced');
            setError('Decimal and thousands separators must be different.');
            return;
          }
        }
        onApply({
          nativeCalculation: mode,
          pythonCalculation: pythonMode,
          backgroundErrorChecking: bgErrorChecking,
          errorIndicatorColor: errorColor,
          defaultFontFamily,
          defaultFontSize,
          defaultSheetView,
          defaultSheetCount: parsedCount,
          moveAfterEnter,
          enterDirection,
          autoDecimalEnabled,
          autoDecimalPlaces: parsedPlaces,
          recentWorkbooksLimit: parsedRecent,
          rulerUnits,
          showFormulaBar: formulaBarVisible,
          useSystemSeparators,
          decimalSeparator: useSystemSeparators ? systemSeparators.decimal : decimalSeparator,
          thousandsSeparator: useSystemSeparators ? systemSeparators.group : thousandsSeparator,
          sheetDisplayOptions: sheetDisplayDrafts,
        });
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <div className="options-layout">
        <div
          className="options-sidebar"
          role="listbox"
          aria-label="Options categories"
          onKeyDown={handleSidebarKeyDown}
        >
          {optionsCategories.map(item => (
            <button
              key={item.id}
              type="button"
              role="option"
              aria-selected={category === item.id}
              className={'options-sidebar-item' + (category === item.id ? ' active' : '')}
              onClick={() => {
                setCategory(item.id);
                setSheetMenuOpen(false);
              }}
            >
              {item.label}
            </button>
          ))}
        </div>
        <div className="options-content">
          {category === 'general' ? (
            <>
              <div className="options-pane-banner">
                <RibbonGlyph name="General Options" size={26} />
                <span>General options for working with Excel-Lite.</span>
              </div>
              <section className="options-pane" aria-label="When creating new workbooks">
                <h3 className="options-section-heading">When creating new workbooks</h3>
                <div className="options-form-grid">
                  <label htmlFor="options-default-font">Use this as the default font:</label>
                  <select
                    id="options-default-font"
                    className="options-select options-select-wide"
                    value={defaultFontFamily}
                    onChange={event => setDefaultFontFamily(event.currentTarget.value)}
                  >
                    {availableFonts.map(font => (
                      <option key={font} value={font}>{font}</option>
                    ))}
                  </select>
                  <label htmlFor="options-default-font-size">Font size:</label>
                  <select
                    id="options-default-font-size"
                    className="options-select options-select-compact"
                    value={String(defaultFontSize)}
                    onChange={event => setDefaultFontSize(Number(event.currentTarget.value))}
                  >
                    {availableSizes.map(size => (
                      <option key={size} value={String(size)}>{size}</option>
                    ))}
                  </select>
                  <label htmlFor="options-default-view">Default view for new sheets:</label>
                  <select
                    id="options-default-view"
                    className="options-select options-select-wide"
                    value={defaultSheetView}
                    onChange={event => setDefaultSheetView(event.currentTarget.value as SheetViewMode)}
                  >
                    <option value="normal">Normal View</option>
                    <option value="pageBreakPreview">Page Break Preview</option>
                    <option value="pageLayout">Page Layout View</option>
                  </select>
                  <label htmlFor="options-default-sheet-count">Include this many sheets:</label>
                  <input
                    id="options-default-sheet-count"
                    type="number"
                    className="options-number-input"
                    min={1}
                    max={255}
                    step={1}
                    value={defaultSheetCountText}
                    onChange={event => {
                      setDefaultSheetCountText(event.currentTarget.value);
                      setError('');
                    }}
                  />
                </div>
                {error && <p className="dialog-error" role="alert">{error}</p>}
              </section>
            </>
          ) : category === 'formulas' ? (
            <>
              <div className="options-pane-banner">
                <RibbonGlyph name="Formulas Options" size={26} />
                <span>Change options related to formula calculation and error handling.</span>
              </div>
              <section className="options-pane" aria-label="Calculation options">
                <h3 className="options-section-heading">Calculation options</h3>
                <div className="options-calc-grid">
                  <fieldset className="option-group">
                    <legend>Workbook Calculation</legend>
                    <label><input type="radio" name="native-calculation" value="automatic"
                      checked={mode === 'automatic'} onChange={() => setMode('automatic')} /> Automatic</label>
                    <label><input type="radio" name="native-calculation" value="automaticNoTable"
                      checked={mode === 'automaticNoTable'} onChange={() => setMode('automaticNoTable')} /> Automatic except for data tables</label>
                    <label><input type="radio" name="native-calculation" value="manual"
                      checked={mode === 'manual'} onChange={() => setMode('manual')} /> Manual</label>
                  </fieldset>
                  <fieldset className="option-group python-option-group">
                    <legend>Python Calculation</legend>
                    <label><input type="radio" value="automatic" checked={pythonMode === 'automatic'} name="python-calculation"
                      onChange={() => setPythonMode('automatic')} /> Automatic</label>
                    <label><input type="radio" value="manual" checked={pythonMode === 'manual'} name="python-calculation"
                      onChange={() => setPythonMode('manual')} /> Manual</label>
                  </fieldset>
                </div>
                <p className="options-python-note">Automatic runs Python cells when a workbook opens and after relevant edits. Python code runs locally and can access the network if it requests it. Choose Manual to run code only when you select Run.</p>
              </section>
              <section className="options-pane" aria-label="Error Checking">
                <h3 className="options-section-heading">Error Checking</h3>
                <label className="options-check">
                  <input
                    type="checkbox"
                    checked={bgErrorChecking}
                    onChange={event => setBgErrorChecking(event.currentTarget.checked)}
                  />
                  <span>Enable background error checking</span>
                </label>
                <div className="options-error-row">
                  <span className="options-error-color-label">Indicate errors using this color:</span>
                  <ColorControl
                    label="Indicate errors using this color"
                    value={errorColor}
                    display="bar"
                    disabled={!bgErrorChecking}
                    onChange={next => { if (next) setErrorColor(next); }}
                  />
                  <button
                    type="button"
                    className="options-reset-btn"
                    disabled={ignoredErrorCount === 0}
                    onClick={() => onResetIgnoredErrors?.()}
                  >
                    Reset Ignored Errors
                  </button>
                </div>
              </section>
            </>
          ) : (
            <>
              <div className="options-pane-banner">
                <RibbonGlyph name="Advanced Options" size={26} />
                <span>Advanced options for working with Excel-Lite.</span>
              </div>
              <section className="options-pane" aria-label="Editing options">
                <h3 className="options-section-heading">Editing options</h3>
                <div className="options-stack">
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={moveAfterEnter}
                      onChange={event => setMoveAfterEnter(event.currentTarget.checked)}
                    />
                    <span>After pressing Enter, move selection</span>
                  </label>
                  <div className="options-indent-row">
                    <label htmlFor="options-enter-direction" className={!moveAfterEnter ? 'is-disabled' : undefined}>
                      Direction:
                    </label>
                    <select
                      id="options-enter-direction"
                      className="options-select options-select-compact"
                      style={{ width: '96px' }}
                      disabled={!moveAfterEnter}
                      value={enterDirection}
                      onChange={event => setEnterDirection(event.currentTarget.value as EnterDirection)}
                    >
                      <option value="down">Down</option>
                      <option value="right">Right</option>
                      <option value="up">Up</option>
                      <option value="left">Left</option>
                    </select>
                  </div>
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={autoDecimalEnabled}
                      onChange={event => setAutoDecimalEnabled(event.currentTarget.checked)}
                    />
                    <span>Automatically insert a decimal point</span>
                  </label>
                  <div className="options-indent-row">
                    <label htmlFor="options-decimal-places" className={!autoDecimalEnabled ? 'is-disabled' : undefined}>
                      Places:
                    </label>
                    <input
                      id="options-decimal-places"
                      type="number"
                      className="options-number-input"
                      min={-300}
                      max={300}
                      step={1}
                      disabled={!autoDecimalEnabled}
                      value={autoDecimalPlacesText}
                      onChange={event => {
                        setAutoDecimalPlacesText(event.currentTarget.value);
                        setError('');
                      }}
                    />
                  </div>
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={useSystemSeparators}
                      onChange={event => {
                        setUseSystemSeparators(event.currentTarget.checked);
                        setError('');
                      }}
                    />
                    <span>Use system separators</span>
                  </label>
                  <div className="options-sep-grid">
                    <label htmlFor="options-decimal-sep" className={useSystemSeparators ? 'is-disabled' : undefined}>
                      Decimal separator:
                    </label>
                    <input
                      id="options-decimal-sep"
                      type="text"
                      className="options-sep-input"
                      maxLength={1}
                      disabled={useSystemSeparators}
                      value={useSystemSeparators ? systemSeparators.decimal : decimalSeparator}
                      onChange={event => {
                        setDecimalSeparator(event.currentTarget.value);
                        setError('');
                      }}
                    />
                    <label htmlFor="options-thousands-sep" className={useSystemSeparators ? 'is-disabled' : undefined}>
                      Thousands separator:
                    </label>
                    <input
                      id="options-thousands-sep"
                      type="text"
                      className="options-sep-input"
                      maxLength={1}
                      disabled={useSystemSeparators}
                      value={useSystemSeparators ? systemSeparators.group : thousandsSeparator}
                      onChange={event => {
                        setThousandsSeparator(event.currentTarget.value);
                        setError('');
                      }}
                    />
                  </div>
                </div>
              </section>
              <section className="options-pane" aria-label="Display">
                <h3 className="options-section-heading">Display</h3>
                <div className="options-stack">
                  <div className="options-inline-row">
                    <label htmlFor="options-recent-count">Show this number of Recent Workbooks:</label>
                    <input
                      id="options-recent-count"
                      type="number"
                      className="options-number-input"
                      min={0}
                      max={50}
                      step={1}
                      value={recentWorkbooksLimitText}
                      onChange={event => {
                        setRecentWorkbooksLimitText(event.currentTarget.value);
                        setError('');
                      }}
                    />
                  </div>
                  <div className="options-inline-row">
                    <label htmlFor="options-ruler-units">Ruler units</label>
                    <select
                      id="options-ruler-units"
                      className="options-select"
                      style={{ width: '148px' }}
                      value={rulerUnits}
                      onChange={event => setRulerUnits(event.currentTarget.value as RulerUnitsPreference)}
                    >
                      <option value="default">Default Units</option>
                      <option value="in">Inches</option>
                      <option value="cm">Centimeters</option>
                      <option value="mm">Millimeters</option>
                    </select>
                  </div>
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={formulaBarVisible}
                      onChange={event => setFormulaBarVisible(event.currentTarget.checked)}
                    />
                    <span>Show formula bar</span>
                  </label>
                </div>
              </section>
              <section className="options-pane" aria-label="Display options for this worksheet">
                <div className="options-section-heading-row">
                  <h3 className="options-section-heading" id="options-worksheet-display-label">
                    Display options for this worksheet:
                  </h3>
                  <div className="options-sheet-picker" ref={sheetPickerRef}>
                    <button
                      ref={sheetTriggerRef}
                      type="button"
                      className="options-sheet-trigger"
                      aria-labelledby="options-worksheet-display-label options-worksheet-display-value"
                      aria-haspopup="listbox"
                      aria-expanded={sheetMenuOpen}
                      onClick={toggleSheetMenu}
                    >
                      <WorksheetOptionIcon />
                      <span id="options-worksheet-display-value" className="options-sheet-trigger-label">
                        {activeSheetEntry?.name ?? 'Sheet1'}
                      </span>
                      <span className="options-sheet-chevron" aria-hidden="true">▾</span>
                    </button>
                    {sheetMenuOpen && sheetMenuPos && (
                      <div
                        className="options-sheet-menu"
                        role="listbox"
                        aria-label="Choose worksheet"
                        style={{ top: sheetMenuPos.top, left: sheetMenuPos.left, width: sheetMenuPos.width }}
                      >
                        <div className="options-sheet-menu-workbook" role="presentation">
                          <WorkbookOptionIcon />
                          <span>{workbookName}</span>
                        </div>
                        {sheets.map(entry => (
                          <button
                            key={entry.id}
                            type="button"
                            role="option"
                            aria-selected={entry.id === activeSheetEntry?.id}
                            className={'options-sheet-menu-item' + (entry.id === activeSheetEntry?.id ? ' active' : '')}
                            onClick={() => {
                              setSelectedSheetId(entry.id);
                              setSheetMenuOpen(false);
                              sheetTriggerRef.current?.focus();
                            }}
                          >
                            <WorksheetOptionIcon />
                            <span>{entry.name}</span>
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
                <div className="options-stack">
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={currentSheetDisplay.headings}
                      onChange={event => updateCurrentSheetDisplay({ headings: event.currentTarget.checked })}
                    />
                    <span>Show row and column headers</span>
                  </label>
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={currentSheetDisplay.showFormulas}
                      onChange={event => updateCurrentSheetDisplay({ showFormulas: event.currentTarget.checked })}
                    />
                    <span>Show formulas in cells instead of their calculated results</span>
                  </label>
                  <label className="options-check">
                    <input
                      type="checkbox"
                      checked={currentSheetDisplay.gridlines}
                      onChange={event => updateCurrentSheetDisplay({ gridlines: event.currentTarget.checked })}
                    />
                    <span>Show gridlines</span>
                  </label>
                  <div className="options-error-row">
                    <span className="options-error-color-label">Gridline color:</span>
                    <ColorControl
                      label="Gridline color"
                      value={currentSheetDisplay.gridlineColor}
                      automatic
                      automaticColor="383838"
                      display="bar"
                      onChange={next => updateCurrentSheetDisplay({ gridlineColor: next })}
                    />
                  </div>
                </div>
              </section>
              <section className="options-pane" aria-label="General">
                <h3 className="options-section-heading">General</h3>
                <div className="options-stack">
                  <div className="options-inline-row">
                    <span>Create lists for use in sorts and fill sequences:</span>
                    <button
                      type="button"
                      className="options-reset-btn"
                      onClick={() => onEditCustomLists?.()}
                    >
                      Edit Custom Lists...
                    </button>
                  </div>
                </div>
              </section>
              {error && <p className="dialog-error" role="alert">{error}</p>}
            </>
          )}
        </div>
      </div>
    </ModalDialog>
  );
}

export function SaveAsDialog({ initialName, purpose, onSave, onCancel }: {
  readonly initialName: string;
  readonly purpose: 'browser-save' | 'local-save-as';
  readonly onSave: (name: string) => void;
  readonly onCancel: () => void;
}) {
  const [name, setName] = useState(initialName);
  const [error, setError] = useState('');
  const title = purpose === 'browser-save' ? 'Save to this browser' : 'Save As';
  const description = purpose === 'browser-save' ?
    'This saves the workbook in this browser, not to a disk folder. Use Export when you want an .exlt file on disk.' :
    'This saves in this browser under the name shown. It does not write to a disk folder; use Export to download an .exlt file.';
  return (
    <ModalDialog
      title={title}
      titleId="saveas-title"
      className="file-modal save-as-dialog"
      onSubmit={event => {
        event.preventDefault();
        const clean = name.trim();
        if (!clean || clean.length > 120 || /[\\/\0]/u.test(clean)) { setError('Enter a workbook name without path separators.'); return; }
        onSave(clean);
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} confirmLabel="Save" />}
    >
      <p className="save-as-explanation">{description}</p>
      <label className="save-as-name">Workbook name
        <input autoFocus value={name} maxLength={120} onChange={event => { setName(event.currentTarget.value); setError(''); }} />
      </label>
      <p className={error ? 'file-dialog-error' : 'file-dialog-hint'} role="status">{error || 'Choose the name shown in File → Home → Recent.'}</p>
    </ModalDialog>
  );
}

export function RemoveWorkspaceDialog({ name, onChoice }: {
  readonly name: string;
  readonly onChoice: (remove: boolean) => void;
}) {
  return (
    <ModalDialog
      title={`Remove ${name} from this browser?`}
      titleId="remove-workspace-title"
      className="file-modal remove-workspace-dialog"
      showClose={false}
      onCancel={() => onChoice(false)}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-danger" autoFocus onClick={() => onChoice(true)}>Remove</button>
          <button type="button" onClick={() => onChoice(false)}>Cancel</button>
        </div>
      }
    >
      <p>This deletes the browser-local saved copy and its recovery data.</p>
      <p>It does not delete an .exlt file in Downloads or any file on disk.</p>
    </ModalDialog>
  );
}

export function XlsxReportDialog({ title, issues, onChoice }: {
  readonly title: string;
  readonly issues: readonly ExchangeIssue[];
  readonly onChoice: (choice: ReportChoice) => void;
}) {
  return (
    <ModalDialog
      title={title}
      titleId="xlsx-report-title"
      className="file-modal xlsx-report-dialog"
      showClose={false}
      onCancel={() => onChoice('cancel')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" autoFocus onClick={() => onChoice('continue')}>Continue</button>
          <button type="button" onClick={() => onChoice('cancel')}>Cancel</button>
        </div>
      }
    >
      <p>Review the unsupported content below. Continue keeps everything ExcelLight supports; Cancel leaves your current workbook unchanged.</p>
      <ul className="xlsx-report-list">
        {issues.map(issue => <li key={issue.code}>
          <strong>{issue.code}</strong><span>{issue.detail}</span>
        </li>)}
      </ul>
    </ModalDialog>
  );
}

export function FileMessageDialog({ title, message, onClose }: {
  readonly title: string;
  readonly message: string;
  readonly onClose: () => void;
}) {
  return (
    <ModalDialog
      title={title}
      titleId="file-message-title"
      className="file-modal file-message-dialog"
      onCancel={onClose}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" autoFocus onClick={onClose}>Close</button>
        </div>
      }
    >
      <p>{message}</p>
    </ModalDialog>
  );
}
