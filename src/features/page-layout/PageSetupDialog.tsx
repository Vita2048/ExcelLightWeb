import { useEffect, useId, useRef, useState } from 'react';
import {
  formatPrintAreaAddress,
  formatRepeatColumns,
  formatRepeatRows,
  parsePrintAreaAddress,
  parseRepeatColumns,
  parseRepeatRows,
} from '../../application/page-setup-commands';
import { resolveMeasurementUnit } from './measurement-unit';
import {
  buildHeaderFooterPresets,
  expandHeaderFooterText,
  formatPaperDimensions,
  headerFooterTokens,
  inchesToUnit,
  pageSetupLimits,
  paperSizes,
  printQualityOptions,
  resolvePageSetup,
  unitToInches,
  type HeaderFooterPreset,
  type HeaderFooterSection,
  type PageHeaderFooter,
  type PageOrder,
  type PageOrientation,
  type PaperSizeCode,
  type PrintCellErrorsMode,
  type PrintCommentsMode,
  type SheetPageSetup,
} from '../../core/page-setup';
import { DialogActions, DialogTabs, ModalDialog } from '../dialogs';
import type { PageSetupDialogTab } from './PageLayoutRibbon';

const tabs: readonly PageSetupDialogTab[] = ['Page', 'Margins', 'Header/Footer', 'Sheet'];

type SectionSlot = 'oddHeader' | 'oddFooter' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter';

function matchingPresetIndex(
  section: HeaderFooterSection | undefined,
  presets: readonly HeaderFooterPreset[],
): string {
  const left = section?.left ?? '';
  const center = section?.center ?? '';
  const right = section?.right ?? '';
  if (!left && !center && !right) return '0';
  const idx = presets.findIndex(p =>
    (p.section?.left ?? '') === left &&
    (p.section?.center ?? '') === center &&
    (p.section?.right ?? '') === right,
  );
  return idx >= 0 ? String(idx) : 'custom';
}

function OrientationPageIcon({ landscape = false }: { landscape?: boolean }) {
  return landscape ? (
    <svg className="page-setup-orient-icon" width="44" height="34" viewBox="0 0 44 34" aria-hidden="true">
      <path d="M2 2 H34 L42 10 V32 H2 Z M34 2 V10 H42" fill="var(--sheet)" stroke="var(--text)" strokeWidth="1.4" strokeLinejoin="round" />
      <text x="21" y="25" textAnchor="middle" fontSize="18" fontWeight="700" fontFamily="Georgia, serif" fill="var(--text)">A</text>
    </svg>
  ) : (
    <svg className="page-setup-orient-icon" width="34" height="44" viewBox="0 0 34 44" aria-hidden="true">
      <path d="M2 2 H24 L32 10 V42 H2 Z M24 2 V10 H32" fill="var(--sheet)" stroke="var(--text)" strokeWidth="1.4" strokeLinejoin="round" />
      <text x="17" y="30" textAnchor="middle" fontSize="19" fontWeight="700" fontFamily="Georgia, serif" fill="var(--text)">A</text>
    </svg>
  );
}

function PageOrderDiagram({ order }: { order: PageOrder }) {
  return (
    <svg className="page-setup-order-diagram" width="96" height="62" viewBox="0 0 96 62" aria-hidden="true">
      <rect x="4" y="4" width="38" height="24" fill="var(--sheet)" stroke="var(--muted)" strokeWidth="1" />
      <rect x="54" y="4" width="38" height="24" fill="var(--sheet)" stroke="var(--muted)" strokeWidth="1" />
      <rect x="4" y="34" width="38" height="24" fill="var(--sheet)" stroke="var(--muted)" strokeWidth="1" />
      <rect x="54" y="34" width="38" height="24" fill="var(--sheet)" stroke="var(--muted)" strokeWidth="1" />
      {[8, 13, 18, 23, 38, 43, 48, 53].map(y => (
        <g key={y} stroke="var(--dialog-divider)" strokeWidth="0.9">
          <line x1="9" y1={y} x2="37" y2={y} />
          <line x1="59" y1={y} x2="87" y2={y} />
        </g>
      ))}
      {order === 'downThenOver' ? (
        <path
          d="M23 12 V50 L73 12 V48 M68 43 L73 50 L78 43"
          fill="none"
          stroke="var(--accent)"
          strokeWidth="2.4"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      ) : (
        <path
          d="M14 16 H80 L14 46 H78 M73 41 L80 46 L73 51"
          fill="none"
          stroke="var(--accent)"
          strokeWidth="2.4"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      )}
    </svg>
  );
}

function CustomHeaderFooterDialog({
  mode,
  hf,
  sheetName,
  userName,
  onSave,
  onCancel,
}: {
  mode: 'header' | 'footer';
  hf: PageHeaderFooter;
  sheetName: string;
  userName?: string | undefined;
  onSave: (next: PageHeaderFooter) => void;
  onCancel: () => void;
}) {
  const isHeader = mode === 'header';
  const defaultSlot: SectionSlot = isHeader ? 'oddHeader' : 'oddFooter';
  const slotChoices: readonly { value: SectionSlot; label: string }[] = [
    { value: defaultSlot, label: hf.differentOddEven ? (isHeader ? 'Odd Header' : 'Odd Footer') : (isHeader ? 'Header' : 'Footer') },
    ...(hf.differentOddEven
      ? [{ value: (isHeader ? 'evenHeader' : 'evenFooter') as SectionSlot, label: isHeader ? 'Even Header' : 'Even Footer' }]
      : []),
    ...(hf.differentFirst
      ? [{ value: (isHeader ? 'firstHeader' : 'firstFooter') as SectionSlot, label: isHeader ? 'First Page Header' : 'First Page Footer' }]
      : []),
  ];

  const [draft, setDraft] = useState<PageHeaderFooter>(hf);
  const [slot, setSlot] = useState<SectionSlot>(defaultSlot);
  const focusedPart = useRef<'left' | 'center' | 'right'>('center');
  const section = draft[slot] ?? {};
  const previewCtx = { page: 1, pages: 3, tabName: sheetName, fileName: 'Workbook', ...(userName !== undefined ? { userName } : {}) };

  function updatePart(part: 'left' | 'center' | 'right', value: string) {
    setDraft(prev => ({
      ...prev,
      [slot]: {
        ...(prev[slot] ?? {}),
        [part]: value,
      },
    }));
  }

  function insertToken(token: string) {
    const part = focusedPart.current;
    const current = section[part] ?? '';
    if (current.length + token.length > pageSetupLimits.maxHeaderFooterLength) return;
    updatePart(part, `${current}${token}`);
  }

  return (
    <ModalDialog
      title={isHeader ? 'Header' : 'Footer'}
      ariaLabel={isHeader ? 'Custom Header' : 'Custom Footer'}
      className="page-setup-custom-hf-dialog"
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
      onSubmit={event => {
        event.preventDefault();
        event.stopPropagation();
        onSave(draft);
      }}
      onCancel={onCancel}
    >
      <div className="page-setup-custom-hf-body">
        {slotChoices.length > 1 && (
          <label className="page-setup-field-row">
            <span>Section:</span>
            <select
              aria-label="Custom section selector"
              value={slot}
              onChange={e => setSlot(e.currentTarget.value as SectionSlot)}
            >
              {slotChoices.map(opt => (
                <option key={opt.value} value={opt.value}>{opt.label}</option>
              ))}
            </select>
          </label>
        )}

        <div className="page-setup-hf-tokens" role="toolbar" aria-label="Insert header or footer token">
          {headerFooterTokens.map(tok => (
            <button
              key={tok.token}
              type="button"
              className="page-setup-token-btn"
              title={tok.label}
              onClick={() => insertToken(tok.token)}
            >
              {tok.token}
            </button>
          ))}
        </div>

        <div className="page-setup-hf-sections">
          {(['left', 'center', 'right'] as const).map(part => (
            <label key={part} className="page-setup-hf-part">
              <span>{part[0]!.toUpperCase() + part.slice(1)} section:</span>
              <input
                type="text"
                aria-label={`${part} section`}
                maxLength={pageSetupLimits.maxHeaderFooterLength}
                value={section[part] ?? ''}
                onFocus={() => { focusedPart.current = part; }}
                onChange={e => updatePart(part, e.currentTarget.value)}
              />
            </label>
          ))}
        </div>

        <div className="page-setup-hf-preview" aria-label="Live preview">
          <span>{expandHeaderFooterText(section.left ?? '', previewCtx)}</span>
          <span className="page-setup-hf-preview-center">{expandHeaderFooterText(section.center ?? '', previewCtx)}</span>
          <span className="page-setup-hf-preview-right">{expandHeaderFooterText(section.right ?? '', previewCtx)}</span>
        </div>
      </div>
    </ModalDialog>
  );
}

export interface PageSetupDialogProps {
  readonly sheetName: string;
  readonly fileName?: string | undefined;
  readonly userName?: string | undefined;
  readonly pageSetup?: SheetPageSetup | undefined;
  readonly initialTab: PageSetupDialogTab;
  readonly locale?: string | undefined;
  readonly rulerUnits?: import('../../core/page-setup').RulerUnitsPreference | undefined;
  readonly rangePicking?: boolean;
  readonly printAreaDraft?: string | undefined;
  readonly repeatRowsDraft?: string | undefined;
  readonly repeatColsDraft?: string | undefined;
  readonly onPickPrintArea: (current: string) => void;
  readonly onPickRepeatRows: (current: string) => void;
  readonly onPickRepeatCols: (current: string) => void;
  readonly onPrintPreview?: ((setup: SheetPageSetup | undefined) => void) | undefined;
  readonly onSubmit: (setup: SheetPageSetup | undefined) => void;
  readonly onCancel: () => void;
}

export function PageSetupDialog({
  sheetName,
  fileName,
  userName,
  pageSetup,
  initialTab,
  locale,
  rulerUnits,
  rangePicking = false,
  printAreaDraft,
  repeatRowsDraft,
  repeatColsDraft,
  onPickPrintArea,
  onPickRepeatRows,
  onPickRepeatCols,
  onPrintPreview,
  onSubmit,
  onCancel,
}: PageSetupDialogProps) {
  const resolved = resolvePageSetup(pageSetup);
  const headerPresets = buildHeaderFooterPresets({ sheetName, fileName, userName });
  const unit = resolveMeasurementUnit(rulerUnits, locale);
  const maxMarginDisplay = unit === 'mm'
    ? Math.round(pageSetupLimits.maxMarginInches * 25.4 * 10) / 10
    : unit === 'cm'
      ? Math.round(pageSetupLimits.maxMarginInches * 2.54 * 100) / 100
      : pageSetupLimits.maxMarginInches;
  const marginStep = unit === 'mm' ? 1 : unit === 'cm' ? 0.1 : 0.05;
  const idPrefix = useId();
  const [tab, setTab] = useState<PageSetupDialogTab>(initialTab);
  const [error, setError] = useState('');
  const [customHfMode, setCustomHfMode] = useState<'header' | 'footer' | undefined>();

  // Page tab state
  const [orientation, setOrientation] = useState<PageOrientation>(resolved.orientation);
  const [paperSize, setPaperSize] = useState<PaperSizeCode>(resolved.paperSize);
  const [scaleKind, setScaleKind] = useState<'percent' | 'fitTo'>(resolved.scaleMode.kind);
  const [percent, setPercent] = useState(
    String(resolved.scaleMode.kind === 'percent' ? resolved.scaleMode.percent : 100),
  );
  const [fitWidth, setFitWidth] = useState(
    String(resolved.scaleMode.kind === 'fitTo' ? resolved.scaleMode.width : 1),
  );
  const [fitHeight, setFitHeight] = useState(
    String(resolved.scaleMode.kind === 'fitTo' ? resolved.scaleMode.height : 1),
  );
  const [printQualityDpi, setPrintQualityDpi] = useState(resolved.printQualityDpi);
  const [firstPageNumberText, setFirstPageNumberText] = useState(
    resolved.firstPageNumber !== undefined ? String(resolved.firstPageNumber) : 'Auto',
  );

  // Margins tab state (stored in display unit: cm or in)
  const [margins, setMargins] = useState({
    top: String(inchesToUnit(resolved.margins.top, unit)),
    bottom: String(inchesToUnit(resolved.margins.bottom, unit)),
    left: String(inchesToUnit(resolved.margins.left, unit)),
    right: String(inchesToUnit(resolved.margins.right, unit)),
    header: String(inchesToUnit(resolved.margins.header, unit)),
    footer: String(inchesToUnit(resolved.margins.footer, unit)),
  });
  const [centerHorizontally, setCenterHorizontally] = useState(resolved.sheetOptions.centerHorizontally);
  const [centerVertically, setCenterVertically] = useState(resolved.sheetOptions.centerVertically);

  // Header/Footer tab state
  const [hf, setHf] = useState<PageHeaderFooter>(resolved.headerFooter ?? {});

  // Sheet tab state
  const [printAreaText, setPrintAreaText] = useState(formatPrintAreaAddress(resolved.printArea));
  const [repeatRowsText, setRepeatRowsText] = useState(formatRepeatRows(resolved.printTitles?.repeatRows));
  const [repeatColsText, setRepeatColsText] = useState(formatRepeatColumns(resolved.printTitles?.repeatColumns));
  const [printGridlines, setPrintGridlines] = useState(resolved.sheetOptions.printGridlines);
  const [printHeadings, setPrintHeadings] = useState(resolved.sheetOptions.printHeadings);
  const [blackAndWhite, setBlackAndWhite] = useState(resolved.sheetOptions.blackAndWhite);
  const [draftQuality, setDraftQuality] = useState(resolved.sheetOptions.draftQuality);
  const [printComments, setPrintComments] = useState<PrintCommentsMode>(resolved.sheetOptions.printComments);
  const [cellErrorsAs, setCellErrorsAs] = useState<PrintCellErrorsMode>(resolved.sheetOptions.cellErrorsAs);
  const [pageOrder, setPageOrder] = useState<PageOrder>(resolved.sheetOptions.pageOrder);

  useEffect(() => {
    if (printAreaDraft !== undefined) setPrintAreaText(printAreaDraft);
  }, [printAreaDraft]);

  useEffect(() => {
    if (repeatRowsDraft !== undefined) setRepeatRowsText(repeatRowsDraft);
  }, [repeatRowsDraft]);

  useEffect(() => {
    if (repeatColsDraft !== undefined) setRepeatColsText(repeatColsDraft);
  }, [repeatColsDraft]);

  function buildValidatedSetup(): SheetPageSetup | null {
    setError('');
    const rawMargins = {
      top: Number(margins.top),
      bottom: Number(margins.bottom),
      left: Number(margins.left),
      right: Number(margins.right),
      header: Number(margins.header),
      footer: Number(margins.footer),
    };
    for (const [key, val] of Object.entries(rawMargins)) {
      if (!Number.isFinite(val) || val < 0 || val > maxMarginDisplay) {
        setTab('Margins');
        setError(`Margin "${key}" must be between 0 and ${maxMarginDisplay} ${unit}.`);
        return null;
      }
    }
    const parsedMargins = {
      top: unitToInches(rawMargins.top, unit),
      bottom: unitToInches(rawMargins.bottom, unit),
      left: unitToInches(rawMargins.left, unit),
      right: unitToInches(rawMargins.right, unit),
      header: unitToInches(rawMargins.header, unit),
      footer: unitToInches(rawMargins.footer, unit),
    };

    let scaleMode: SheetPageSetup['scaleMode'];
    if (scaleKind === 'percent') {
      const p = Number.parseInt(percent, 10);
      if (!Number.isInteger(p) || p < pageSetupLimits.minScale || p > pageSetupLimits.maxScale) {
        setTab('Page');
        setError(`Scaling must be between ${pageSetupLimits.minScale}% and ${pageSetupLimits.maxScale}%.`);
        return null;
      }
      scaleMode = { kind: 'percent', percent: p };
    } else {
      const w = fitWidth.trim() === '' ? 0 : Number.parseInt(fitWidth, 10);
      const h = fitHeight.trim() === '' ? 0 : Number.parseInt(fitHeight, 10);
      if (!Number.isInteger(w) || w < 0 || w > pageSetupLimits.maxFitPages ||
          !Number.isInteger(h) || h < 0 || h > pageSetupLimits.maxFitPages) {
        setTab('Page');
        setError(`Fit-to page counts must be between 0 and ${pageSetupLimits.maxFitPages}.`);
        return null;
      }
      scaleMode = { kind: 'fitTo', width: w, height: h };
    }

    let firstPageNumber: number | undefined;
    const fpTrim = firstPageNumberText.trim();
    if (fpTrim && fpTrim.toLowerCase() !== 'auto') {
      const fp = Number.parseInt(fpTrim, 10);
      if (!/^\d+$/.test(fpTrim) || !Number.isInteger(fp) || fp < 1 || fp > 9999) {
        setTab('Page');
        setError('First page number must be "Auto" or an integer between 1 and 9999.');
        return null;
      }
      firstPageNumber = fp;
    }

    const parsedArea = parsePrintAreaAddress(printAreaText);
    if (parsedArea === 'invalid') {
      setTab('Sheet');
      setError('Print area must be a valid cell reference or range (e.g. $A$1:$D$20).');
      return null;
    }

    const parsedRows = parseRepeatRows(repeatRowsText);
    if (parsedRows === 'invalid') {
      setTab('Sheet');
      setError('Rows to repeat at top must be a row range (e.g. $1:$2).');
      return null;
    }

    const parsedCols = parseRepeatColumns(repeatColsText);
    if (parsedCols === 'invalid') {
      setTab('Sheet');
      setError('Columns to repeat at left must be a column range (e.g. $A:$B).');
      return null;
    }

    return {
      orientation,
      paperSize,
      margins: parsedMargins,
      scaleMode,
      printQualityDpi,
      ...(firstPageNumber !== undefined ? { firstPageNumber } : {}),
      ...(parsedArea ? { printArea: parsedArea } : {}),
      ...(parsedRows || parsedCols
        ? {
            printTitles: {
              ...(parsedRows ? { repeatRows: parsedRows } : {}),
              ...(parsedCols ? { repeatColumns: parsedCols } : {}),
            },
          }
        : {}),
      ...(resolved.rowBreaks.length > 0 ? { rowBreaks: resolved.rowBreaks } : {}),
      ...(resolved.colBreaks.length > 0 ? { colBreaks: resolved.colBreaks } : {}),
      headerFooter: hf,
      sheetOptions: {
        printGridlines,
        printHeadings,
        centerHorizontally,
        centerVertically,
        pageOrder,
        blackAndWhite,
        draftQuality,
        printComments,
        cellErrorsAs,
      },
    };
  }

  function handleCommit() {
    const nextSetup = buildValidatedSetup();
    if (nextSetup) onSubmit(nextSetup);
  }

  function handlePrintPreview() {
    const nextSetup = buildValidatedSetup();
    if (nextSetup) onPrintPreview?.(nextSetup);
  }

  const previewCtx = { page: 1, pages: 3, tabName: sheetName, fileName: 'Workbook', ...(userName !== undefined ? { userName } : {}) };
  const headerPresetVal = matchingPresetIndex(hf.oddHeader, headerPresets);
  const footerPresetVal = matchingPresetIndex(hf.oddFooter, headerPresets);

  return (
    <>
      <ModalDialog
        title="Page Setup"
        ariaLabel="Page Setup"
        className="page-setup-dialog"
        rawBody
        suspended={rangePicking || Boolean(customHfMode)}
        subHeader={
          <DialogTabs
            ariaLabel="Page Setup sections"
            tabs={tabs.map(t => ({
              id: t,
              label: t,
              tabId: `${idPrefix}-${t}`,
              controls: `${idPrefix}-panel-${t}`,
            }))}
            activeTab={tab}
            onSelect={setTab}
          />
        }
        footer={
          <DialogActions
            leftSlot={onPrintPreview ? (
              <div className="page-setup-footer-shortcuts">
                <button type="button" onClick={handlePrintPreview}>Print...</button>
                <button type="button" onClick={handlePrintPreview}>Print Preview</button>
              </div>
            ) : undefined}
            onCancel={onCancel}
            confirmLabel="OK"
          />
        }
        onSubmit={event => {
          event.preventDefault();
          handleCommit();
        }}
        onCancel={onCancel}
      >
        <div className="el-dialog-tabpane page-setup-tabpane">
          {/* PAGE TAB */}
          <div role="tabpanel" id={`${idPrefix}-panel-Page`} aria-labelledby={`${idPrefix}-Page`} aria-hidden={tab !== 'Page'} inert={tab !== 'Page'} className={`page-setup-tab page-setup-page-tab${tab !== 'Page' ? ' is-inactive' : ''}`}>
            <section>
              <h3 className="el-dialog-section-title">Orientation</h3>
              <div className="page-setup-orient-row">
                <label className="page-setup-orient-option">
                  <input
                    type="radio"
                    name="page-orientation"
                    checked={orientation === 'portrait'}
                    onChange={() => setOrientation('portrait')}
                  />
                  <OrientationPageIcon />
                  <span>Portrait</span>
                </label>
                <label className="page-setup-orient-option">
                  <input
                    type="radio"
                    name="page-orientation"
                    checked={orientation === 'landscape'}
                    onChange={() => setOrientation('landscape')}
                  />
                  <OrientationPageIcon landscape />
                  <span>Landscape</span>
                </label>
              </div>
            </section>

            <section>
              <h3 className="el-dialog-section-title">Scaling</h3>
              <div className="page-setup-scaling-stack">
                <div className="page-setup-scale-line">
                  <label>
                    <input
                      type="radio"
                      name="page-scale-kind"
                      checked={scaleKind === 'percent'}
                      onChange={() => setScaleKind('percent')}
                    />
                    <span>Adjust to:</span>
                  </label>
                  <input
                    type="number"
                    aria-label="Adjust to percent"
                    min={pageSetupLimits.minScale}
                    max={pageSetupLimits.maxScale}
                    disabled={scaleKind !== 'percent'}
                    value={percent}
                    onChange={e => setPercent(e.currentTarget.value)}
                  />
                  <span>% normal size</span>
                </div>
                <div className="page-setup-scale-line">
                  <label>
                    <input
                      type="radio"
                      name="page-scale-kind"
                      checked={scaleKind === 'fitTo'}
                      onChange={() => setScaleKind('fitTo')}
                    />
                    <span>Fit to:</span>
                  </label>
                  <input
                    type="number"
                    aria-label="Fit pages wide"
                    min={0}
                    max={pageSetupLimits.maxFitPages}
                    disabled={scaleKind !== 'fitTo'}
                    value={fitWidth}
                    onChange={e => setFitWidth(e.currentTarget.value)}
                  />
                  <span>page(s) wide by</span>
                  <input
                    type="number"
                    aria-label="Fit pages tall"
                    min={0}
                    max={pageSetupLimits.maxFitPages}
                    disabled={scaleKind !== 'fitTo'}
                    value={fitHeight}
                    onChange={e => setFitHeight(e.currentTarget.value)}
                  />
                  <span>tall</span>
                </div>
              </div>
            </section>

            <div className="page-setup-divider" />

            <label className="page-setup-field-row">
              <span>Paper size:</span>
              <select
                aria-label="Paper size"
                value={paperSize}
                onChange={e => setPaperSize(e.currentTarget.value as PaperSizeCode)}
              >
                {paperSizes.map(p => (
                  <option key={p.code} value={p.code}>
                    {p.label} ({formatPaperDimensions(p, unit, locale)})
                  </option>
                ))}
              </select>
            </label>

            <label className="page-setup-field-row">
              <span>Print quality:</span>
              <select
                aria-label="Print quality"
                value={printQualityDpi}
                onChange={e => setPrintQualityDpi(Number(e.currentTarget.value))}
              >
                {printQualityOptions.map(dpi => (
                  <option key={dpi} value={dpi}>
                    {dpi} dpi
                  </option>
                ))}
              </select>
            </label>

            <label className="page-setup-field-row">
              <span>First page number:</span>
              <input
                type="text"
                className="page-setup-first-page-input"
                aria-label="First page number"
                value={firstPageNumberText}
                onChange={e => setFirstPageNumberText(e.currentTarget.value)}
              />
            </label>
          </div>

          {/* MARGINS TAB */}
          <div role="tabpanel" id={`${idPrefix}-panel-Margins`} aria-labelledby={`${idPrefix}-Margins`} aria-hidden={tab !== 'Margins'} inert={tab !== 'Margins'} className={`page-setup-tab page-setup-margins-tab${tab !== 'Margins' ? ' is-inactive' : ''}`}>
            <div className="page-setup-margins-spatial">
              <div className="page-setup-margins-top">
                <label className="page-setup-margin-field">
                  <span>Top:</span>
                  <input
                    type="number"
                    aria-label="Top margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.top}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, top: val }));
                    }}
                  />
                </label>
                <label className="page-setup-margin-field">
                  <span>Header:</span>
                  <input
                    type="number"
                    aria-label="Header margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.header}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, header: val }));
                    }}
                  />
                </label>
              </div>

              <div className="page-setup-margins-middle">
                <label className="page-setup-margin-field">
                  <span>Left:</span>
                  <input
                    type="number"
                    aria-label="Left margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.left}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, left: val }));
                    }}
                  />
                </label>

                <div className={`page-setup-margin-preview ${orientation}`} aria-hidden="true">
                  <div className="page-setup-margin-sheet">
                    <div
                      className="page-setup-margin-content"
                      style={{
                        top: `${Math.min(35, unitToInches(Number(margins.top || 0), unit) * 16)}%`,
                        bottom: `${Math.min(35, unitToInches(Number(margins.bottom || 0), unit) * 16)}%`,
                        left: `${Math.min(35, unitToInches(Number(margins.left || 0), unit) * 16)}%`,
                        right: `${Math.min(35, unitToInches(Number(margins.right || 0), unit) * 16)}%`,
                        justifyContent: centerHorizontally ? 'center' : 'flex-start',
                        alignItems: centerVertically ? 'center' : 'flex-start',
                      }}
                    >
                      <div className="page-setup-mini-grid" />
                    </div>
                  </div>
                </div>

                <label className="page-setup-margin-field">
                  <span>Right:</span>
                  <input
                    type="number"
                    aria-label="Right margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.right}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, right: val }));
                    }}
                  />
                </label>
              </div>

              <div className="page-setup-margins-bottom">
                <label className="page-setup-margin-field">
                  <span>Bottom:</span>
                  <input
                    type="number"
                    aria-label="Bottom margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.bottom}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, bottom: val }));
                    }}
                  />
                </label>
                <label className="page-setup-margin-field">
                  <span>Footer:</span>
                  <input
                    type="number"
                    aria-label="Footer margin"
                    step={marginStep}
                    min={0}
                    max={maxMarginDisplay}
                    value={margins.footer}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      setMargins(prev => ({ ...prev, footer: val }));
                    }}
                  />
                </label>
              </div>
            </div>

            <section>
              <h3 className="el-dialog-section-title">Center on page</h3>
              <div className="page-setup-check-stack">
                <label>
                  <input
                    type="checkbox"
                    checked={centerHorizontally}
                    onChange={e => setCenterHorizontally(e.currentTarget.checked)}
                  /> Horizontally
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={centerVertically}
                    onChange={e => setCenterVertically(e.currentTarget.checked)}
                  /> Vertically
                </label>
              </div>
            </section>
          </div>

          {/* HEADER/FOOTER TAB */}
          <div role="tabpanel" id={`${idPrefix}-panel-Header/Footer`} aria-labelledby={`${idPrefix}-Header/Footer`} aria-hidden={tab !== 'Header/Footer'} inert={tab !== 'Header/Footer'} className={`page-setup-tab page-setup-hf-tab${tab !== 'Header/Footer' ? ' is-inactive' : ''}`}>
            <div className="page-setup-hf-preview" aria-label="Header preview">
              <span>{expandHeaderFooterText(hf.oddHeader?.left ?? '', previewCtx)}</span>
              <span className="page-setup-hf-preview-center">{expandHeaderFooterText(hf.oddHeader?.center ?? '', previewCtx)}</span>
              <span className="page-setup-hf-preview-right">{expandHeaderFooterText(hf.oddHeader?.right ?? '', previewCtx)}</span>
            </div>

            <label className="page-setup-hf-select">
              <span>Header:</span>
              <select
                aria-label="Header preset"
                value={headerPresetVal}
                onChange={e => {
                  const val = e.currentTarget.value;
                  if (val === 'custom') return;
                  const preset = headerPresets[Number(val)];
                  if (!preset) return;
                  setHf(prev => {
                    const { oddHeader: _old, ...rest } = prev;
                    return preset.section ? { ...rest, oddHeader: preset.section } : rest;
                  });
                }}
              >
                {headerPresets.map((p, idx) => (
                  <option key={p.label} value={String(idx)}>{p.label}</option>
                ))}
                {headerPresetVal === 'custom' && <option value="custom">(custom)</option>}
              </select>
            </label>

            <div className="page-setup-hf-buttons">
              <button type="button" onClick={() => setCustomHfMode('header')}>Custom Header...</button>
              <button type="button" onClick={() => setCustomHfMode('footer')}>Custom Footer...</button>
            </div>

            <label className="page-setup-hf-select">
              <span>Footer:</span>
              <select
                aria-label="Footer preset"
                value={footerPresetVal}
                onChange={e => {
                  const val = e.currentTarget.value;
                  if (val === 'custom') return;
                  const preset = headerPresets[Number(val)];
                  if (!preset) return;
                  setHf(prev => {
                    const { oddFooter: _old, ...rest } = prev;
                    return preset.section ? { ...rest, oddFooter: preset.section } : rest;
                  });
                }}
              >
                {headerPresets.map((p, idx) => (
                  <option key={p.label} value={String(idx)}>{p.label}</option>
                ))}
                {footerPresetVal === 'custom' && <option value="custom">(custom)</option>}
              </select>
            </label>

            <div className="page-setup-hf-preview" aria-label="Footer preview">
              <span>{expandHeaderFooterText(hf.oddFooter?.left ?? '', previewCtx)}</span>
              <span className="page-setup-hf-preview-center">{expandHeaderFooterText(hf.oddFooter?.center ?? '', previewCtx)}</span>
              <span className="page-setup-hf-preview-right">{expandHeaderFooterText(hf.oddFooter?.right ?? '', previewCtx)}</span>
            </div>

            <div className="page-setup-check-grid">
              <label>
                <input
                  type="checkbox"
                  checked={Boolean(hf.differentOddEven)}
                  onChange={e => {
                    const checked = e.currentTarget.checked;
                    setHf(prev => ({ ...prev, differentOddEven: checked }));
                  }}
                /> Different odd and even pages
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={hf.scaleWithDoc !== false}
                  onChange={e => {
                    const checked = e.currentTarget.checked;
                    setHf(prev => ({ ...prev, scaleWithDoc: checked }));
                  }}
                /> Scale with document
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={Boolean(hf.differentFirst)}
                  onChange={e => {
                    const checked = e.currentTarget.checked;
                    setHf(prev => ({ ...prev, differentFirst: checked }));
                  }}
                /> Different first page
              </label>
              <label>
                <input
                  type="checkbox"
                  checked={hf.alignWithMargins !== false}
                  onChange={e => {
                    const checked = e.currentTarget.checked;
                    setHf(prev => ({ ...prev, alignWithMargins: checked }));
                  }}
                /> Align with page margins
              </label>
            </div>
          </div>

          {/* SHEET TAB */}
          <div role="tabpanel" id={`${idPrefix}-panel-Sheet`} aria-labelledby={`${idPrefix}-Sheet`} aria-hidden={tab !== 'Sheet'} inert={tab !== 'Sheet'} className={`page-setup-tab page-setup-sheet-tab${tab !== 'Sheet' ? ' is-inactive' : ''}`}>
            <label className="page-setup-range-row">
              <span>Print area:</span>
              <input
                type="text"
                aria-label="Print area"
                placeholder="e.g. $A$1:$D$20"
                value={printAreaText}
                onChange={e => setPrintAreaText(e.currentTarget.value)}
              />
              <button
                type="button"
                className="range-pick-trigger"
                aria-label="Pick print area"
                title="Select print area on sheet"
                onClick={() => onPickPrintArea(printAreaText)}
              >
                ...
              </button>
            </label>

            <section>
              <h3 className="el-dialog-section-title">Print titles</h3>
              <div className="page-setup-titles-stack">
                <label className="page-setup-range-row">
                  <span>Rows to repeat at top:</span>
                  <input
                    type="text"
                    aria-label="Rows to repeat at top"
                    placeholder="e.g. $1:$2"
                    value={repeatRowsText}
                    onChange={e => setRepeatRowsText(e.currentTarget.value)}
                  />
                  <button
                    type="button"
                    className="range-pick-trigger"
                    aria-label="Pick rows to repeat at top"
                    title="Select rows on sheet"
                    onClick={() => onPickRepeatRows(repeatRowsText)}
                  >
                    ...
                  </button>
                </label>
                <label className="page-setup-range-row">
                  <span>Columns to repeat at left:</span>
                  <input
                    type="text"
                    aria-label="Columns to repeat at left"
                    placeholder="e.g. $A:$B"
                    value={repeatColsText}
                    onChange={e => setRepeatColsText(e.currentTarget.value)}
                  />
                  <button
                    type="button"
                    className="range-pick-trigger"
                    aria-label="Pick columns to repeat at left"
                    title="Select columns on sheet"
                    onClick={() => onPickRepeatCols(repeatColsText)}
                  >
                    ...
                  </button>
                </label>
              </div>
            </section>

            <section>
              <h3 className="el-dialog-section-title">Print</h3>
              <div className="page-setup-check-grid">
                <label>
                  <input
                    type="checkbox"
                    checked={printGridlines}
                    onChange={e => setPrintGridlines(e.currentTarget.checked)}
                  /> Gridlines
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={printHeadings}
                    onChange={e => setPrintHeadings(e.currentTarget.checked)}
                  /> Row and column headings
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={blackAndWhite}
                    onChange={e => setBlackAndWhite(e.currentTarget.checked)}
                  /> Black and white
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={draftQuality}
                    onChange={e => setDraftQuality(e.currentTarget.checked)}
                  /> Draft quality
                </label>
              </div>
              <div className="page-setup-sheet-selects">
                <label className="page-setup-inline-select">
                  <span>Comments and notes:</span>
                  <select
                    aria-label="Comments and notes"
                    value={printComments}
                    onChange={e => setPrintComments(e.currentTarget.value as PrintCommentsMode)}
                  >
                    <option value="none">(None)</option>
                    <option value="atEnd">At end of sheet</option>
                    <option value="asDisplayed">As displayed on sheet</option>
                  </select>
                </label>
                <label className="page-setup-inline-select">
                  <span>Cell errors as:</span>
                  <select
                    aria-label="Cell errors as"
                    value={cellErrorsAs}
                    onChange={e => setCellErrorsAs(e.currentTarget.value as PrintCellErrorsMode)}
                  >
                    <option value="displayed">displayed</option>
                    <option value="blank">&lt;blank&gt;</option>
                    <option value="dash">--</option>
                    <option value="na">#N/A</option>
                  </select>
                </label>
              </div>
            </section>

            <section>
              <h3 className="el-dialog-section-title">Page order</h3>
              <div className="page-setup-order-row">
                <div className="page-setup-check-stack">
                  <label>
                    <input
                      type="radio"
                      name="page-order"
                      checked={pageOrder === 'downThenOver'}
                      onChange={() => setPageOrder('downThenOver')}
                    /> Down, then over
                  </label>
                  <label>
                    <input
                      type="radio"
                      name="page-order"
                      checked={pageOrder === 'overThenDown'}
                      onChange={() => setPageOrder('overThenDown')}
                    /> Over, then down
                  </label>
                </div>
                <PageOrderDiagram order={pageOrder} />
              </div>
            </section>
          </div>
        </div>
        {error && <p className="el-dialog-error" role="alert">{error}</p>}
      </ModalDialog>

      {customHfMode && (
        <CustomHeaderFooterDialog
          mode={customHfMode}
          hf={hf}
          sheetName={sheetName}
          userName={userName}
          onSave={next => {
            setHf(next);
            setCustomHfMode(undefined);
          }}
          onCancel={() => setCustomHfMode(undefined)}
        />
      )}
    </>
  );
}
