import { useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import {
  pivotStyleElementKeys,
  pivotStyleElementLabels,
  type CustomPivotStyle,
  type CustomPivotStyleId,
  type PivotStyleElementKey,
} from '../../core/pivot-style';
import type { TableElementFormat } from '../../core/table-style';
import type { WorkbookTheme } from '../../core/theme';
import type { BorderEditorState } from '../../application/border-commands';
import { updateAppearance, type AppearancePatch } from '../../core/formats/appearance';
import type { BorderDraft } from '../../core/formats/borders';
import type { CellBorder, CellFill, CellStyle } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';
import { FormatCellsDialog } from '../formatting/FormatCellsDialog';

export interface NewPivotStyleDialogProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly existingCount: number;
  readonly mode?: 'new' | 'modify' | 'duplicate';
  readonly initialStyle?: CustomPivotStyle | undefined;
  readonly initialSetAsDefault?: boolean | undefined;
  readonly onSubmit: (style: CustomPivotStyle, setAsDefault: boolean) => void;
  readonly onCancel: () => void;
}

const stripeKeys = new Set<PivotStyleElementKey>([
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
]);
const stripeSizes = [1, 2, 3, 4, 5, 6, 7, 8, 9] as const;

function hasAnyFormat(fmt: TableElementFormat | undefined): boolean {
  if (!fmt) return false;
  return Boolean(
    fmt.fillRgb ||
    fmt.fillDetails ||
    fmt.textRgb ||
    fmt.bold !== undefined ||
    fmt.italic !== undefined ||
    fmt.underline !== undefined ||
    fmt.strikethrough !== undefined ||
    fmt.borderRgb ||
    fmt.borderOuter !== undefined ||
    fmt.borderInner !== undefined,
  );
}

function summarizeFormat(fmt: TableElementFormat | undefined): string {
  if (!hasAnyFormat(fmt)) return 'No formatting set.';
  const parts: string[] = [];
  if (fmt!.bold && fmt!.italic) parts.push('Bold Italic');
  else if (fmt!.bold) parts.push('Bold');
  else if (fmt!.italic) parts.push('Italic');
  if (fmt!.underline) parts.push('Underline');
  if (fmt!.strikethrough) parts.push('Strikethrough');
  if (fmt!.textRgb) parts.push(`Font #${fmt!.textRgb}`);
  if (fmt!.fillRgb) parts.push(`Fill #${fmt!.fillRgb}`);
  if (fmt!.fillDetails) {
    parts.push(fmt!.fillDetails.pattern === 'gradient' ? 'Gradient' : `Pattern: ${fmt!.fillDetails.pattern}`);
  }
  if (fmt!.borderRgb) parts.push(`Border #${fmt!.borderRgb}`);
  if (fmt!.borderOuter) parts.push('Outline');
  if (fmt!.borderInner) parts.push('Inside');
  return parts.join(', ');
}

export function CustomPivotStylePreview({
  elements,
  width = 126,
  height = 104,
}: {
  readonly elements: Readonly<Partial<Record<PivotStyleElementKey, TableElementFormat>>>;
  readonly width?: number;
  readonly height?: number;
}) {
  const cols = 5;
  const rows = 8;
  const cellW = 22;
  const cellH = 12;
  const vbW = cols * cellW + 2;
  const vbH = rows * cellH + 2;

  const cells: {
    key: string;
    x: number;
    y: number;
    fill: string;
    textColor: string;
    bold: boolean;
    borderColor: string | undefined;
    borderInner: boolean;
  }[] = [];

  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const layers: (TableElementFormat | undefined)[] = [elements.wholeTable];
      if (r === 0) {
        if (c === 0) layers.push(elements.pageFieldLabels);
        else if (c === 1) layers.push(elements.pageFieldValues);
      } else if (r === 2) {
        layers.push(elements.headerRow);
      } else if (r === 3) {
        layers.push(elements.firstSubtotalRow);
        if (c === 0) layers.push(elements.firstRowSubheading);
      } else if (r === 4 || r === 5) {
        layers.push(r % 2 === 0 ? elements.firstRowStripe : elements.secondRowStripe);
        if (c === 0) layers.push(elements.firstColumn);
      } else if (r === 6) {
        layers.push(elements.blankRow);
      } else if (r === 7) {
        layers.push(elements.totalRow);
      }
      if (r >= 2 && c === cols - 1) {
        layers.push(elements.grandTotalColumn);
      }

      let fillRgb: string | undefined;
      let textRgb: string | undefined;
      let bold = false;
      let borderRgb: string | undefined;
      let borderInner = false;
      for (const layer of layers) {
        if (!layer) continue;
        if (layer.fillRgb !== undefined) fillRgb = layer.fillRgb;
        if (layer.textRgb !== undefined) textRgb = layer.textRgb;
        if (layer.bold !== undefined) bold = layer.bold;
        if (layer.borderRgb !== undefined) borderRgb = layer.borderRgb;
        if (layer.borderInner !== undefined) borderInner = layer.borderInner;
      }
      const isBlankSpacer = r === 1 || r === 6;
      cells.push({
        key: `${r}-${c}`,
        x: 1 + c * cellW,
        y: 1 + r * cellH,
        fill: r === 1 ? 'transparent' : (fillRgb ? `#${fillRgb}` : (isBlankSpacer ? 'transparent' : '#ffffff')),
        textColor: textRgb ? `#${textRgb}` : '#172B4D',
        bold,
        borderColor: borderRgb ? `#${borderRgb}` : undefined,
        borderInner,
      });
    }
  }

  return (
    <svg
      width={width}
      height={height}
      viewBox={`0 0 ${vbW} ${vbH}`}
      className="new-table-style-preview-svg"
      aria-label="PivotTable style preview"
    >
      <rect x="0.5" y="0.5" width={vbW - 1} height={vbH - 1} fill="#ffffff" stroke="#8a8a8a" strokeWidth="1" />
      {cells.map(cell => (
        <g key={cell.key}>
          {cell.fill !== 'transparent' && (
            <rect
              x={cell.x}
              y={cell.y}
              width={cellW}
              height={cellH}
              fill={cell.fill}
              stroke={cell.borderInner ? (cell.borderColor ?? '#c6c6c6') : undefined}
              strokeWidth={cell.borderInner ? 0.5 : 0}
            />
          )}
          {cell.fill !== 'transparent' && (
            <line
              x1={cell.x + 4}
              y1={cell.y + cellH / 2}
              x2={cell.x + cellW - 4}
              y2={cell.y + cellH / 2}
              stroke={cell.textColor}
              strokeWidth={cell.bold ? 1.5 : 1}
              strokeOpacity="0.82"
            />
          )}
        </g>
      ))}
    </svg>
  );
}

function normalizeHex6(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const clean = raw.replace(/^#/u, '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/u.test(clean) ? clean : undefined;
}

function extractElementFromStyle(fmt: TableElementFormat | undefined): CellStyle {
  if (!fmt) return {};
  const borderDetails = fmt.borderOuter || fmt.borderRgb
    ? {
      top: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
      bottom: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
      left: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
      right: { style: 'thin' as const, ...(fmt.borderRgb ? { rgb: fmt.borderRgb } : {}) },
    }
    : undefined;
  return {
    ...(fmt.fillRgb ? { fillRgb: fmt.fillRgb } : {}),
    ...(fmt.fillDetails ? { fillDetails: fmt.fillDetails } : {}),
    ...(fmt.textRgb ? { textRgb: fmt.textRgb } : {}),
    ...(fmt.bold !== undefined ? { bold: fmt.bold } : {}),
    ...(fmt.italic !== undefined ? { italic: fmt.italic } : {}),
    ...(fmt.underline !== undefined ? { underline: fmt.underline } : {}),
    ...(fmt.strikethrough !== undefined ? { strikethrough: fmt.strikethrough } : {}),
    ...(borderDetails ? { borderDetails } : {}),
  };
}

function borderStateFromElement(fmt: TableElementFormat | undefined): BorderEditorState {
  const border: CellBorder | null = fmt?.borderRgb
    ? { style: 'thin', rgb: fmt.borderRgb }
    : { style: 'thin' };
  const outer = fmt?.borderOuter ? border : null;
  const inner = fmt?.borderInner ? border : null;
  return {
    rows: 2,
    columns: 2,
    edges: {
      top: outer,
      bottom: outer,
      left: outer,
      right: outer,
      horizontal: inner,
      vertical: inner,
      diagonalUp: null,
      diagonalDown: null,
    },
  };
}

function mergeIntoElementFormat(
  prev: TableElementFormat | undefined,
  cellStyle: CellStyle,
  borderDraft?: BorderDraft,
): TableElementFormat | undefined {
  const next: {
    fillRgb?: string;
    fillDetails?: CellFill;
    textRgb?: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strikethrough?: boolean;
    borderRgb?: string;
    borderOuter?: boolean;
    borderInner?: boolean;
    stripeSize?: number;
  } = { ...(prev?.stripeSize !== undefined ? { stripeSize: prev.stripeSize } : {}) };

  const fillRgb = normalizeHex6(cellStyle.fillRgb);
  if (fillRgb) next.fillRgb = fillRgb;
  if (cellStyle.fillDetails) next.fillDetails = cellStyle.fillDetails;
  const textRgb = normalizeHex6(cellStyle.textRgb);
  if (textRgb) next.textRgb = textRgb;
  if (cellStyle.bold !== undefined) next.bold = cellStyle.bold;
  if (cellStyle.italic !== undefined) next.italic = cellStyle.italic;
  if (cellStyle.underline !== undefined) next.underline = cellStyle.underline;
  if (cellStyle.strikethrough !== undefined) next.strikethrough = cellStyle.strikethrough;

  if (borderDraft) {
    const anyOuter = Boolean(borderDraft.top || borderDraft.bottom || borderDraft.left || borderDraft.right);
    const anyInner = Boolean(borderDraft.horizontal || borderDraft.vertical);
    if (anyOuter) next.borderOuter = true;
    if (anyInner) next.borderInner = true;
    const sample = borderDraft.top ?? borderDraft.bottom ?? borderDraft.left ?? borderDraft.right ?? borderDraft.horizontal ?? borderDraft.vertical;
    const rgb = normalizeHex6(sample?.rgb);
    if (rgb) next.borderRgb = rgb;
  } else if (prev?.borderOuter || prev?.borderInner || prev?.borderRgb) {
    if (prev.borderOuter) next.borderOuter = true;
    if (prev.borderInner) next.borderInner = true;
    if (prev.borderRgb) next.borderRgb = prev.borderRgb;
  }

  return Object.keys(next).length > 0 ? next : undefined;
}

export function NewPivotStyleDialog({
  theme,
  existingCount,
  mode = 'new',
  initialStyle,
  initialSetAsDefault = false,
  onSubmit,
  onCancel,
}: NewPivotStyleDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const defaultName = mode === 'modify' && initialStyle
    ? initialStyle.name
    : mode === 'duplicate' && initialStyle
      ? `${initialStyle.name} 2`
      : `Pivot Style ${existingCount + 1}`;
  const [name, setName] = useState(defaultName);
  const [selectedKey, setSelectedKey] = useState<PivotStyleElementKey>('wholeTable');
  const [elements, setElements] = useState<Partial<Record<PivotStyleElementKey, TableElementFormat>>>(() => (
    initialStyle ? { ...initialStyle.elements } : {}
  ));
  const [setAsDefault, setSetAsDefault] = useState(initialSetAsDefault);
  const [formatOpen, setFormatOpen] = useState(false);
  const [pendingStyle, setPendingStyle] = useState<CellStyle>({});
  const [pendingBorderDraft, setPendingBorderDraft] = useState<BorderDraft | undefined>(undefined);
  const [error, setError] = useState('');

  const activeFormat = elements[selectedKey];
  const isStripe = stripeKeys.has(selectedKey);

  const openFormatDialog = () => {
    setPendingStyle(extractElementFromStyle(activeFormat));
    setPendingBorderDraft(undefined);
    setFormatOpen(true);
  };

  const handleClearElement = () => {
    setElements(prev => {
      const next = { ...prev };
      const stripeSize = prev[selectedKey]?.stripeSize;
      if (stripeSize !== undefined && stripeKeys.has(selectedKey)) {
        next[selectedKey] = { stripeSize };
      } else {
        delete next[selectedKey];
      }
      return next;
    });
  };

  const handleStripeSizeChange = (raw: string) => {
    const parsed = Number.parseInt(raw, 10);
    if (!Number.isFinite(parsed)) return;
    const clamped = Math.max(1, Math.min(9, parsed));
    setElements(prev => ({
      ...prev,
      [selectedKey]: { ...prev[selectedKey], stripeSize: clamped },
    }));
  };

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) {
      setError('Enter a name for the PivotTable style.');
      return;
    }
    const id: CustomPivotStyleId = mode === 'modify' && initialStyle
      ? initialStyle.id
      : (`CustomPivotStyle_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}` as CustomPivotStyleId);
    onSubmit({ id, name: trimmed.slice(0, 128), elements }, setAsDefault);
  };

  const handleListKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    const idx = pivotStyleElementKeys.indexOf(selectedKey);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setSelectedKey(pivotStyleElementKeys[Math.min(pivotStyleElementKeys.length - 1, idx + 1)]!);
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setSelectedKey(pivotStyleElementKeys[Math.max(0, idx - 1)]!);
    } else if (event.key === 'Home') {
      event.preventDefault();
      setSelectedKey(pivotStyleElementKeys[0]!);
    } else if (event.key === 'End') {
      event.preventDefault();
      setSelectedKey(pivotStyleElementKeys[pivotStyleElementKeys.length - 1]!);
    } else if (event.key === 'Enter' && !formatOpen) {
      event.preventDefault();
      openFormatDialog();
    }
  };

  return (
    <>
      <ModalDialog
        dialogRef={dialogRef}
        title={mode === 'modify' ? 'Modify PivotTable Style' : 'New PivotTable Style'}
        ariaLabel={mode === 'modify' ? 'Modify PivotTable Style' : 'New PivotTable Style'}
        className="new-table-style-dialog"
        onSubmit={handleSubmit}
        onCancel={onCancel}
        footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
      >
        <div className="new-table-style-form">
          <label className="name-dialog-row">
            <span>Name:</span>
            <input
              type="text"
              value={name}
              maxLength={128}
              autoFocus
              aria-label="PivotTable style name"
              onChange={e => { setError(''); setName(e.currentTarget.value); }}
            />
          </label>

          <div className="new-table-style-body">
            <fieldset className="new-table-element-group">
              <legend>PivotTable Element:</legend>
              <div
                className="new-table-element-list"
                role="listbox"
                tabIndex={0}
                aria-label="PivotTable Element"
                aria-activedescendant={`pivot-el-${selectedKey}`}
                onKeyDown={handleListKeyDown}
              >
                {pivotStyleElementKeys.map(key => {
                  const selected = selectedKey === key;
                  const configured = hasAnyFormat(elements[key]);
                  return (
                    <div
                      key={key}
                      id={`pivot-el-${key}`}
                      role="option"
                      aria-selected={selected}
                      className={`new-table-element-item${selected ? ' is-selected' : ''}${configured ? ' is-configured' : ''}`}
                      onClick={() => setSelectedKey(key)}
                      onDoubleClick={openFormatDialog}
                    >
                      {pivotStyleElementLabels[key]}
                    </div>
                  );
                })}
              </div>
              <div className="new-table-element-actions">
                <button type="button" onClick={openFormatDialog}>Format...</button>
                <button type="button" disabled={!hasAnyFormat(activeFormat)} onClick={handleClearElement}>Clear</button>
              </div>
            </fieldset>

            <div className="new-table-side-col">
              <fieldset className="new-table-preview-group">
                <legend>Preview</legend>
                <div className="new-table-preview-box">
                  <CustomPivotStylePreview elements={elements} />
                </div>
              </fieldset>

              {isStripe && (
                <fieldset className="new-table-stripe-group">
                  <legend>Stripe Size</legend>
                  <select
                    aria-label="Stripe Size"
                    value={activeFormat?.stripeSize ?? 1}
                    onChange={e => handleStripeSizeChange(e.currentTarget.value)}
                  >
                    {stripeSizes.map(n => (
                      <option key={n} value={n}>{n}</option>
                    ))}
                  </select>
                </fieldset>
              )}
            </div>
          </div>

          <fieldset className="new-table-summary-group">
            <legend>Element Formatting:</legend>
            <div className="new-table-summary-text">{summarizeFormat(activeFormat)}</div>
          </fieldset>

          <label className="new-table-default-check">
            <input
              type="checkbox"
              checked={setAsDefault}
              onChange={e => setSetAsDefault(e.currentTarget.checked)}
            />
            Set as default PivotTable style for this document
          </label>

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>
      </ModalDialog>

      {formatOpen && (
        <FormatCellsDialog
          cell={undefined}
          style={pendingStyle}
          locale="en-US"
          usedCodes={[]}
          initialTab="Font"
          allowedTabs={['Font', 'Border', 'Fill']}
          conditionalFormatMode
          borderEditor={borderStateFromElement(activeFormat)}
          mergeEnabled={false}
          merged={false}
          onSubmit={(patch: AppearancePatch, _code: string | undefined, borders: BorderDraft) => {
            const nextStyle = updateAppearance(pendingStyle, patch);
            const merged = mergeIntoElementFormat(activeFormat, nextStyle, borders ?? pendingBorderDraft);
            setElements(prev => {
              const next = { ...prev };
              if (merged) next[selectedKey] = merged;
              else delete next[selectedKey];
              return next;
            });
            setFormatOpen(false);
            return undefined;
          }}
          onCancel={() => setFormatOpen(false)}
        />
      )}
    </>
  );
}
