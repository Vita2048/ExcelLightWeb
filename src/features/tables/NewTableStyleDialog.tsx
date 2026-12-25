import { useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import {
  tableStyleElementKeys,
  tableStyleElementLabels,
  type CustomTableStyle,
  type CustomTableStyleId,
  type TableElementFormat,
  type TableStyleElementKey,
} from '../../core/table-style';
import type { WorkbookTheme } from '../../core/theme';
import type { BorderEditorState } from '../../application/border-commands';
import { updateAppearance, type AppearancePatch } from '../../core/formats/appearance';
import type { BorderDraft } from '../../core/formats/borders';
import type { CellBorder, CellFill, CellStyle } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';
import { FormatCellsDialog } from '../formatting/FormatCellsDialog';

export interface NewTableStyleDialogProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly existingCount: number;
  readonly mode?: 'new' | 'modify' | 'duplicate';
  readonly initialStyle?: CustomTableStyle | undefined;
  readonly initialSetAsDefault?: boolean | undefined;
  readonly onSubmit: (style: CustomTableStyle, setAsDefault: boolean) => void;
  readonly onCancel: () => void;
}

export function CustomTableStylePreview({
  elements,
  width = 114,
  height = 92,
}: {
  readonly elements: Readonly<Partial<Record<TableStyleElementKey, TableElementFormat>>>;
  readonly width?: number;
  readonly height?: number;
}) {
  const cols = 6;
  const rows = 7;
  const cellW = 18;
  const cellH = 12;
  const vbW = cols * cellW + 2;
  const vbH = rows * cellH + 2;

  const cs1 = elements.firstColumnStripe?.stripeSize ?? 1;
  const cs2 = elements.secondColumnStripe?.stripeSize ?? 1;
  const cCycle = cs1 + cs2;
  const rs1 = elements.firstRowStripe?.stripeSize ?? 1;
  const rs2 = elements.secondRowStripe?.stripeSize ?? 1;
  const rCycle = rs1 + rs2;

  const cells: {
    key: string;
    x: number;
    y: number;
    fill: string;
    fillDetails: CellFill | undefined;
    textColor: string;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strikethrough: boolean;
    borderColor: string | undefined;
    borderInner: boolean;
  }[] = [];

  for (let r = 0; r < rows; r++) {
    const isHeader = r === 0;
    const isTotal = r === rows - 1;
    const bodyRowOffset = r - 1;
    for (let c = 0; c < cols; c++) {
      const isFirstCol = c === 0;
      const isLastCol = c === cols - 1;
      const layers: (TableElementFormat | undefined)[] = [elements.wholeTable];
      if (!isHeader && !isTotal) {
        const cPos = ((c % cCycle) + cCycle) % cCycle;
        layers.push(cPos < cs1 ? elements.firstColumnStripe : elements.secondColumnStripe);
        const rPos = ((bodyRowOffset % rCycle) + rCycle) % rCycle;
        layers.push(rPos < rs1 ? elements.firstRowStripe : elements.secondRowStripe);
      }
      if (isFirstCol) layers.push(elements.firstColumn);
      if (isLastCol) layers.push(elements.lastColumn);
      if (isHeader) layers.push(elements.headerRow);
      if (isTotal) layers.push(elements.totalRow);
      if (isHeader && isFirstCol) layers.push(elements.firstHeaderCell);
      if (isHeader && isLastCol) layers.push(elements.lastHeaderCell);
      if (isTotal && isFirstCol) layers.push(elements.firstTotalCell);
      if (isTotal && isLastCol) layers.push(elements.lastTotalCell);

      let fillRgb: string | undefined;
      let fillDetails: CellFill | undefined;
      let textRgb: string | undefined;
      let bold = false;
      let italic = false;
      let underline = false;
      let strikethrough = false;
      let borderRgb: string | undefined;
      let borderInner = false;
      for (const layer of layers) {
        if (!layer) continue;
        if (layer.fillDetails !== undefined) {
          fillDetails = layer.fillDetails;
          fillRgb = layer.fillRgb;
        } else if (layer.fillRgb !== undefined) {
          fillRgb = layer.fillRgb;
          fillDetails = undefined;
        }
        if (layer.textRgb !== undefined) textRgb = layer.textRgb;
        if (layer.bold !== undefined) bold = layer.bold;
        if (layer.italic !== undefined) italic = layer.italic;
        if (layer.underline !== undefined) underline = layer.underline;
        if (layer.strikethrough !== undefined) strikethrough = layer.strikethrough;
        if (layer.borderRgb !== undefined) borderRgb = layer.borderRgb;
        if (layer.borderInner !== undefined) borderInner = layer.borderInner;
      }

      cells.push({
        key: `${r}-${c}`,
        x: 1 + c * cellW,
        y: 1 + r * cellH,
        fill: fillRgb ? `#${fillRgb}` : '#ffffff',
        fillDetails,
        textColor: textRgb ? `#${textRgb}` : '#334155',
        bold,
        italic,
        underline,
        strikethrough,
        borderColor: borderRgb ? `#${borderRgb}` : undefined,
        borderInner,
      });
    }
  }

  const outerBorderColor =
    elements.wholeTable?.borderRgb
      ? `#${elements.wholeTable.borderRgb}`
      : elements.headerRow?.borderRgb
        ? `#${elements.headerRow.borderRgb}`
        : '#64748b';

  const defs: React.ReactNode[] = [];
  const defIdMap = new Map<string, string>();
  for (const cell of cells) {
    const fd = cell.fillDetails;
    if (!fd) continue;
    const sig = `${fd.pattern}|${fd.patternRgb ?? ''}|${fd.gradientRgb ?? ''}|${cell.fill}`;
    if (defIdMap.has(sig)) continue;
    const id = `tbl-fd-${defIdMap.size}`;
    defIdMap.set(sig, id);
    if (fd.pattern === 'gradient') {
      const stop2 = fd.gradientRgb ? `#${fd.gradientRgb}` : '#ffffff';
      defs.push(
        <linearGradient key={id} id={id} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={cell.fill} />
          <stop offset="100%" stopColor={stop2} />
        </linearGradient>,
      );
    } else {
      const fg = fd.patternRgb ? `#${fd.patternRgb}` : '#000000';
      const pat = fd.pattern.toLowerCase();
      defs.push(
        <pattern key={id} id={id} width="4" height="4" patternUnits="userSpaceOnUse">
          <rect width="4" height="4" fill={cell.fill} />
          {pat.includes('horz') || pat.includes('horizontal') ? (
            <line x1="0" y1="2" x2="4" y2="2" stroke={fg} strokeWidth="0.9" />
          ) : pat.includes('vert') || pat.includes('vertical') ? (
            <line x1="2" y1="0" x2="2" y2="4" stroke={fg} strokeWidth="0.9" />
          ) : pat.includes('grid') || pat.includes('trellis') ? (
            <>
              <line x1="0" y1="2" x2="4" y2="2" stroke={fg} strokeWidth="0.7" />
              <line x1="2" y1="0" x2="2" y2="4" stroke={fg} strokeWidth="0.7" />
            </>
          ) : pat.includes('up') ? (
            <line x1="0" y1="4" x2="4" y2="0" stroke={fg} strokeWidth="0.9" />
          ) : pat.includes('down') ? (
            <line x1="0" y1="0" x2="4" y2="4" stroke={fg} strokeWidth="0.9" />
          ) : (
            <>
              <rect x="0" y="0" width="1.5" height="1.5" fill={fg} />
              <rect x="2" y="2" width="1.5" height="1.5" fill={fg} />
            </>
          )}
        </pattern>,
      );
    }
  }

  return (
    <svg viewBox={`0 0 ${vbW} ${vbH}`} width={width} height={height} aria-hidden="true" className="table-style-svg">
      {defs.length > 0 && <defs>{defs}</defs>}
      {cells.map(cell => {
        const fd = cell.fillDetails;
        const fillPaint = fd
          ? `url(#${defIdMap.get(`${fd.pattern}|${fd.patternRgb ?? ''}|${fd.gradientRgb ?? ''}|${cell.fill}`)})`
          : cell.fill;
        return (
        <g key={cell.key}>
          <rect
            x={cell.x}
            y={cell.y}
            width={cellW}
            height={cellH}
            fill={fillPaint}
            stroke={cell.borderInner ? (cell.borderColor ?? '#94a3b8') : 'none'}
            strokeWidth={cell.borderInner ? 0.6 : 0}
          />
          <line
            x1={cell.x + (cell.italic ? 4 : 3)}
            y1={cell.y + cellH / 2}
            x2={cell.x + cellW - (cell.italic ? 2 : 3)}
            y2={cell.y + cellH / 2 - (cell.italic ? 1 : 0)}
            stroke={cell.textColor}
            strokeWidth={cell.bold ? 2 : 1.1}
            strokeOpacity={0.85}
          />
          {cell.underline && (
            <line
              x1={cell.x + 3}
              y1={cell.y + cellH / 2 + 2.6}
              x2={cell.x + cellW - 3}
              y2={cell.y + cellH / 2 + 2.6}
              stroke={cell.textColor}
              strokeWidth={0.8}
            />
          )}
          {cell.strikethrough && (
            <line
              x1={cell.x + 2}
              y1={cell.y + cellH / 2}
              x2={cell.x + cellW - 2}
              y2={cell.y + cellH / 2}
              stroke={cell.textColor}
              strokeWidth={0.9}
            />
          )}
        </g>
        );
      })}
      <rect
        x={0.5}
        y={0.5}
        width={cols * cellW + 1}
        height={rows * cellH + 1}
        fill="none"
        stroke={outerBorderColor}
        strokeWidth={1}
      />
    </svg>
  );
}

const stripeSizes = [1, 2, 3, 4, 5, 6, 7, 8, 9] as const;

function isStripeElement(key: TableStyleElementKey): boolean {
  return tableStyleElementLabels[key].toLowerCase().includes('stripe');
}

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

function elementToCellStyle(fmt: TableElementFormat | undefined): CellStyle {
  if (!fmt) return {};
  return {
    ...(fmt.fillRgb ? { fillRgb: fmt.fillRgb } : {}),
    ...(fmt.fillDetails ? { fillDetails: fmt.fillDetails } : {}),
    ...(fmt.textRgb ? { textRgb: fmt.textRgb } : {}),
    ...(fmt.bold !== undefined ? { bold: fmt.bold } : {}),
    ...(fmt.italic !== undefined ? { italic: fmt.italic } : {}),
    ...(fmt.underline !== undefined ? { underline: fmt.underline } : {}),
    ...(fmt.strikethrough !== undefined ? { strikethrough: fmt.strikethrough } : {}),
  };
}

function elementToBorderEditor(fmt: TableElementFormat | undefined): BorderEditorState {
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

export function NewTableStyleDialog({
  existingCount,
  mode = 'new',
  initialStyle,
  initialSetAsDefault = false,
  onSubmit,
  onCancel,
}: NewTableStyleDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);

  const [name, setName] = useState(
    mode === 'modify' && initialStyle ? initialStyle.name : `Table Style ${existingCount + 1}`,
  );
  const [selectedElement, setSelectedElement] = useState<TableStyleElementKey>('wholeTable');
  const [elements, setElements] = useState<Partial<Record<TableStyleElementKey, TableElementFormat>>>(
    () => (initialStyle ? { ...initialStyle.elements } : {}),
  );
  const [formatDialogOpen, setFormatDialogOpen] = useState(false);
  const [setAsDefault, setSetAsDefault] = useState(initialSetAsDefault);
  const [error, setError] = useState('');

  const currentFmt = elements[selectedElement];
  const showStripeSize = isStripeElement(selectedElement);

  function clearCurrent() {
    setElements(prev => {
      const next = { ...prev };
      const stripeSize = prev[selectedElement]?.stripeSize;
      if (stripeSize !== undefined && isStripeElement(selectedElement)) {
        next[selectedElement] = { stripeSize };
      } else {
        delete next[selectedElement];
      }
      return next;
    });
  }

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const idx = tableStyleElementKeys.indexOf(selectedElement);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setSelectedElement(tableStyleElementKeys[Math.min(tableStyleElementKeys.length - 1, idx + 1)]!);
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setSelectedElement(tableStyleElementKeys[Math.max(0, idx - 1)]!);
    } else if (event.key === 'Home') {
      event.preventDefault();
      setSelectedElement(tableStyleElementKeys[0]!);
    } else if (event.key === 'End') {
      event.preventDefault();
      setSelectedElement(tableStyleElementKeys[tableStyleElementKeys.length - 1]!);
    }
  }

  function handleFormatSubmit(patch: AppearancePatch, _code: string | undefined, borders: BorderDraft) {
    const currentStyle = elementToCellStyle(currentFmt);
    const merged = updateAppearance(currentStyle, patch);
    const outerEdges = [borders.top, borders.bottom, borders.left, borders.right];
    const innerEdges = [borders.horizontal, borders.vertical];
    const touchedOuter = outerEdges.some(e => e !== undefined);
    const touchedInner = innerEdges.some(e => e !== undefined);
    const nextOuter = touchedOuter ? outerEdges.some(e => e !== null && e !== undefined) : currentFmt?.borderOuter;
    const nextInner = touchedInner ? innerEdges.some(e => e !== null && e !== undefined) : currentFmt?.borderInner;
    const pickedColor = [...outerEdges, ...innerEdges].find(e => e && e.rgb)?.rgb;
    const nextBorderRgb = (nextOuter || nextInner) ? (pickedColor ?? currentFmt?.borderRgb) : undefined;

    const nextFmt: TableElementFormat = {
      ...(merged.fillRgb ? { fillRgb: merged.fillRgb } : {}),
      ...(merged.fillDetails ? { fillDetails: merged.fillDetails } : {}),
      ...(merged.textRgb ? { textRgb: merged.textRgb } : {}),
      ...(merged.bold !== undefined ? { bold: merged.bold } : {}),
      ...(merged.italic !== undefined ? { italic: merged.italic } : {}),
      ...(merged.underline !== undefined ? { underline: Boolean(merged.underline) } : {}),
      ...(merged.strikethrough !== undefined ? { strikethrough: merged.strikethrough } : {}),
      ...(nextOuter !== undefined ? { borderOuter: nextOuter } : {}),
      ...(nextInner !== undefined ? { borderInner: nextInner } : {}),
      ...(nextBorderRgb ? { borderRgb: nextBorderRgb } : {}),
      ...(currentFmt?.stripeSize !== undefined ? { stripeSize: currentFmt.stripeSize } : {}),
    };

    setElements(prev => ({ ...prev, [selectedElement]: nextFmt }));
    setFormatDialogOpen(false);
    return undefined;
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) {
      setError('Enter a name for the table style.');
      return;
    }
    const slug = `${Date.now().toString(36)}_${existingCount + 1}`;
    const styleId: CustomTableStyleId =
      mode === 'modify' && initialStyle ? initialStyle.id : (`CustomTableStyle_${slug}` as CustomTableStyleId);
    onSubmit({ id: styleId, name: trimmed, elements }, setAsDefault);
  }

  return (
    <>
      <ModalDialog
        dialogRef={dialogRef}
        title={mode === 'modify' ? 'Modify Table Style' : 'New Table Style'}
        className="new-table-style-dialog"
        onCancel={onCancel}
      >
        <form onSubmit={handleSubmit} className="new-table-style-form">
          <label className="name-dialog-row">
            <span>Name:</span>
            <input
              type="text"
              value={name}
              maxLength={128}
              autoFocus
              aria-label="Table style name"
              onChange={e => {
                setName(e.target.value);
                if (error) setError('');
              }}
            />
          </label>

          <div className="new-table-style-body">
            <fieldset className="new-table-element-group">
              <legend>Table Element:</legend>
              <div
                className="new-table-element-list"
                role="listbox"
                tabIndex={0}
                aria-label="Table Element"
                aria-activedescendant={`table-el-${selectedElement}`}
                onKeyDown={handleListKeyDown}
              >
                {tableStyleElementKeys.map(key => {
                  const selected = selectedElement === key;
                  const configured = hasAnyFormat(elements[key]);
                  return (
                    <div
                      key={key}
                      id={`table-el-${key}`}
                      role="option"
                      aria-selected={selected}
                      className={`new-table-element-item${selected ? ' is-selected' : ''}${configured ? ' is-configured' : ''}`}
                      onClick={() => setSelectedElement(key)}
                    >
                      {tableStyleElementLabels[key]}
                    </div>
                  );
                })}
              </div>
              <div className="new-table-element-actions">
                <button
                  type="button"
                  onClick={() => setFormatDialogOpen(true)}
                >
                  Format...
                </button>
                <button
                  type="button"
                  disabled={!hasAnyFormat(currentFmt)}
                  onClick={clearCurrent}
                >
                  Clear
                </button>
              </div>
            </fieldset>

            <div className="new-table-side-col">
              <fieldset className="new-table-preview-group">
                <legend>Preview</legend>
                <div className="new-table-preview-box">
                  <CustomTableStylePreview elements={elements} />
                </div>
              </fieldset>

              {showStripeSize && (
                <fieldset className="new-table-stripe-group">
                  <legend>Stripe Size</legend>
                  <select
                    aria-label="Stripe Size"
                    value={currentFmt?.stripeSize ?? 1}
                    onChange={e => {
                      const stripeSize = Number.parseInt(e.target.value, 10);
                      setElements(prev => ({
                        ...prev,
                        [selectedElement]: { ...prev[selectedElement], stripeSize },
                      }));
                    }}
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
            <div className="new-table-summary-text">{summarizeFormat(currentFmt)}</div>
          </fieldset>

          <label className="new-table-default-check">
            <input
              type="checkbox"
              checked={setAsDefault}
              onChange={e => setSetAsDefault(e.target.checked)}
            />
            Set as default table style for this document
          </label>

          {error && <p className="dialog-error" role="alert">{error}</p>}

          <DialogActions
            confirmLabel="OK"
            onCancel={onCancel}
          />
        </form>
      </ModalDialog>

      {formatDialogOpen && (
        <FormatCellsDialog
          cell={undefined}
          style={elementToCellStyle(currentFmt)}
          locale="en-US"
          usedCodes={[]}
          initialTab="Font"
          allowedTabs={['Font', 'Border', 'Fill']}
          conditionalFormatMode
          borderEditor={elementToBorderEditor(currentFmt)}
          mergeEnabled={false}
          merged={false}
          onSubmit={handleFormatSubmit}
          onCancel={() => setFormatDialogOpen(false)}
        />
      )}
    </>
  );
}
