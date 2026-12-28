import { useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import {
  slicerStyleElementKeys,
  slicerStyleElementLabels,
  type CustomSlicerStyle,
  type CustomSlicerStyleId,
  type SlicerElementFormat,
  type SlicerStyleElementKey,
} from '../../core/slicer';
import type { WorkbookTheme } from '../../core/theme';
import type { BorderEditorState } from '../../application/border-commands';
import { updateAppearance, type AppearancePatch } from '../../core/formats/appearance';
import type { BorderDraft } from '../../core/formats/borders';
import type { CellBorder, CellStyle } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';
import { FormatCellsDialog } from '../formatting/FormatCellsDialog';

export interface NewSlicerStyleDialogProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly existingCount: number;
  readonly mode?: 'new' | 'modify' | 'duplicate';
  readonly initialStyle?: CustomSlicerStyle | undefined;
  readonly initialSetAsDefault?: boolean | undefined;
  readonly onSubmit: (style: CustomSlicerStyle, setAsDefault: boolean) => void;
  readonly onCancel: () => void;
}

export function CustomSlicerStylePreview({
  elements,
  width = 114,
  height = 92,
}: {
  readonly elements: Readonly<Partial<Record<SlicerStyleElementKey, SlicerElementFormat>>>;
  readonly width?: number;
  readonly height?: number;
}) {
  const whole = elements.wholeSlicer;
  const header = elements.header;
  const sel = elements.selectedItemWithData;
  const unsel = elements.unselectedItemWithData;

  const cardBg = whole?.fillRgb ? `#${whole.fillRgb}` : '#1f1f1f';
  const cardBorder = whole?.borderRgb ? `#${whole.borderRgb}` : '#64748b';
  const headerBg = header?.fillRgb ? `#${header.fillRgb}` : (whole?.fillRgb ? `#${whole.fillRgb}` : '#253244');
  const headerLine = header?.textRgb ? `#${header.textRgb}` : '#ffffff';
  const selBg = sel?.fillRgb ? `#${sel.fillRgb}` : '#2b579a';
  const selBorder = sel?.borderRgb ? `#${sel.borderRgb}` : cardBorder;
  const selLine = sel?.textRgb ? `#${sel.textRgb}` : '#ffffff';
  const unselBg = unsel?.fillRgb ? `#${unsel.fillRgb}` : 'rgba(255,255,255,0.06)';
  const unselBorder = unsel?.borderRgb ? `#${unsel.borderRgb}` : '#555555';
  const unselLine = unsel?.textRgb ? `#${unsel.textRgb}` : '#c8c8c8';

  return (
    <svg viewBox="0 0 46 32" width={width} height={height} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="45" height="31" fill={cardBg} stroke={cardBorder} strokeWidth="1" />
      <rect x="1" y="1" width="44" height="6" fill={headerBg} />
      <line x1="4" y1="4" x2="18" y2="4" stroke={headerLine} strokeWidth="1.2" strokeOpacity="0.9" />
      <rect x="3" y="9" width="40" height="6" rx="1" fill={selBg} stroke={selBorder} strokeWidth="0.7" />
      <line x1="6" y1="12" x2="22" y2="12" stroke={selLine} strokeWidth="1" strokeOpacity="0.9" />
      <rect x="3" y="17" width="40" height="6" rx="1" fill={unselBg} stroke={unselBorder} strokeWidth="0.5" />
      <line x1="6" y1="20" x2="20" y2="20" stroke={unselLine} strokeWidth="0.9" strokeOpacity="0.8" />
      <rect x="3" y="25" width="40" height="5" rx="1" fill={unselBg} stroke={unselBorder} strokeWidth="0.5" />
      <line x1="6" y1="27.5" x2="16" y2="27.5" stroke={unselLine} strokeWidth="0.9" strokeOpacity="0.8" />
    </svg>
  );
}

function hasAnyFormat(fmt: SlicerElementFormat | undefined): boolean {
  if (!fmt) return false;
  return (
    fmt.fillRgb !== undefined ||
    fmt.textRgb !== undefined ||
    fmt.bold !== undefined ||
    fmt.italic !== undefined ||
    fmt.underline !== undefined ||
    fmt.strikethrough !== undefined ||
    fmt.fontFamily !== undefined ||
    fmt.fontSize !== undefined ||
    fmt.borderRgb !== undefined
  );
}

function summarizeFormat(fmt: SlicerElementFormat | undefined): string {
  if (!hasAnyFormat(fmt) || !fmt) return 'No formatting set.';
  const parts: string[] = [];
  if (fmt.fontFamily) parts.push(`Font: ${fmt.fontFamily}`);
  if (fmt.fontSize !== undefined) parts.push(`${fmt.fontSize} pt`);
  if (fmt.bold) parts.push('Bold');
  if (fmt.italic) parts.push('Italic');
  if (fmt.underline) parts.push('Underline');
  if (fmt.strikethrough) parts.push('Strikethrough');
  if (fmt.textRgb) parts.push(`Text #${fmt.textRgb.toUpperCase()}`);
  if (fmt.fillRgb) parts.push(`Fill #${fmt.fillRgb.toUpperCase()}`);
  if (fmt.borderRgb) parts.push(`Border #${fmt.borderRgb.toUpperCase()}`);
  return parts.join(', ');
}

function elementToCellStyle(fmt: SlicerElementFormat | undefined): CellStyle | undefined {
  if (!fmt) return undefined;
  return {
    ...(fmt.fillRgb ? { fillRgb: fmt.fillRgb } : {}),
    ...(fmt.textRgb ? { textRgb: fmt.textRgb } : {}),
    ...(fmt.bold !== undefined ? { bold: fmt.bold } : {}),
    ...(fmt.italic !== undefined ? { italic: fmt.italic } : {}),
    ...(fmt.underline !== undefined ? { underline: fmt.underline } : {}),
    ...(fmt.strikethrough !== undefined ? { strikethrough: fmt.strikethrough } : {}),
    ...(fmt.fontFamily ? { fontFamily: fmt.fontFamily } : {}),
    ...(fmt.fontSize !== undefined ? { fontSize: fmt.fontSize } : {}),
  };
}

function elementToBorderEditor(fmt: SlicerElementFormat | undefined): BorderEditorState {
  const b: CellBorder | null = fmt?.borderRgb ? { style: 'thin', rgb: fmt.borderRgb } : null;
  return {
    rows: 1,
    columns: 1,
    edges: {
      top: b,
      bottom: b,
      left: b,
      right: b,
      horizontal: null,
      vertical: null,
      diagonalUp: null,
      diagonalDown: null,
    },
  };
}

function createStyleId(name: string): CustomSlicerStyleId {
  const slug = name.replace(/[^A-Za-z0-9_-]/gu, '_').slice(0, 32) || 'Style';
  const rand = Math.random().toString(36).slice(2, 8);
  return `CustomSlicerStyle_${slug}_${rand}`;
}

export function NewSlicerStyleDialog({
  existingCount,
  mode = 'new',
  initialStyle,
  initialSetAsDefault = false,
  onSubmit,
  onCancel,
}: NewSlicerStyleDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [name, setName] = useState(() => {
    if (mode === 'modify' && initialStyle) return initialStyle.name;
    if (mode === 'duplicate' && initialStyle) return `${initialStyle.name} Copy`;
    return `Slicer Style ${existingCount + 1}`;
  });
  const [selectedElement, setSelectedElement] = useState<SlicerStyleElementKey>('wholeSlicer');
  const [elements, setElements] = useState<Partial<Record<SlicerStyleElementKey, SlicerElementFormat>>>(
    () => (initialStyle ? { ...initialStyle.elements } : {}),
  );
  const [setAsDefault, setSetAsDefault] = useState(initialSetAsDefault);
  const [formatDialogOpen, setFormatDialogOpen] = useState(false);
  const [error, setError] = useState('');

  const currentFmt = elements[selectedElement];

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const idx = slicerStyleElementKeys.indexOf(selectedElement);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setSelectedElement(slicerStyleElementKeys[Math.min(slicerStyleElementKeys.length - 1, idx + 1)]!);
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setSelectedElement(slicerStyleElementKeys[Math.max(0, idx - 1)]!);
    }
  }

  function clearCurrent() {
    setElements(prev => {
      const next = { ...prev };
      delete next[selectedElement];
      return next;
    });
  }

  function handleFormatSubmit(patch: AppearancePatch, _code: string | undefined, borders: BorderDraft) {
    const merged = updateAppearance(elementToCellStyle(currentFmt), patch);
    const outerEdges = [borders.top, borders.bottom, borders.left, borders.right];
    const pickedBorderRgb = outerEdges.find(e => e && e.rgb)?.rgb;
    const touchedOuter = outerEdges.some(e => e !== undefined);
    const hasOuter = touchedOuter ? outerEdges.some(e => e !== null && e !== undefined) : currentFmt?.borderRgb !== undefined;
    const borderRgb = hasOuter ? (pickedBorderRgb ?? currentFmt?.borderRgb) : undefined;

    const nextFmt: SlicerElementFormat = {
      ...(merged.fillRgb ? { fillRgb: merged.fillRgb } : {}),
      ...(merged.textRgb ? { textRgb: merged.textRgb } : {}),
      ...(merged.bold !== undefined ? { bold: merged.bold } : {}),
      ...(merged.italic !== undefined ? { italic: merged.italic } : {}),
      ...(merged.underline !== undefined ? { underline: Boolean(merged.underline) } : {}),
      ...(merged.strikethrough !== undefined ? { strikethrough: merged.strikethrough } : {}),
      ...(merged.fontFamily ? { fontFamily: merged.fontFamily } : {}),
      ...(merged.fontSize !== undefined ? { fontSize: merged.fontSize } : {}),
      ...(borderRgb ? { borderRgb } : {}),
    };
    setElements(prev => ({ ...prev, [selectedElement]: nextFmt }));
    setFormatDialogOpen(false);
    return undefined;
  }

  function handleSubmit(event: FormEvent) {
    event.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) {
      setError('Enter a name for the slicer style.');
      return;
    }
    const cleanedElements: Partial<Record<SlicerStyleElementKey, SlicerElementFormat>> = {};
    for (const key of slicerStyleElementKeys) {
      const fmt = elements[key];
      if (fmt && hasAnyFormat(fmt)) cleanedElements[key] = fmt;
    }
    const id: CustomSlicerStyleId = mode === 'modify' && initialStyle ? initialStyle.id : createStyleId(trimmed);
    onSubmit({ id, name: trimmed, elements: cleanedElements }, setAsDefault);
  }

  return (
    <>
      <ModalDialog
        dialogRef={dialogRef}
        title={mode === 'modify' ? 'Modify Slicer Style' : 'New Slicer Style'}
        ariaLabel={mode === 'modify' ? 'Modify Slicer Style' : 'New Slicer Style'}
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
              aria-label="Slicer style name"
              onChange={e => {
                setName(e.currentTarget.value);
                if (error) setError('');
              }}
            />
          </label>

          <div className="new-table-style-body">
            <fieldset className="new-table-element-group">
              <legend>Slicer Element:</legend>
              <div
                className="new-table-element-list"
                role="listbox"
                tabIndex={0}
                aria-label="Slicer Element"
                aria-activedescendant={`slicer-el-${selectedElement}`}
                onKeyDown={handleListKeyDown}
              >
                {slicerStyleElementKeys.map(key => {
                  const selected = selectedElement === key;
                  const configured = hasAnyFormat(elements[key]);
                  return (
                    <div
                      key={key}
                      id={`slicer-el-${key}`}
                      role="option"
                      aria-selected={selected}
                      className={`new-table-element-item${selected ? ' is-selected' : ''}${configured ? ' is-configured' : ''}`}
                      onClick={() => setSelectedElement(key)}
                    >
                      {slicerStyleElementLabels[key]}
                    </div>
                  );
                })}
              </div>
              <div className="new-table-element-actions">
                <button type="button" onClick={() => setFormatDialogOpen(true)}>
                  Format...
                </button>
                <button type="button" disabled={!hasAnyFormat(currentFmt)} onClick={clearCurrent}>
                  Clear
                </button>
              </div>
            </fieldset>

            <div className="new-table-side-col">
              <fieldset className="new-table-preview-group">
                <legend>Preview</legend>
                <div className="new-table-preview-box">
                  <CustomSlicerStylePreview elements={elements} />
                </div>
              </fieldset>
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
              onChange={e => setSetAsDefault(e.currentTarget.checked)}
            />
            Set as default slicer style for this document
          </label>

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>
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
