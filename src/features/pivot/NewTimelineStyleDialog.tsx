import { useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import {
  timelineStyleElementKeys,
  timelineStyleElementLabels,
  type CustomTimelineStyle,
  type CustomTimelineStyleId,
  type TimelineElementFormat,
  type TimelineStyleElementKey,
} from '../../core/timeline';
import type { WorkbookTheme } from '../../core/theme';
import type { BorderEditorState } from '../../application/border-commands';
import { updateAppearance, type AppearancePatch } from '../../core/formats/appearance';
import type { BorderDraft } from '../../core/formats/borders';
import type { CellBorder, CellStyle } from '../../core/workbook';
import { DialogActions, ModalDialog } from '../dialogs';
import { FormatCellsDialog } from '../formatting/FormatCellsDialog';

export interface NewTimelineStyleDialogProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly existingCount: number;
  readonly mode?: 'new' | 'modify' | 'duplicate';
  readonly initialStyle?: CustomTimelineStyle | undefined;
  readonly initialSetAsDefault?: boolean | undefined;
  readonly onSubmit: (style: CustomTimelineStyle, setAsDefault: boolean) => void;
  readonly onCancel: () => void;
}

export function CustomTimelineStylePreview({
  elements,
  width = 114,
  height = 76,
}: {
  readonly elements: Readonly<Partial<Record<TimelineStyleElementKey, TimelineElementFormat>>>;
  readonly width?: number;
  readonly height?: number;
}) {
  const whole = elements.wholeTimeline;
  const header = elements.header;
  const selLabel = elements.selectionLabel;
  const timeLevel = elements.timeLevel;
  const pl1 = elements.periodLabels1;
  const pl2 = elements.periodLabels2;
  const selBlock = elements.selectedTimeBlock;
  const unselBlock = elements.unselectedTimeBlock;

  const cardBg = whole?.fillRgb ? `#${whole.fillRgb}` : '#1e2127';
  const cardBorder = whole?.borderRgb ? `#${whole.borderRgb}` : '#5b9bd5';
  const headerLine = header?.textRgb ? `#${header.textRgb}` : '#e6edf7';
  const selLabelLine = selLabel?.textRgb ? `#${selLabel.textRgb}` : '#8fb4e8';
  const levelLine = timeLevel?.textRgb ? `#${timeLevel.textRgb}` : '#cfd6e2';
  const pl1Line = pl1?.textRgb ? `#${pl1.textRgb}` : '#9bb6e0';
  const pl2Line = pl2?.textRgb ? `#${pl2.textRgb}` : '#cfd6e2';
  const selBg = selBlock?.fillRgb ? `#${selBlock.fillRgb}` : '#4f7fc7';
  const selBorder = selBlock?.borderRgb ? `#${selBlock.borderRgb}` : '#8bb6f0';
  const unselBg = unselBlock?.fillRgb ? `#${unselBlock.fillRgb}` : '#3a404c';

  return (
    <svg viewBox="0 0 56 32" width={width} height={height} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="55" height="31" fill={cardBg} stroke={cardBorder} strokeWidth="1" />
      <line x1="4" y1="5" x2="18" y2="5" stroke={headerLine} strokeWidth="1.4" strokeLinecap="round" />
      <line x1="4" y1="10" x2="16" y2="10" stroke={selLabelLine} strokeWidth="1.2" strokeLinecap="round" />
      <line x1="38" y1="10" x2="51" y2="10" stroke={levelLine} strokeWidth="1.2" strokeLinecap="round" />
      <line x1="4" y1="14" x2="10" y2="14" stroke={pl1Line} strokeWidth="1" />
      <line x1="17" y1="14" x2="23" y2="14" stroke={pl1Line} strokeWidth="1" />
      <line x1="4" y1="17" x2="9" y2="17" stroke={pl2Line} strokeWidth="0.9" />
      <line x1="17" y1="17" x2="22" y2="17" stroke={pl2Line} strokeWidth="0.9" />
      <rect x="3" y="19" width="12" height="5" fill={unselBg} />
      <rect x="16" y="19" width="22" height="5" fill={selBg} stroke={selBorder} strokeWidth="0.6" />
      <rect x="39" y="19" width="14" height="5" fill={unselBg} />
      <line x1="3" y1="27.5" x2="53" y2="27.5" stroke="#3a404c" strokeWidth="1.4" />
      <rect x="14" y="26.5" width="18" height="2" rx="1" fill="#707887" />
    </svg>
  );
}

function hasAnyFormat(fmt: TimelineElementFormat | undefined): boolean {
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

function summarizeFormat(fmt: TimelineElementFormat | undefined): string {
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

function elementToCellStyle(fmt: TimelineElementFormat | undefined): CellStyle | undefined {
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

function elementToBorderEditor(fmt: TimelineElementFormat | undefined): BorderEditorState {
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

function createStyleId(name: string): CustomTimelineStyleId {
  const slug = name.replace(/[^A-Za-z0-9_-]/gu, '_').slice(0, 32) || 'Style';
  const rand = Math.random().toString(36).slice(2, 8);
  return `CustomTimelineStyle_${slug}_${rand}`;
}

export function NewTimelineStyleDialog({
  existingCount,
  mode = 'new',
  initialStyle,
  initialSetAsDefault = false,
  onSubmit,
  onCancel,
}: NewTimelineStyleDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [name, setName] = useState(() => {
    if (mode === 'modify' && initialStyle) return initialStyle.name;
    if (mode === 'duplicate' && initialStyle) return `${initialStyle.name} Copy`;
    return `Timeline Style ${existingCount + 1}`;
  });
  const [selectedElement, setSelectedElement] = useState<TimelineStyleElementKey>('wholeTimeline');
  const [elements, setElements] = useState<Partial<Record<TimelineStyleElementKey, TimelineElementFormat>>>(
    () => (initialStyle ? { ...initialStyle.elements } : {}),
  );
  const [setAsDefault, setSetAsDefault] = useState(initialSetAsDefault);
  const [formatDialogOpen, setFormatDialogOpen] = useState(false);
  const [error, setError] = useState('');

  const currentFmt = elements[selectedElement];

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const idx = timelineStyleElementKeys.indexOf(selectedElement);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setSelectedElement(timelineStyleElementKeys[Math.min(timelineStyleElementKeys.length - 1, idx + 1)]!);
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setSelectedElement(timelineStyleElementKeys[Math.max(0, idx - 1)]!);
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

    const nextFmt: TimelineElementFormat = {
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
      setError('Enter a name for the timeline style.');
      return;
    }
    const cleanedElements: Partial<Record<TimelineStyleElementKey, TimelineElementFormat>> = {};
    for (const key of timelineStyleElementKeys) {
      const fmt = elements[key];
      if (fmt && hasAnyFormat(fmt)) cleanedElements[key] = fmt;
    }
    const id: CustomTimelineStyleId = mode === 'modify' && initialStyle ? initialStyle.id : createStyleId(trimmed);
    onSubmit({ id, name: trimmed, elements: cleanedElements }, setAsDefault);
  }

  return (
    <>
      <ModalDialog
        dialogRef={dialogRef}
        title={mode === 'modify' ? 'Modify Timeline Style' : 'New Timeline Style'}
        ariaLabel={mode === 'modify' ? 'Modify Timeline Style' : 'New Timeline Style'}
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
              aria-label="Timeline style name"
              onChange={e => {
                setName(e.currentTarget.value);
                if (error) setError('');
              }}
            />
          </label>

          <div className="new-table-style-body">
            <fieldset className="new-table-element-group">
              <legend>Timeline Element:</legend>
              <div
                className="new-table-element-list"
                role="listbox"
                tabIndex={0}
                aria-label="Timeline Element"
                aria-activedescendant={`timeline-el-${selectedElement}`}
                onKeyDown={handleListKeyDown}
              >
                {timelineStyleElementKeys.map(key => {
                  const selected = selectedElement === key;
                  const configured = hasAnyFormat(elements[key]);
                  return (
                    <div
                      key={key}
                      id={`timeline-el-${key}`}
                      role="option"
                      aria-selected={selected}
                      className={`new-table-element-item${selected ? ' is-selected' : ''}${configured ? ' is-configured' : ''}`}
                      onClick={() => setSelectedElement(key)}
                    >
                      {timelineStyleElementLabels[key]}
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
                  <CustomTimelineStylePreview elements={elements} />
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
            Set as default timeline style for this document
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
