import { useMemo, useRef, useState, type FormEvent } from 'react';
import type { CustomCellStyle } from '../../core/cell-styles';
import { fillPatterns, updateAppearance, type AppearancePatch } from '../../core/formats/appearance';
import type { BorderDraft } from '../../core/formats/borders';
import type { CellStyle } from '../../core/workbook';
import { cellFillCssBackground } from '../../grid/cell-appearance';
import { alignmentStyle, type AlignmentPatch } from '../../application/alignment-commands';
import type { BorderEditorState } from '../../application/border-commands';
import type { ProtectionPatch } from '../../application/style-commands';
import { DialogActions, ModalDialog } from '../dialogs';
import { FormatCellsDialog } from './FormatCellsDialog';

export interface NewCellStyleDialogProps {
  readonly existingCount: number;
  readonly mode?: 'new' | 'modify' | 'duplicate';
  readonly initialStyle?: CustomCellStyle | undefined;
  readonly onSubmit: (style: CustomCellStyle) => void;
  readonly onCancel: () => void;
}

function borderEditorFromStyle(style: CellStyle): BorderEditorState {
  const bd = style.borderDetails;
  return {
    rows: 2,
    columns: 2,
    edges: {
      top: bd?.top ?? null,
      bottom: bd?.bottom ?? null,
      left: bd?.left ?? null,
      right: bd?.right ?? null,
      horizontal: null,
      vertical: null,
      diagonalUp: bd?.diagonalUp ?? null,
      diagonalDown: bd?.diagonalDown ?? null,
    },
  };
}

function summarizeFont(s: CellStyle): string {
  const parts: string[] = [];
  if (s.fontFamily) parts.push(s.fontFamily);
  if (s.fontSize !== undefined) parts.push(`${s.fontSize} pt`);
  if (s.bold) parts.push('Bold');
  if (s.italic) parts.push('Italic');
  if (s.underline) parts.push('Underline');
  if (s.strikethrough) parts.push('Strikethrough');
  if (s.textRgb) parts.push(`#${s.textRgb}`);
  return parts.length ? parts.join(', ') : 'Default font';
}

function summarizeBorder(s: CellStyle): string {
  if (s.borderDetails && Object.keys(s.borderDetails).length > 0) {
    return Object.keys(s.borderDetails).join(', ');
  }
  if (s.borders) return s.borders;
  return 'No Borders';
}

function summarizeFill(s: CellStyle): string {
  if (s.fillDetails?.shading) return 'Gradient';
  if (s.fillDetails && s.fillDetails.pattern !== 'none') {
    return `Pattern: ${fillPatterns[s.fillDetails.pattern as keyof typeof fillPatterns] ?? s.fillDetails.pattern}`;
  }
  if (s.fillRgb) return `Fill #${s.fillRgb}`;
  return 'No Shading';
}

function summarizeAlignment(s: CellStyle): string {
  const parts: string[] = [];
  if (s.alignment) parts.push(s.alignment);
  if (s.verticalAlignment) parts.push(s.verticalAlignment);
  if (s.wrap) parts.push('Wrap');
  if (s.indent) parts.push(`Indent ${s.indent}`);
  if (s.textRotation) parts.push(`Rotate ${s.textRotation}°`);
  return parts.length ? parts.join(', ') : 'General';
}

function summarizeProtection(s: CellStyle): string {
  const parts: string[] = [];
  if (s.locked === false) parts.push('Unlocked');
  else parts.push('Locked');
  if (s.hidden) parts.push('Hidden');
  return parts.join(', ');
}

function justifyForAlignment(align: string | undefined): 'flex-start' | 'center' | 'flex-end' {
  if (align === 'center' || align === 'centerContinuous') return 'center';
  if (align === 'right') return 'flex-end';
  return 'flex-start';
}

function alignItemsForVertical(vAlign: string | undefined): 'flex-start' | 'center' | 'flex-end' {
  if (vAlign === 'top') return 'flex-start';
  if (vAlign === 'center' || vAlign === 'middle') return 'center';
  return 'flex-end';
}

export function NewCellStyleDialog({
  existingCount,
  mode = 'new',
  initialStyle,
  onSubmit,
  onCancel,
}: NewCellStyleDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [name, setName] = useState(
    mode === 'modify' && initialStyle ? initialStyle.name : `Style ${existingCount + 1}`,
  );
  const [draftStyle, setDraftStyle] = useState<CellStyle>(() => (initialStyle ? { ...initialStyle.style } : {}));
  const [includeNumber, setIncludeNumber] = useState(initialStyle?.includeNumber ?? true);
  const [includeAlignment, setIncludeAlignment] = useState(initialStyle?.includeAlignment ?? true);
  const [includeFont, setIncludeFont] = useState(initialStyle?.includeFont ?? true);
  const [includeBorder, setIncludeBorder] = useState(initialStyle?.includeBorder ?? true);
  const [includeFill, setIncludeFill] = useState(initialStyle?.includeFill ?? true);
  const [includeProtection, setIncludeProtection] = useState(initialStyle?.includeProtection ?? true);
  const [formatOpen, setFormatOpen] = useState(false);
  const [error, setError] = useState('');

  const previewCss = useMemo<React.CSSProperties>(() => {
    const activeFillDetails = includeFill ? draftStyle.fillDetails : undefined;
    const hasPatternOrGradient = Boolean(
      activeFillDetails && (activeFillDetails.shading || activeFillDetails.pattern !== 'none'),
    );
    const hasFill = includeFill && Boolean(draftStyle.fillRgb || hasPatternOrGradient);
    const fillPaper = (draftStyle.fillRgb ?? 'FFFFFF').replace(/^#/u, '');
    const fillBg = hasPatternOrGradient ? cellFillCssBackground(fillPaper, activeFillDetails) : {};
    const bg = hasFill ? `#${fillPaper}` : 'var(--sheet)';
    let color = 'var(--text)';
    if (includeFont && draftStyle.textRgb) {
      color = `#${draftStyle.textRgb}`;
    } else if (hasFill && /^[0-9a-fA-F]{6}$/u.test(fillPaper)) {
      const r = Number.parseInt(fillPaper.slice(0, 2), 16);
      const g = Number.parseInt(fillPaper.slice(2, 4), 16);
      const b = Number.parseInt(fillPaper.slice(4, 6), 16);
      color = 0.2126 * r + 0.7152 * g + 0.0722 * b < 145 ? '#FFFFFF' : '#000000';
    }
    const bd = includeBorder ? draftStyle.borderDetails : undefined;
    const css: React.CSSProperties = {
      width: 164,
      height: 36,
      backgroundColor: bg,
      ...fillBg,
      color,
      fontFamily: includeFont && draftStyle.fontFamily ? draftStyle.fontFamily : undefined,
      fontSize: includeFont && draftStyle.fontSize ? `${Math.min(draftStyle.fontSize, 16)}px` : '12px',
      fontWeight: includeFont && draftStyle.bold ? 700 : 400,
      fontStyle: includeFont && draftStyle.italic ? 'italic' : 'normal',
      textDecoration: includeFont
        ? [draftStyle.underline ? 'underline' : '', draftStyle.strikethrough ? 'line-through' : ''].filter(Boolean).join(' ') || 'none'
        : 'none',
      justifyContent: includeAlignment ? justifyForAlignment(draftStyle.alignment) : 'flex-start',
      alignItems: includeAlignment ? alignItemsForVertical(draftStyle.verticalAlignment) : 'center',
      borderTopColor: bd?.top?.rgb ? `#${bd.top.rgb}` : 'var(--border)',
      borderBottomColor: bd?.bottom?.rgb ? `#${bd.bottom.rgb}` : 'var(--border)',
      borderLeftColor: bd?.left?.rgb ? `#${bd.left.rgb}` : 'var(--border)',
      borderRightColor: bd?.right?.rgb ? `#${bd.right.rgb}` : 'var(--border)',
      borderStyle: 'solid',
      borderWidth: 1,
      padding: '0 8px',
      display: 'flex',
      overflow: 'hidden',
      whiteSpace: 'nowrap',
      borderRadius: 2,
    };
    return css;
  }, [draftStyle, includeFill, includeFont, includeBorder, includeAlignment]);

  function handleFormatSubmit(
    patch: AppearancePatch,
    code: string | undefined,
    borders: BorderDraft,
    alignment: AlignmentPatch,
    _merge: boolean | undefined,
    protection?: ProtectionPatch,
  ) {
    let next: CellStyle = updateAppearance(draftStyle, patch);
    if (code !== undefined) next = { ...next, numberFormat: code };
    if (Object.keys(alignment).length > 0) {
      next = alignmentStyle(next, alignment);
    }
    if (protection?.locked !== undefined) next = { ...next, locked: protection.locked };
    if (protection?.hidden !== undefined) next = { ...next, hidden: protection.hidden };

    const nextDetails = { ...(next.borderDetails ?? {}) };
    for (const side of ['top', 'bottom', 'left', 'right', 'diagonalUp', 'diagonalDown'] as const) {
      const b = borders[side];
      if (b === null) delete nextDetails[side];
      else if (b !== undefined) nextDetails[side] = b;
    }
    if (Object.keys(nextDetails).length > 0) {
      next = { ...next, borderDetails: nextDetails };
    } else if (next.borderDetails) {
      const { borderDetails: _removed, ...rest } = next;
      next = rest;
    }

    setDraftStyle(next);
    setFormatOpen(false);
    return undefined;
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const trimmed = name.trim();
    if (!trimmed) {
      setError('Enter a name for the cell style.');
      return;
    }
    const id = mode === 'modify' && initialStyle
      ? initialStyle.id
      : `CustomCellStyle_${Date.now().toString(36)}_${existingCount + 1}`;
    onSubmit({
      id,
      name: trimmed,
      style: draftStyle,
      includeNumber,
      includeAlignment,
      includeFont,
      includeBorder,
      includeFill,
      includeProtection,
    });
  }

  return (
    <>
      <ModalDialog
        dialogRef={dialogRef}
        title={mode === 'modify' ? 'Modify Style' : 'Style'}
        className="new-cell-style-dialog"
        onSubmit={handleSubmit}
        onCancel={onCancel}
        footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
      >
        <div className="new-table-style-form">
          <div className="new-cell-style-top">
            <label className="name-dialog-row">
              <span>Style name:</span>
              <input
                type="text"
                value={name}
                maxLength={128}
                autoFocus
                aria-label="Cell style name"
                onChange={e => {
                  setName(e.target.value);
                  if (error) setError('');
                }}
              />
            </label>
            <button type="button" onClick={() => setFormatOpen(true)}>
              Format...
            </button>
          </div>

          <fieldset className="new-table-summary-group">
            <legend>Style Includes (By Example)</legend>
            <div className="new-cell-style-includes">
              <label>
                <input type="checkbox" checked={includeNumber} onChange={e => setIncludeNumber(e.target.checked)} />
                <span>Number</span>
                <span className="new-cell-style-summary">{draftStyle.numberFormat ?? 'General'}</span>
              </label>
              <label>
                <input type="checkbox" checked={includeAlignment} onChange={e => setIncludeAlignment(e.target.checked)} />
                <span>Alignment</span>
                <span className="new-cell-style-summary">{summarizeAlignment(draftStyle)}</span>
              </label>
              <label>
                <input type="checkbox" checked={includeFont} onChange={e => setIncludeFont(e.target.checked)} />
                <span>Font</span>
                <span className="new-cell-style-summary">{summarizeFont(draftStyle)}</span>
              </label>
              <label>
                <input type="checkbox" checked={includeBorder} onChange={e => setIncludeBorder(e.target.checked)} />
                <span>Border</span>
                <span className="new-cell-style-summary">{summarizeBorder(draftStyle)}</span>
              </label>
              <label>
                <input type="checkbox" checked={includeFill} onChange={e => setIncludeFill(e.target.checked)} />
                <span>Fill</span>
                <span className="new-cell-style-summary">{summarizeFill(draftStyle)}</span>
              </label>
              <label>
                <input type="checkbox" checked={includeProtection} onChange={e => setIncludeProtection(e.target.checked)} />
                <span>Protection</span>
                <span className="new-cell-style-summary">{summarizeProtection(draftStyle)}</span>
              </label>
            </div>
          </fieldset>

          <fieldset className="new-table-preview-group">
            <legend>Preview</legend>
            <div className="new-cell-style-preview">
              <span style={previewCss}>
                {name.trim() || `Style ${existingCount + 1}`}
              </span>
            </div>
          </fieldset>

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>
      </ModalDialog>

      {formatOpen && (
        <FormatCellsDialog
          cell={undefined}
          style={draftStyle}
          locale="en-US"
          usedCodes={[]}
          initialTab="Font"
          borderEditor={borderEditorFromStyle(draftStyle)}
          mergeEnabled={false}
          merged={false}
          onSubmit={handleFormatSubmit}
          onCancel={() => setFormatOpen(false)}
        />
      )}
    </>
  );
}
